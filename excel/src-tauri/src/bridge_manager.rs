//! Only an explicitly attached workbook owns a watcher and a private MCP directory.
//! No Excel automation, credential handling or user config writes happen here.
use super::Events;
mod pipe;
use serde_json::{json, Value};
use std::{
    env, fs,
    io::{BufRead, BufReader},
    os::windows::{
        io::{AsRawHandle, FromRawHandle, OwnedHandle},
        process::CommandExt,
    },
    path::{Path, PathBuf},
    process::{Child, ChildStdin, Command, Stdio},
    sync::mpsc::{self, Receiver, RecvTimeoutError, Sender},
    thread::{self, JoinHandle},
    time::{Duration, Instant},
};
use windows::Win32::Foundation::HANDLE;
use windows::Win32::System::{
    JobObjects::*,
    Threading::{
        OpenProcess, WaitForSingleObject, CREATE_NO_WINDOW, PROCESS_SET_QUOTA, PROCESS_SYNCHRONIZE,
        PROCESS_TERMINATE,
    },
};

fn err(e: impl std::fmt::Display) -> String {
    e.to_string()
}

// Each program launched by the sidecar has its own lifetime, including its
// descendants. Excel is an already-running external process and never assigned.
pub struct ProcessGuard {
    job: Option<OwnedHandle>,
    process: OwnedHandle,
}
impl Drop for ProcessGuard {
    fn drop(&mut self) {
        // Closing the last Job handle terminates its members. Wait briefly for
        // the previous CLI before a new session uses this app's working folder.
        self.job.take();
        unsafe {
            let _ = WaitForSingleObject(HANDLE(self.process.as_raw_handle()), 1500);
        }
    }
}
pub fn process_guard(pid: u32) -> Result<ProcessGuard, String> {
    unsafe {
        let job = CreateJobObjectW(None, None).map_err(err)?;
        let owned = OwnedHandle::from_raw_handle(job.0);
        let mut limits = JOBOBJECT_EXTENDED_LIMIT_INFORMATION::default();
        limits.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
        SetInformationJobObject(
            job,
            JobObjectExtendedLimitInformation,
            &limits as *const _ as _,
            std::mem::size_of_val(&limits) as u32,
        )
        .map_err(err)?;
        let process = OpenProcess(
            PROCESS_SET_QUOTA | PROCESS_TERMINATE | PROCESS_SYNCHRONIZE,
            false,
            pid,
        )
        .map_err(err)?;
        let process_handle = OwnedHandle::from_raw_handle(process.0);
        AssignProcessToJobObject(job, process).map_err(err)?;
        Ok(ProcessGuard {
            job: Some(owned),
            process: process_handle,
        })
    }
}

pub struct Launch {
    pub bridge: PathBuf,
    pub target: PathBuf,
    workflow: String,
    pub cwd: PathBuf,
    _session: tempfile::TempDir,
}

impl Launch {
    pub fn new(resources: &Path, cwd: PathBuf) -> Result<Self, String> {
        let (bridge, workflow) = super::startup::components(resources)?;
        let session = tempfile::Builder::new()
            .prefix("excel-live-")
            .tempdir()
            .map_err(err)?;
        let target = session.path().join("xlmain.txt");
        fs::create_dir_all(&cwd).map_err(err)?;
        Ok(Self {
            bridge,
            target,
            workflow,
            cwd,
            _session: session,
        })
    }
    fn resolve_cli(&self) -> Result<(PathBuf, Option<PathBuf>), String> {
        let mut dirs: Vec<_> = env::split_paths(&env::var_os("PATH").unwrap_or_default())
            .filter(|p| p.is_absolute())
            .collect();
        if let Some(home) = env::var_os("USERPROFILE") {
            dirs.push(PathBuf::from(home).join(".local/bin"))
        }
        if let Some(appdata) = env::var_os("APPDATA") {
            dirs.push(PathBuf::from(appdata).join("npm"))
        }
        find_claude(&dirs).ok_or_else(||
            "未找到本机 Claude Code，请确认 claude --version 能在 Windows 终端运行，然后重启应用。".into()
        )
    }
    pub fn chat_command(
        &self,
        previous: Option<super::policy::Policy>,
        config: &Path,
    ) -> Result<(Command, super::policy::Policy), String> {
        let (exe, script) = self.resolve_cli()?;
        let mut cmd = Command::new(exe);
        if let Some(entry) = script {
            cmd.arg(entry);
        }
        cmd.creation_flags(CREATE_NO_WINDOW.0)
            .current_dir(&self.cwd);
        super::chat::arguments(&mut cmd, config, &self.workflow);
        let mut policy = super::policy::Policy::load(&self.cwd)?;
        if let Some(old) = previous {
            policy.inherit(&old);
        }
        cmd.args(policy.args());
        Ok((cmd, policy))
    }
    fn channel_paths(&self) -> Result<ChannelPaths, String> {
        let dir = tempfile::Builder::new()
            .prefix("session-")
            .tempdir_in(self._session.path())
            .map_err(err)?
            .keep();
        let turns = dir.join("turns");
        fs::create_dir(&turns).map_err(err)?;
        Ok(ChannelPaths {
            target: dir.join("window.txt"),
            config: dir.join("mcp.json"),
            turns,
        })
    }
    fn write_config(
        &self,
        paths: &ChannelPaths,
        binding: &super::binding::Binding,
        pipe: Option<&str>,
    ) -> Result<(), String> {
        let mcp = json!({"mcpServers":{"excel-live":{"type":"stdio","command":self.bridge,
            "args":pipe::mcp_args(pipe),"env":mcp_env(paths,&binding.binding_id)}}});
        fs::write(&paths.config, serde_json::to_vec(&mcp).map_err(err)?).map_err(err)
    }
    /// The classic channel: Claude launches `--mcp` itself and nothing stays running here.
    pub fn channel(&self, binding: &super::binding::Binding) -> Result<ChannelPaths, String> {
        let paths = self.channel_paths()?;
        self.write_config(&paths, binding, None)?;
        Ok(paths)
    }
    /// Like `channel`, but first tries one long-lived bridge host for this session.
    /// Its MCP entry is `--mcp --pipe <name>` only once the host reported ready.
    /// Any failure, including a bridge without `--host`, keeps the classic entry.
    /// The returned host must live exactly as long as the Claude session (see
    /// `session_guard`). Dropping it stops it and leaves a dead pipe behind.
    pub fn hosted_channel(
        &self,
        binding: &super::binding::Binding,
    ) -> Result<(ChannelPaths, Option<Host>), String> {
        let paths = self.channel_paths()?;
        let host = match Host::spawn(
            &self.bridge,
            &mcp_env(&paths, &binding.binding_id),
            pipe::READY_TIMEOUT,
        ) {
            Ok(host) => {
                crate::execution_log::record("host.ready", json!({}));
                Some(host)
            }
            Err(e) => {
                crate::execution_log::failure("host.fallback", &e);
                None
            }
        };
        self.write_config(&paths, binding, host.as_ref().map(Host::pipe))?;
        Ok((paths, host))
    }
}
pub struct ChannelPaths {
    pub target: PathBuf,
    pub config: PathBuf,
    pub turns: PathBuf,
}

// The MCP child and the host receive the same variables. Claude fills them into
// the child from mcp.json and the host gets them directly at spawn.
fn mcp_env(paths: &ChannelPaths, binding_id: &str) -> Value {
    json!({"EXCEL_SIDECAR_HWND_FILE":paths.target,"EXCEL_SIDECAR_BINDING_ID":binding_id,"EXCEL_SIDECAR_TURNS":paths.turns,"EXCEL_SIDECAR_REQUIRE_PLAN":"1"})
}

// One long-lived `ExcelComBridge.exe --host --pipe <name>` per Claude session.
// It is our own child in its own Job Object, never the user's Excel. It owns
// the CurrentUserOnly pipe and exits when its stdin closes. The Job is the
// backstop if this process dies first.
pub struct Host {
    pipe: String,
    stdin: Option<ChildStdin>,
    child: Child,
    // Dropped last: closing the Job kills whatever a stalled shutdown left.
    _guard: ProcessGuard,
}
impl Host {
    fn spawn(bridge: &Path, env: &Value, ready_timeout: Duration) -> Result<Self, String> {
        let pipe = pipe::pipe_name();
        let mut command = Command::new(bridge);
        command.args(["--host", "--pipe", &pipe]);
        for (name, value) in env.as_object().into_iter().flatten() {
            if let Some(value) = value.as_str() {
                command.env(name, value);
            }
        }
        let mut child = command
            .creation_flags(CREATE_NO_WINDOW.0)
            .stdin(Stdio::piped())
            .stdout(Stdio::piped())
            .stderr(Stdio::null())
            .spawn()
            .map_err(err)?;
        let guard = match process_guard(child.id()) {
            Ok(guard) => guard,
            Err(e) => {
                let _ = child.kill();
                let _ = child.wait();
                return Err(e);
            }
        };
        let stdout = child.stdout.take();
        let mut host = Self {
            pipe,
            stdin: child.stdin.take(),
            child,
            _guard: guard,
        };
        let ready = match stdout {
            Some(stdout) => pipe::await_ready(stdout, &host.pipe, ready_timeout),
            None => Err("Bridge host stdout unavailable".into()),
        };
        if let Err(e) = ready {
            host.shutdown(Duration::ZERO);
            return Err(e);
        }
        Ok(host)
    }
    pub fn pipe(&self) -> &str {
        &self.pipe
    }
    // Closing stdin asks the host to leave. A host that ignores it is killed.
    // Returns whether it exited by itself.
    fn shutdown(&mut self, grace: Duration) -> bool {
        drop(self.stdin.take());
        let start = Instant::now();
        loop {
            match self.child.try_wait() {
                Ok(Some(_)) => return true,
                Ok(None) if start.elapsed() < grace => thread::sleep(Duration::from_millis(30)),
                _ => break,
            }
        }
        let _ = self.child.kill();
        let _ = self.child.wait();
        false
    }
}
impl Drop for Host {
    fn drop(&mut self) {
        self.shutdown(Duration::from_millis(1500));
    }
}

// What a chat session owns besides its pipes: Claude's Job first, so the MCP
// relay is gone, then the host it talked to.
pub struct SessionGuard {
    _claude: ProcessGuard,
    _host: Option<Host>,
}
pub fn session_guard(host: Option<Host>) -> impl FnOnce(u32) -> Result<SessionGuard, String> {
    move |pid| {
        Ok(SessionGuard {
            _claude: process_guard(pid)?,
            _host: host,
        })
    }
}

// Resolve the npm shim to its underlying native executable or JS entrypoint.
// This preserves multi-line text, !, &, %, quotes and Unicode in the workflow.
fn find_claude(dirs: &[PathBuf]) -> Option<(PathBuf, Option<PathBuf>)> {
    for dir in dirs {
        let native = dir.join("claude.exe");
        if native.is_file() {
            return Some((native, None));
        }
        if !dir.join("claude.cmd").is_file() {
            continue;
        }
        let package = dir.join("node_modules/@anthropic-ai/claude-code");
        let exe = package.join("bin/claude.exe");
        if exe.is_file() {
            return Some((exe, None));
        }
        for entry in ["cli.js", "cli-wrapper.cjs"] {
            let script = package.join(entry);
            if script.is_file() {
                if let Some(node) = dirs
                    .iter()
                    .map(|d| d.join("node.exe"))
                    .find(|p| p.is_file())
                {
                    return Some((node, Some(script)));
                }
            }
        }
    }
    None
}

enum Control {
    Restart,
    Stop,
}
pub struct Watch {
    tx: Sender<Control>,
    join: Option<JoinHandle<()>>,
}
impl Watch {
    pub fn start(launch: &Launch, events: Events) -> Result<Self, String> {
        let bridge = launch.bridge.clone();
        let (tx, rx) = mpsc::channel();
        let join = thread::Builder::new()
            .name("excel-watch".into())
            .spawn(move || loop {
                let Some(binding) = events.snapshot().binding.filter(|b| b.valid) else {
                    if matches!(rx.recv(), Ok(Control::Restart)) {
                        continue;
                    }
                    break;
                };
                let result = monitor(&bridge, &binding.binding_id, &events, &rx);
                events.watch(&binding.binding_id, false);
                match result {
                    Ok(Control::Stop) => break,
                    Ok(Control::Restart) => continue,
                    Err(e) => {
                        crate::execution_log::failure("watch.failed", &e);
                        if matches!(
                            rx.recv_timeout(Duration::from_secs(2)),
                            Ok(Control::Stop) | Err(RecvTimeoutError::Disconnected)
                        ) {
                            break;
                        }
                    }
                }
            })
            .map_err(err)?;
        Ok(Self {
            tx,
            join: Some(join),
        })
    }
    pub fn restart(&self) -> Result<(), String> {
        self.tx.send(Control::Restart).map_err(err)
    }
}
impl Drop for Watch {
    fn drop(&mut self) {
        let _ = self.tx.send(Control::Stop);
        if let Some(worker) = self.join.take() {
            let _ = worker.join();
        }
    }
}
fn monitor(
    bridge: &Path,
    binding_id: &str,
    events: &Events,
    rx: &Receiver<Control>,
) -> Result<Control, String> {
    let mut child = Command::new(bridge)
        .arg("--watch")
        .env("EXCEL_SIDECAR_WATCH_PIPE", "1")
        .env_remove("EXCEL_SIDECAR_HWND_FILE")
        .env("EXCEL_SIDECAR_BINDING_ID", binding_id)
        .creation_flags(CREATE_NO_WINDOW.0)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .map_err(err)?;
    let _guard = match process_guard(child.id()) {
        Ok(guard) => guard,
        Err(e) => {
            let _ = child.kill();
            let _ = child.wait();
            return Err(e);
        }
    };
    let stdout = child.stdout.take().ok_or("Bridge stdout unavailable")?;
    let sink = events.clone();
    let lease = binding_id.to_string();
    events.watch(binding_id, true);
    let reader = thread::spawn(move || {
        for line in BufReader::new(stdout).lines().map_while(Result::ok) {
            if let Ok(data) = serde_json::from_str::<Value>(&line) {
                if !sink.snapshot().binding.is_some_and(|b| b.active(&lease)) {
                    break;
                }
                match data["event"].as_str() {
                    Some("selection_changed") => sink.selection(data),
                    Some("selection_unavailable") => sink.unavailable(
                        &lease,
                        data["message"]
                            .as_str()
                            .unwrap_or("Excel 暂时无法读取当前选区")
                            .to_owned(),
                    ),
                    _ => (),
                }
            }
        }
    });
    let control = loop {
        match rx.recv_timeout(Duration::from_millis(160)) {
            Ok(action) => break Ok(action),
            Err(RecvTimeoutError::Disconnected) => break Ok(Control::Stop),
            Err(RecvTimeoutError::Timeout) => {
                if reader.is_finished() || child.try_wait().map_err(err)?.is_some() {
                    break Err("选区监听意外退出，将自动重启".into());
                }
            }
        }
    };
    // A closed control pipe asks the STA to unsubscribe before exiting.
    drop(child.stdin.take());
    let start = Instant::now();
    while let Ok(None) = child.try_wait() {
        if start.elapsed() > Duration::from_millis(1500) {
            let _ = child.kill();
            break;
        }
        thread::sleep(Duration::from_millis(30));
    }
    let _ = child.wait();
    let _ = reader.join();
    control
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn launch_is_private_and_cleans_temp_files() {
        let root = tempfile::tempdir().unwrap();
        let dir = root.path().join("空 格 & paths");
        fs::create_dir_all(dir.join("resources")).unwrap();
        fs::write(dir.join("excel-com-bridge.exe"), []).unwrap();
        fs::write(dir.join("resources/AGENT_WORKFLOW_SPEC.md"), "a\nb").unwrap();
        let launch = Launch::new(&dir, dir.join("profile")).unwrap();
        let b=crate::binding::Binding::from_report(&json!({"event":"anchored","bindingId":"a".repeat(32),"workbookId":"b".repeat(64),"targetHwnd":"25","excelPid":3,"name":"A.xlsx","path":"C:/A.xlsx"}),None).unwrap();
        let one = launch.channel(&b).unwrap();
        let two = launch.channel(&b).unwrap();
        assert_ne!(one.turns, two.turns);
        assert_ne!(one.target, two.target);
        let config = one.config;
        let chat_config = two.config;
        let m: Value = serde_json::from_slice(&fs::read(&config).unwrap()).unwrap();
        let server = &m["mcpServers"]["excel-live"];
        assert_eq!(server["command"], json!(launch.bridge));
        // The classic channel never starts a host and never mentions a pipe.
        assert_eq!(server["args"], json!(["--mcp"]));
        assert_eq!(server["type"], "stdio");
        assert_eq!(server["env"]["EXCEL_SIDECAR_REQUIRE_PLAN"], "1");
        assert_eq!(server["env"]["EXCEL_SIDECAR_HWND_FILE"], json!(one.target));
        assert_eq!(server["env"]["EXCEL_SIDECAR_BINDING_ID"], b.binding_id);
        assert_eq!(server["env"]["EXCEL_SIDECAR_TURNS"], json!(one.turns));
        assert_eq!(launch.workflow, "a\nb");
        drop(launch);
        assert!(!config.exists());
        assert!(!chat_config.exists());
    }
    #[test]
    fn npm_shim_is_never_a_shell() {
        let root = tempfile::tempdir().unwrap();
        let path = root.path();
        let dirs = vec![path.to_owned()];
        fs::write(path.join("claude.cmd"), []).unwrap();
        assert!(find_claude(&dirs).is_none());
        let js = path.join("node_modules/@anthropic-ai/claude-code/cli.js");
        fs::create_dir_all(js.parent().unwrap()).unwrap();
        fs::write(&js, []).unwrap();
        fs::write(path.join("node.exe"), []).unwrap();
        assert_eq!(find_claude(&dirs), Some((path.join("node.exe"), Some(js))));
        fs::write(path.join("claude.exe"), []).unwrap();
        assert_eq!(find_claude(&dirs), Some((path.join("claude.exe"), None)));
    }

    fn binding() -> crate::binding::Binding {
        crate::binding::Binding::from_report(&json!({"event":"anchored","bindingId":"a".repeat(32),"workbookId":"b".repeat(64),"targetHwnd":"25","excelPid":3,"name":"A.xlsx","path":"C:/A.xlsx"}),None).unwrap()
    }
    fn launch_in(root: &Path) -> Launch {
        fs::create_dir_all(root.join("resources")).unwrap();
        fs::write(root.join("excel-com-bridge.exe"), []).unwrap();
        fs::write(root.join("resources/AGENT_WORKFLOW_SPEC.md"), "w").unwrap();
        Launch::new(root, root.join("profile")).unwrap()
    }
    // A stand-in for `ExcelComBridge.exe --host --pipe <name>`. %3 is the name.
    fn fake_host(dir: &Path, name: &str, lines: &[&str]) -> PathBuf {
        let path = dir.join(name);
        fs::write(&path, lines.join("\r\n")).unwrap();
        path
    }
    fn server(config: &Path) -> Value {
        let m: Value = serde_json::from_slice(&fs::read(config).unwrap()).unwrap();
        m["mcpServers"]["excel-live"].clone()
    }

    #[test]
    fn pipe_entry_differs_from_the_classic_one_only_in_its_args() {
        let root = tempfile::tempdir().unwrap();
        let launch = launch_in(root.path());
        let b = binding();
        let classic = launch.channel(&b).unwrap();
        let hosted = launch.channel_paths().unwrap();
        launch
            .write_config(&hosted, &b, Some("excel-live-ab"))
            .unwrap();
        let (classic, hosted) = (server(&classic.config), server(&hosted.config));
        assert_eq!(classic["args"], json!(["--mcp"]));
        assert_eq!(hosted["args"], json!(["--mcp", "--pipe", "excel-live-ab"]));
        for key in ["command", "type"] {
            assert_eq!(classic[key], hosted[key]);
        }
        let mut names: Vec<_> = hosted["env"].as_object().unwrap().keys().collect();
        names.sort();
        assert_eq!(
            names,
            [
                "EXCEL_SIDECAR_BINDING_ID",
                "EXCEL_SIDECAR_HWND_FILE",
                "EXCEL_SIDECAR_REQUIRE_PLAN",
                "EXCEL_SIDECAR_TURNS"
            ]
        );
        assert_eq!(hosted["env"]["EXCEL_SIDECAR_BINDING_ID"], b.binding_id);
    }

    #[test]
    fn a_bridge_without_a_working_host_keeps_the_classic_entry() {
        let root = tempfile::tempdir().unwrap();
        let mut launch = launch_in(root.path());
        let b = binding();
        // First an older bridge that rejects --host at once, then a file that cannot run.
        launch.bridge = fake_host(root.path(), "old.cmd", &["@exit /b 2"]);
        let (paths, host) = launch.hosted_channel(&b).unwrap();
        assert!(host.is_none());
        assert_eq!(server(&paths.config)["args"], json!(["--mcp"]));
        launch.bridge = root.path().join("excel-com-bridge.exe");
        let (paths, host) = launch.hosted_channel(&b).unwrap();
        assert!(host.is_none());
        assert_eq!(server(&paths.config)["args"], json!(["--mcp"]));
    }

    #[test]
    fn silent_host_is_killed_at_the_deadline() {
        let root = tempfile::tempdir().unwrap();
        let script = fake_host(root.path(), "silent.cmd", &["@more >nul"]);
        let launch = launch_in(root.path());
        let paths = launch.channel_paths().unwrap();
        let start = Instant::now();
        let env = mcp_env(&paths, &binding().binding_id);
        let result = Host::spawn(&script, &env, Duration::from_millis(400));
        assert!(result.is_err());
        assert!(start.elapsed() < Duration::from_secs(5));
    }

    #[test]
    fn host_gets_the_mcp_environment_and_leaves_when_stdin_closes() {
        let root = tempfile::tempdir().unwrap();
        let mut launch = launch_in(root.path());
        let record = root.path().join("seen.txt");
        launch.bridge = fake_host(
            root.path(),
            "host.cmd",
            &[
                "@echo off",
                &format!(
                    "(echo %1 %2 %EXCEL_SIDECAR_BINDING_ID% %EXCEL_SIDECAR_REQUIRE_PLAN%)>\"{}\"",
                    record.display()
                ),
                "echo {\"event\":\"host_ready\",\"pipe\":\"%~3\"}",
                "more >nul",
            ],
        );
        let b = binding();
        let (paths, host) = launch.hosted_channel(&b).unwrap();
        let mut host = host.expect("fake host reports ready");
        let args = server(&paths.config)["args"].clone();
        assert_eq!(args, json!(["--mcp", "--pipe", host.pipe()]));
        assert_eq!(
            fs::read_to_string(&record).unwrap().trim(),
            format!("--host --pipe {} 1", b.binding_id)
        );
        // Exits by itself once stdin is closed. Not the kill fallback.
        assert!(host.shutdown(Duration::from_secs(10)));
    }
}
