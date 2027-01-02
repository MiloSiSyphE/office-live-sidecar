mod binding;
use binding::{Binding, LOST};
mod bridge_manager;
mod chat;
mod execution_log;
use execution_log::{failure, record};
use serde_json::json;
use std::time::Instant;
mod import;
mod policy;
mod preferences;
mod recovery;
mod rewind;
mod settings;
use recovery::{chat_rewind, rewind_preview, Chats};
mod startup;
mod window_dock;

use bridge_manager::{Launch, Watch};
use serde::Serialize;
use serde_json::Value;
use std::sync::{Arc, Mutex};
use tauri::{ipc::Channel, AppHandle, Emitter, Manager, State, WebviewWindow};
use window_dock::Dock;

#[derive(Clone, Serialize, Default)]
struct Status {
    binding: Option<Binding>,
    excel: bool,
    watch: bool,
    #[serde(rename = "watchError")]
    watch_error: Option<String>,
    #[serde(skip)]
    target: isize,
    #[serde(rename = "dockError")]
    dock_error: Option<String>,
    docked: bool,
    pinned: bool,
    selection: Option<Value>,
}
#[derive(Clone)]
struct Events {
    app: AppHandle,
    state: Arc<Mutex<Status>>,
}
impl Events {
    fn snapshot(&self) -> Status {
        self.state.lock().unwrap_or_else(|e| e.into_inner()).clone()
    }
    fn update(&self, action: impl FnOnce(&mut Status)) {
        let mut status = self.state.lock().unwrap_or_else(|e| e.into_inner());
        action(&mut status);
        let _ = self.app.emit("status", &*status);
    }
    fn watch(&self, key: &str, watch: bool) {
        self.update(|s| {
            if s.require(key).is_err() {
                return;
            }
            record("watch.state", json!({"watch":watch,"bindingId":key}));
            s.watch = watch;
            s.watch_error = None;
            s.selection = None;
        });
    }
    fn unavailable(&self, key: &str, reason: String) {
        self.update(|status| {
            if status.require(key).is_err() {
                return;
            }
            if status.excel && status.watch_error.as_ref() != Some(&reason) {
                failure("watch.unavailable", &reason);
            }
            status.selection = None;
            status.watch_error = status.excel.then_some(reason);
        });
    }
    fn selection(&self, value: Value) {
        let mut status = self.state.lock().unwrap_or_else(|e| e.into_inner());
        if status.accept(value) {
            if let Some(selected) = status.selection.as_ref() {
                record(
                    "selection.changed",
                    json!({"rows":selected["rows"],"cols":selected["cols"]}),
                );
            }
            let _ = self.app.emit("selection_changed", &status.selection);
        }
    }
}
impl Status {
    fn current(&self) -> Result<&Binding, String> {
        self.binding
            .as_ref()
            .filter(|b| b.valid)
            .ok_or_else(|| LOST.into())
    }
    fn require(&self, expected: &str) -> Result<(), String> {
        if self.current()?.active(expected) {
            Ok(())
        } else {
            Err(LOST.into())
        }
    }
    fn session(&self, id: u32) -> Result<&Binding, String> {
        self.current().and_then(|b| {
            if b.session == Some(id) {
                Ok(b)
            } else {
                Err(LOST.into())
            }
        })
    }

    fn accept(&mut self, event: Value) -> bool {
        // Ignore frames already in the watch pipe during an XLMAIN switch.
        let source = event["targetHwnd"]
            .as_str()
            .and_then(|s| s.parse::<isize>().ok());
        if !self.excel
            || !self.watch
            || source != Some(self.target)
            || !self.binding.as_ref().is_some_and(|b| {
                b.allows(&event)
                    && event["areas"]
                        .as_array()
                        .is_none_or(|a| a.iter().all(|v| b.allows(v)))
            })
            || self.selection.as_ref() == Some(&event)
        {
            return false;
        }
        self.watch_error = None;
        self.selection = Some(event);
        true
    }
}
#[cfg(test)]
#[test]
fn late_watch_frames_cannot_replace_a_new_workbook() {
    let mut state = Status {
        excel: true,
        watch: true,
        target: 20,
binding:Some(Binding::from_report(&json!({"event":"anchored","bindingId":"a".repeat(32),"workbookId":"b".repeat(64),"targetHwnd":"20","excelPid":3,"name":"A.xlsx","path":"C:/A.xlsx"}),None).unwrap()),
        watch_error: Some("busy".into()),
        ..Default::default()
    };
    assert!(!state.accept(serde_json::json!({"targetHwnd":"10","sheet":"old"})));
    assert!(!state.accept(serde_json::json!({})));
    assert!(state.selection.is_none());
    let mut current = state.current().unwrap().context();
    current["sheet"] = json!("active");
    assert!(state.accept(current.clone()));
    assert!(state.watch_error.is_none());
    assert!(!state.accept(current));
    assert!(!state.accept(serde_json::json!({"targetHwnd":"10","sheet":"old"})));
    assert_eq!(state.selection.unwrap()["sheet"], "active");
}
// Stop the child while its target file is still alive, then unhook Win32.
struct Services {
    watch: Watch,
    dock: Dock,
    launch: Launch,
}
struct Host {
    turns: Mutex<std::path::PathBuf>,
    events: Events,
    services: Mutex<Option<Services>>,
}
impl Host {
    fn access<T>(&self, op: impl FnOnce(&Services) -> Result<T, String>) -> Result<T, String> {
        let services = self.services.lock().map_err(|e| e.to_string())?;
        op(services.as_ref().ok_or("Excel CC Sidecar 正在退出")?)
    }
}

#[tauri::command]
fn get_status(host: State<Host>) -> Status {
    host.events.snapshot()
}

#[tauri::command]
fn last_import(imports: State<import::Imports>) -> Option<Value> {
    imports
        .last
        .lock()
        .unwrap_or_else(|e| e.into_inner())
        .clone()
}

#[tauri::command]
async fn import_excel(
    english: Option<bool>,
    window: WebviewWindow,
    host: State<'_, Host>,
    path: Option<String>,
) -> Result<Option<Value>, Value> {
    let owner = window.hwnd().map_err(|e| e.to_string())?.0 as isize;
    let (workspace, bridge) =
        host.access(|s| Ok((s.launch.cwd.clone(), s.launch.bridge.clone())))?;
    let app = window.app_handle().clone();
    tauri::async_runtime::spawn_blocking(move || {
        let imports = app.state::<import::Imports>();
        let _lock = imports
            .busy
            .try_lock()
            .map_err(|_| "正在导入其他工作簿，请稍候。")?;
        let chats = app.state::<Chats>();
        let _gate = chats.gate.try_lock().map_err(|_| "会话切换中。")?;
        chats.idle()?;
        let started = Instant::now();
        record("import.started", json!({}));
        let result = import::win::import(
            owner,
            path,
            english.unwrap_or_default(),
            &workspace,
            &bridge,
            |progress| {
                let stage = if progress.starts_with("正在复制") {
                    "import.copy"
                } else if progress.starts_with("已创建") {
                    "import.staged"
                } else if progress.starts_with("正在用") {
                    "import.launch"
                } else if progress.starts_with("等待") {
                    "import.wait"
                } else if progress.starts_with("正在检查") {
                    "import.scan_sheet"
                } else {
                    "import.inspect"
                };
                record(stage, json!({"durationMs":started.elapsed().as_millis()}));
                let _ = app.emit("import_progress", progress);
            },
        )
        .inspect_err(|e| failure("import.failed", e))?;
        if let Some(owner) = result {
            activate(&app, owner).map(Some)
        } else {
            record("import.cancelled", json!({}));
            Ok(None)
        }
    })
    .await
    .map_err(|e| e.to_string())?
}

// Commit only a verified owner. Dropping an uncommitted candidate neither
// closes the previous owner nor changes its pending UI state.
fn trace_visibility(report: &Value) {
    if let Some(items) = report["visibility"].as_array() {
        for item in items {
            let axis = if item["axis"] == "rows" {
                "hiddenRows"
            } else {
                "hiddenColumns"
            };
            let mut row = json!({"bindingId":report["bindingId"],"probes":item["probes"],"unknownSpans":item["unknown"].as_array().map(Vec::len),"ok":item["hiddenCount"].is_u64()});
            row[axis] = item["hiddenCount"].clone();
            record("diagnosis.visibility", row)
        }
    }
}
fn activate(app: &AppHandle, owner: import::Owner) -> Result<Value, Value> {
    let imports = app.state::<import::Imports>();
    let owner = imports.accept_or_hold(owner)?;
    let book = Binding::from_report(&owner.packet, owner.original())?;
    install_owner(app, owner, book, || {
        let chat = app.state::<Chats>();
        chat.current().close();
        chat.history
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .reset(0);
        Ok(())
    })
    .map_err(Value::String)
}

// Import starts an empty conversation. Rewind, in contrast, has already
// prepared a fork against this owner. Commit only after both checks pass,
// while the caller still holds the chat gate and the workbook switch lock.
fn install_owner(
    app: &AppHandle,
    mut owner: import::Owner,
    book: Binding,
    commit_session: impl FnOnce() -> Result<(), String>,
) -> Result<Value, String> {
    let imports = app.state::<import::Imports>();
    let host = app.state::<Host>();
    let (hwnd, pid) = import::identity(&owner.packet)?;
    owner.require_live()?;
    let report = owner.packet.clone();
    let key = book.binding_id.clone();
    let previous = host.events.snapshot().binding;
    let layout = host.access(|s| s.dock.imported(hwnd, pid));
    if let Err(reason) = owner.require_live().and_then(|()| commit_session()) {
        let _ = host.access(|s| match previous.filter(|b| b.valid) {
            Some(b) => s
                .dock
                .imported(b.target_hwnd.parse().unwrap_or(0), b.excel_pid),
            None => s.dock.clear(),
        });
        return Err(reason);
    }
    *imports.last.lock().unwrap_or_else(|e| e.into_inner()) = Some(report.clone());
    record(
        "binding.open",
        json!({"bindingId":key,"hwnd":hwnd,"pid":pid,"copy":owner.original().is_none(),"sheets":report["sheets"],"partial":report["partial"]}),
    );
    trace_visibility(&report);
    host.events.update(|s| {
        s.binding = Some(book);
        s.excel = true;
        s.target = hwnd;
        s.selection = None;
        s.watch = false;
        s.watch_error = None;
        s.dock_error = layout.err();
    });
    let _ = host.access(|s| s.watch.restart());
    imports.clear_retry();
    let events = host.events.clone();
    std::thread::spawn(move || {
        loop {
            if !events.snapshot().binding.is_some_and(|b| b.active(&key)) {
                break;
            }
            let reason = match owner
                .events
                .recv_timeout(std::time::Duration::from_millis(200))
            {
                Ok(packet) => packet["message"].as_str().unwrap_or(LOST).to_owned(),
                Err(std::sync::mpsc::RecvTimeoutError::Timeout)
                    if matches!(owner.child.try_wait(), Ok(None)) =>
                {
                    continue
                }
                _ => LOST.into(),
            };
            // A late owner exit cannot invalidate a replacement, even on a recycled HWND.
            if let Some(chats) = events.app.try_state::<Chats>() {
                let _gate = chats.gate.lock().unwrap_or_else(|e| e.into_inner());
                invalidate(&events, &key, reason);
            }
            break;
        }
    });
    Ok(report)
}
fn invalidate(events: &Events, key: &str, reason: String) {
    if !events.snapshot().binding.is_some_and(|b| b.active(key)) {
        return;
    }
    let chat = events.app.state::<Chats>();
    chat.current().close();
    events.update(|s| {
        if let Some(b) = s.binding.as_mut() {
            b.invalidate(reason);
        }
        s.excel = false;
        s.watch = false;
        s.target = 0;
        s.selection = None;
        s.watch_error = None;
    });
    record("binding.lost", json!({"bindingId":key}));
    let _ = events.app.state::<Host>().access(|s| {
        s.watch.restart()?;
        s.dock.clear()
    });
}
#[tauri::command]
async fn list_workbooks(app: AppHandle) -> Result<Value, String> {
    tauri::async_runtime::spawn_blocking(move || {
        let (cwd, path) = app
            .state::<Host>()
            .access(|s| Ok((s.launch.cwd.clone(), s.launch.bridge.clone())))?;
        let owner = import::win::spawn_owner(&path, &cwd, None, None, |_| {})?;
        if !owner.packet["workbooks"].is_array() {
            return Err("无法读取工作簿列表。".into());
        }
        Ok(owner.packet["workbooks"].clone())
    })
    .await
    .map_err(|e| e.to_string())?
}
#[tauri::command]
async fn connect_workbook(app: AppHandle, candidate: Value) -> Result<Value, Value> {
    tauri::async_runtime::spawn_blocking(move || {
        let imports = app.state::<import::Imports>();
        let _busy = imports.busy.try_lock().map_err(|_| "正在切换工作簿。")?;
        let chats = app.state::<Chats>();
        let _gate = chats.gate.try_lock().map_err(|_| "会话切换中。")?;
        chats.idle()?;
        let (cwd, path) = app
            .state::<Host>()
            .access(|s| Ok((s.launch.cwd.clone(), s.launch.bridge.clone())))?;
        let owner = import::win::spawn_owner(&path, &cwd, Some(&candidate), None, |msg| {
            let _ = app.emit("import_progress", msg);
        })
        .inspect_err(|e| failure("binding.connect_failed", e))?;
        activate(&app, owner)
    })
    .await
    .map_err(|e| e.to_string())?
}
#[tauri::command]
async fn retry_workbook_binding(app: AppHandle, retry_id: String) -> Result<Value, Value> {
    tauri::async_runtime::spawn_blocking(move || {
        let imports = app.state::<import::Imports>();
        let _busy = imports.busy.try_lock().map_err(|_| "正在切换工作簿。")?;
        let chats = app.state::<Chats>();
        let _gate = chats.gate.try_lock().map_err(|_| "会话切换中。")?;
        chats.idle()?;
        let owner = imports.take_retry(&retry_id)?;
        record(
            "binding.retry",
            json!({"copy":owner.original().is_none(),"pid":owner.packet["excelPid"]}),
        );
        let owner = owner
            .retry(|msg| {
                let _ = app.emit("import_progress", msg);
            })
            .inspect_err(|e| failure("binding.retry_failed", e))?;
        activate(&app, owner)
    })
    .await
    .map_err(|e| e.to_string())?
}
#[tauri::command]
async fn dismiss_binding_retry(app: AppHandle, retry_id: String) -> Result<(), String> {
    tauri::async_runtime::spawn_blocking(move || {
        if let Ok(owner) = app.state::<import::Imports>().take_retry(&retry_id) {
            record(
                "binding.dismissed",
                json!({"copy":owner.original().is_none()}),
            );
            drop(owner);
        }
    })
    .await
    .map_err(|e| e.to_string())
}
#[tauri::command]
fn set_copy_access(
    host: State<Host>,
    chat: State<Chats>,
    binding_id: String,
    enabled: bool,
) -> Result<Status, String> {
    let _gate = chat.gate.try_lock().map_err(|_| "会话切换中。")?;
    chat.idle()?;
    let mut b = host.events.snapshot().current()?.clone();
    b.access(&binding_id, enabled)?;
    if let Some(id) = b.session {
        chat.current().copy_access(id, enabled)?;
    }
    host.events.update(|s| {
        if let Some(current) = &mut s.binding {
            current.copy_access = enabled;
        }
    });
    record(
        "permission.copy",
        json!({"bindingId":binding_id,"enabled":enabled}),
    );
    Ok(host.events.snapshot())
}
#[tauri::command]
async fn retry_diagnosis(app: AppHandle, binding_id: String) -> Result<Value, String> {
    tauri::async_runtime::spawn_blocking(move||{
        let imports=app.state::<import::Imports>();
        let _lock=imports.busy.try_lock().map_err(|_| "正在检查或切换工作簿。")?;
        app.state::<Chats>().idle()?;
        let host=app.state::<Host>();
        let last=imports.last.lock().map_err(|e|e.to_string())?.clone().ok_or("请先导入工作簿。")?;
        if last["bindingId"]!=binding_id{return Err(LOST.into());}
        let check=||host.events.snapshot().require(&binding_id);
        check()?;
        let (workspace,bridge)=host.access(|s|Ok((s.launch.cwd.clone(),s.launch.bridge.clone())))?;
        let start=Instant::now();
        record("diagnosis.retry",json!({}));
        let report=import::win::retry(&bridge,&workspace,&last,|progress|{let _=app.emit("import_progress",progress);})
            .inspect_err(|e|failure("diagnosis.retry_failed",e))?;
        check()?;
        trace_visibility(&report);record("diagnosis.retried",json!({"durationMs":start.elapsed().as_millis(),"partial":report["partial"],"failedChecks":report["failures"].as_array().map(Vec::len)}));
        *imports.last.lock().map_err(|e|e.to_string())?=Some(report.clone());
        Ok(report)
    }).await.map_err(|e|e.to_string())?
}

#[tauri::command]
async fn export_logs(
    english: Option<bool>,
    window: WebviewWindow,
    host: State<'_, Host>,
) -> Result<Option<String>, String> {
    let owner = window.hwnd().map_err(|e| e.to_string())?.0 as isize;
    let state = host.events.snapshot();
    record(
        "logs.requested",
        json!({"watch":state.watch,
        "excel":state.excel,"pinned":state.pinned,"docked":state.docked,"hwnd":state.target}),
    );
    tauri::async_runtime::spawn_blocking(move || {
        execution_log::export(owner, english.unwrap_or_default())
    })
    .await
    .map_err(|e| e.to_string())?
    .inspect_err(|e| failure("logs.failed", e))
}

#[tauri::command]
async fn set_docked(
    binding_id: String,
    host: State<'_, Host>,
    enabled: bool,
) -> Result<(), String> {
    host.events.snapshot().require(&binding_id)?;
    record("dock.toggle", json!({"enabled":enabled}));
    host.access(|s| s.dock.set_enabled(enabled))
        .inspect_err(|e| failure("dock.toggle_failed", e))
}
#[tauri::command]
async fn snap_layout(binding_id: String, host: State<'_, Host>) -> Result<(), String> {
    host.events.snapshot().require(&binding_id)?;
    let result = host.access(|s| s.dock.snap());
    record("dock.snap", json!({"ok":result.is_ok()}));
    result.inspect_err(|e| failure("dock.snap_failed", e))
}
#[tauri::command]
async fn set_pinned(host: State<'_, Host>, enabled: bool) -> Result<(), String> {
    host.access(|s| s.dock.set_pinned(enabled))?;
    record("dock.pin", json!({"enabled":enabled}));
    host.events.update(|s| s.pinned = enabled);
    Ok(())
}
#[tauri::command]
fn restart_watch(binding_id: String, host: State<Host>) -> Result<(), String> {
    host.events.snapshot().require(&binding_id)?;
    record("watch.restart", json!({}));
    host.access(|s| s.watch.restart())
}

impl Host {
    fn with_excel(
        &self,
        id: u32,
        action: impl FnOnce(chat::Excel<'_>) -> Result<(), String>,
    ) -> Result<(), String> {
        // Keep the current dock snapshot stable while validating a reference
        // and pinning its HWND. Sending just queues a line for the writer.
        let state = self.events.state.lock().map_err(|e| e.to_string())?;
        let fallback = state.session(id)?.context();
        action(chat::Excel {
            hwnd: state.target,
            current: Some(state.selection.as_ref().unwrap_or(&fallback)),
        })
    }
}

#[tauri::command]
fn get_permission_policy(host: State<Host>, chat: State<Chats>) -> Result<Value, String> {
    if let Some(policy) = chat.current().policy() {
        return Ok(policy.report());
    }
    host.access(|s| Ok(policy::Policy::load(&s.launch.cwd)?.report()))
}

#[tauri::command]
fn save_permission_policy(
    host: State<Host>,
    chat: State<Chats>,
    auto_mode: bool,
    regular_excel: bool,
    always: std::collections::BTreeSet<String>,
    session: std::collections::BTreeSet<String>,
) -> Result<Value, String> {
    let _guard = chat.gate.try_lock().map_err(|_| "会话切换中。")?;
    let rules = policy::Rules {
        auto_mode,
        regular_excel,
        always,
    };
    let result = host.access(|s| chat.current().configure(&s.launch.cwd, rules, session))?;
    let _ = host.events.app.emit("permission_status", &result);
    record(
        "permission.settings",
        json!({"autoMode":auto_mode,"regularExcel":regular_excel}),
    );
    Ok(result)
}

fn report_mode(app: &AppHandle, data: &Value) {
    if data.is_object() {
        let _ = app.emit("permission_status", data);
    }
}

#[tauri::command]
async fn chat_start(
    host: State<'_, Host>,
    chat: State<'_, Chats>,
    binding_id: String,
    output: Channel<Value>,
) -> Result<u32, String> {
    let _guard = chat.gate.try_lock().map_err(|_| "会话切换中。")?;
    chat.idle()?;
    let state = host.events.snapshot();
    state.require(&binding_id)?;
    let book = state.current()?;
    let allow = book.session.is_none() && book.copy_access;
    record("chat.start", json!({"bindingId":binding_id}));
    host.access(|s| {
        let (paths, relay) = s.launch.hosted_channel(book)?;
        let cmd = s.launch.chat_command(None, &paths.config)?;
        *host.turns.lock().map_err(|e| e.to_string())? = paths.turns;
        let app = host.events.app.clone();
        report_mode(&app, &cmd.1.report());

        let timeline = chat.history.clone();
        chat.current().start(
            cmd,
            paths.target,
            move |id, packet| {
                recovery::observe(&timeline, id, &packet);
                if packet["event"] == "exit" {
                    app.state::<Host>().events.update(|s| {
                        if let Some(b) = &mut s.binding {
                            b.end_session(id);
                        }
                    });
                }
                report_mode(&app, &packet["permissionStatus"]);
                output.send(packet).is_ok()
            },
            bridge_manager::session_guard(relay),
        )
    })
    .inspect(|id| {
        chat.history
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .reset(*id);
        if allow {
            let _ = chat.current().copy_access(*id, true);
        }
        host.events.update(|s| {
            if let Some(b) = &mut s.binding {
                b.session = Some(*id);
                b.copy_access = allow;
            }
        });
        record("chat.spawned", json!({"id":id,"bindingId":binding_id}));
    })
    .inspect_err(|e| failure("chat.start_failed", e))
}
#[tauri::command]
async fn chat_lock(
    host: State<'_, Host>,
    chat: State<'_, Chats>,
    id: u32,
    selection: Value,
) -> Result<(), String> {
    host.with_excel(id, |excel| chat.current().lock(id, &selection, excel))
        .inspect(|_| record("selection.locked", json!({"id":id})))
        .inspect_err(|e| failure("selection.lock_failed", e))
}
#[tauri::command]
#[allow(clippy::too_many_arguments)]
async fn chat_send(
    host: State<'_, Host>,
    chat: State<'_, Chats>,
    id: u32,
    text: String,
    selection: Option<Value>,
    locked: bool,
    references: Option<Vec<chat::Pinned>>,
    mode: Option<String>,
    english: Option<bool>,
) -> Result<(), String> {
    let _guard = chat.gate.try_lock().map_err(|_| "正在回退或切换会话。")?;
    let imports = host.events.app.state::<import::Imports>();
    let _book = imports
        .busy
        .try_lock()
        .map_err(|_| "工作簿切换中，请稍候。")?;
    let (root, defaults) = host.access(|s| {
        Ok((
            host.turns.lock().map_err(|e| e.to_string())?.clone(),
            preferences::load(&s.launch.cwd)?.context(),
        ))
    })?;
    let active = chat.current();
    if selection.is_some() || locked {
        return Err("请先用添加引用固定目标。".into());
    }
    host.with_excel(id,|excel| {
        let mut history = chat.history.lock().map_err(|e| e.to_string())?;
        let name = excel.current.and_then(|v| v["workbook"].as_str());
        let refs=references.unwrap_or_default();
        let key = history.begin(&root,id,excel.hwnd,name,|dir| {
            active.send_task(id,chat::TurnInput{english:english.unwrap_or_default(),text:&text,selection:selection.as_ref(),locked,excel,preferences:&defaults,mode:mode.as_deref().unwrap_or("auto"),references:&refs,dir})
        })?;
        record("turn.sent", json!({"id":id,"bindingId":excel.current.map(|v|&v["bindingId"]),"turnId":key,"locked":locked||!refs.is_empty(),"referenceCount":refs.len()}));
        Ok(())
    })
    .inspect_err(|e| failure("turn.send_failed", e))
}
#[tauri::command]
async fn chat_permission(
    app: AppHandle,
    scope: Option<String>,
    chat: State<'_, Chats>,
    id: u32,
    request_id: String,
    allow: bool,
    answers: Option<std::collections::BTreeMap<String, String>>,
) -> Result<(), String> {
    let _gate = chat.gate.try_lock().map_err(|_| "会话切换中。")?;
    app.state::<Host>().events.snapshot().session(id)?;
    let scope = if allow {
        scope.as_deref().unwrap_or("once")
    } else {
        "once"
    };
    let report = chat
        .current()
        .permission_scoped(id, &request_id, allow, answers, scope)
        .inspect_err(|e| failure("permission.failed", e))?;
    report_mode(&app, &report);
    record(
        "permission.reply",
        json!({"id":id,"allow":allow,"scope":scope}),
    );
    Ok(())
}
#[tauri::command]
async fn chat_interrupt(chat: State<'_, Chats>, id: u32) -> Result<(), String> {
    record("turn.interrupt", json!({"id":id}));
    chat.current().interrupt(id)
}
#[tauri::command]
async fn chat_stop(host: State<'_, Host>, chat: State<'_, Chats>, id: u32) -> Result<(), String> {
    record("chat.stop", json!({"id":id}));
    chat.current().stop(id);
    host.events.update(|s| {
        if let Some(b) = &mut s.binding {
            b.end_session(id);
        }
    });
    Ok(())
}

pub fn run() {
    startup::diagnostics::install();
    record("app.start", json!({}));
    let app = tauri::Builder::default()
        .manage(Chats::default())
        .manage(import::Imports::default())
        .setup(|app| {
            let main = app
                .get_webview_window("main")
                .ok_or("Main window unavailable")?;
            let events = Events {
                app: app.handle().clone(),
                state: Arc::new(Mutex::new(Status::default())),
            };
            let launch = Launch::new(
                &app.path().resource_dir()?,
                app.path().app_local_data_dir()?.join("ClaudeWorkspace"),
            )?;
            let status = events.clone();
            let ui=events.clone();
            let dock = Dock::start(
                main.hwnd()?.0 as isize,
                launch.target.clone(),
                move |binding| {
                    record("dock.state",json!({"hwnd":binding.hwnd,"docked":binding.docked,"ok":binding.error.is_none()}));
                    if let Some(e)=&binding.error{failure("dock.error",e);}
                    status.update(|s| {
                        s.docked=binding.docked;
                        s.dock_error=binding.error;
                    })
                },
                move || {
                    if let Ok(b)=ui.snapshot().current(){let _=ui.app.emit("attach_selection",&b.binding_id);}
                },
            )?;
            let watch = Watch::start(&launch, events.clone())?;
            app.manage(Host {
                turns:Mutex::default(),
                events,
                services: Mutex::new(Some(Services {
                    watch,
                    dock,
                    launch,
                })),
            });
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            get_status,
            get_permission_policy,
            save_permission_policy,
            retry_diagnosis,
            settings::get_excel_preferences,
            settings::check_references,
            settings::locate_reference,
            settings::save_excel_preferences,
            settings::preview_excel_preferences,
            settings::sample_excel_style,
            rewind_preview,
            chat_rewind,
            export_logs,
            import_excel,
            last_import,
            set_docked,
            set_pinned,
            snap_layout,
            restart_watch,
            chat_start,
            chat_lock,
            chat_send,
            chat_permission,
            chat_interrupt,
            chat_stop,
            list_workbooks,
            connect_workbook,
            retry_workbook_binding,
            dismiss_binding_retry,
            set_copy_access
        ])
        .build(tauri::generate_context!())
        .expect("Excel CC Sidecar setup failed");
    app.run(|app, event| {
        if matches!(event, tauri::RunEvent::Ready) {
            startup::diagnostics::ready();
        }
        if matches!(event, tauri::RunEvent::Exit) {
            let host = app.state::<Host>();
            let services = host
                .services
                .lock()
                .unwrap_or_else(|e| e.into_inner())
                .take();
            host.events
                .state
                .lock()
                .unwrap_or_else(|e| e.into_inner())
                .binding = None;
            app.state::<import::Imports>().clear_retry();
            app.state::<Chats>().current().close();
            drop(services);
        }
    });
}
