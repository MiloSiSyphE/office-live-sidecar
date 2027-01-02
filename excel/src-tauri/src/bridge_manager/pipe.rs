//! Pure helpers for the optional named-pipe channel between Claude's MCP relay
//! and one long-lived bridge host. Nothing here touches a Windows API, so the
//! logic is exercised by ordinary unit tests. Access control lives in the host,
//! which creates the pipe as CurrentUserOnly. The name only has to be unique.
use serde_json::Value;
use std::{
    collections::hash_map::RandomState,
    hash::{BuildHasher, Hasher},
    io::{BufRead, BufReader, Read},
    sync::mpsc::{self, RecvTimeoutError},
    thread,
    time::{Duration, SystemTime, UNIX_EPOCH},
};

/// How long the host may take to report that its pipe is listening.
pub const READY_TIMEOUT: Duration = Duration::from_secs(5);
const MAX_LINE: u64 = 8 * 1024;

/// `excel-live-` plus 128 random bits from the per-process OS-seeded hasher keys.
pub fn pipe_name() -> String {
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_nanos();
    let mut name = String::from("excel-live-");
    for _ in 0..2 {
        // Each RandomState carries fresh keys, so the halves are independent.
        let mut hasher = RandomState::new().build_hasher();
        hasher.write_u32(std::process::id());
        hasher.write_u128(nanos);
        name.push_str(&format!("{:016x}", hasher.finish()));
    }
    name
}

/// The host's one-line readiness report: `{"event":"host_ready","pipe":"<name>"}`.
pub fn parse_host_ready(line: &str, pipe: &str) -> bool {
    let line = line.trim_start_matches('\u{feff}').trim();
    serde_json::from_str::<Value>(line)
        .is_ok_and(|v| v["event"] == "host_ready" && v["pipe"].as_str() == Some(pipe))
}

/// Arguments of the MCP server entry. A pipe is used only once its host is ready.
pub fn mcp_args(pipe: Option<&str>) -> Vec<String> {
    let mut args = vec!["--mcp".to_owned()];
    if let Some(name) = pipe {
        args.extend(["--pipe".to_owned(), name.to_owned()]);
    }
    args
}

/// Wait for the ready line on the host's stdout. The reader thread keeps
/// draining until EOF so a chatty host can never block on a full pipe, and it
/// drops its sender when the stream ends so an early exit fails immediately.
pub fn await_ready<R: Read + Send + 'static>(
    stdout: R,
    pipe: &str,
    timeout: Duration,
) -> Result<(), String> {
    let (tx, rx) = mpsc::channel::<()>();
    let expected = pipe.to_owned();
    thread::Builder::new()
        .name("excel-host-stdout".into())
        .spawn(move || {
            let mut ready = Some(tx);
            let mut reader = BufReader::new(stdout);
            let mut line = Vec::new();
            loop {
                line.clear();
                match (&mut reader).take(MAX_LINE).read_until(b'\n', &mut line) {
                    Ok(0) | Err(_) => break,
                    Ok(_) => {
                        if ready.is_some()
                            && parse_host_ready(&String::from_utf8_lossy(&line), &expected)
                        {
                            if let Some(tx) = ready.take() {
                                let _ = tx.send(());
                            }
                        }
                    }
                }
            }
        })
        .map_err(|e| e.to_string())?;
    match rx.recv_timeout(timeout) {
        Ok(()) => Ok(()),
        Err(RecvTimeoutError::Timeout) => Err("桥接宿主未在限定时间内就绪".into()),
        Err(RecvTimeoutError::Disconnected) => Err("桥接宿主在就绪前退出".into()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::{collections::HashSet, io::Cursor, time::Instant};

    #[test]
    fn mcp_args_use_the_pipe_only_when_the_host_is_ready() {
        assert_eq!(mcp_args(None), ["--mcp"]);
        assert_eq!(
            mcp_args(Some("excel-live-ab")),
            ["--mcp", "--pipe", "excel-live-ab"]
        );
    }

    #[test]
    fn ready_line_must_name_this_pipe() {
        let ok = r#"{"event":"host_ready","pipe":"excel-live-ab"}"#;
        assert!(parse_host_ready(ok, "excel-live-ab"));
        assert!(parse_host_ready(&format!("{ok}\r\n"), "excel-live-ab"));
        assert!(parse_host_ready(&format!("\u{feff}{ok}"), "excel-live-ab"));
        assert!(parse_host_ready(
            r#"{"pipe":"excel-live-ab","event":"host_ready","pid":4}"#,
            "excel-live-ab"
        ));
        assert!(!parse_host_ready(ok, "excel-live-cd"));
        assert!(!parse_host_ready(
            r#"{"event":"host_started","pipe":"excel-live-ab"}"#,
            "excel-live-ab"
        ));
        assert!(!parse_host_ready(
            r#"{"event":"host_ready"}"#,
            "excel-live-ab"
        ));
        assert!(!parse_host_ready(
            r#"{"event":"host_ready","pipe":7}"#,
            "excel-live-ab"
        ));
        for junk in ["", "host_ready", "[]", "null", "{", "Usage: --mcp"] {
            assert!(!parse_host_ready(junk, "excel-live-ab"), "{junk:?}");
        }
    }

    #[test]
    fn pipe_names_are_unique_hex_and_short() {
        let names: HashSet<_> = (0..2000).map(|_| pipe_name()).collect();
        assert_eq!(names.len(), 2000);
        for name in &names {
            let hex = name.strip_prefix("excel-live-").unwrap();
            assert_eq!(hex.len(), 32);
            assert!(hex.bytes().all(|b| b.is_ascii_hexdigit()));
        }
    }

    #[test]
    fn ready_is_found_after_unrelated_output() {
        let out = "warming up\n\u{0}\u{1}junk\n{\"event\":\"host_ready\",\"pipe\":\"p\"}\nlater\n";
        assert!(await_ready(Cursor::new(out.as_bytes().to_vec()), "p", READY_TIMEOUT).is_ok());
    }

    #[test]
    fn early_exit_or_wrong_pipe_fails_without_waiting() {
        for out in [
            &b""[..],
            b"Unknown option --host\n",
            b"{\"event\":\"host_ready\",\"pipe\":\"other\"}\n",
            b"{\"event\":\"host_ready\",\"pipe\":\"p\"}", // no newline, but complete JSON
        ] {
            let start = Instant::now();
            let result = await_ready(Cursor::new(out.to_vec()), "p", Duration::from_secs(30));
            assert!(start.elapsed() < Duration::from_secs(5));
            // A final unterminated line still counts. Everything else is a failure.
            assert_eq!(result.is_ok(), out.ends_with(b"\"p\"}"), "{out:?}");
        }
    }

    struct Silent(mpsc::Receiver<Vec<u8>>);
    impl Read for Silent {
        fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
            match self.0.recv() {
                Ok(chunk) => {
                    buf[..chunk.len()].copy_from_slice(&chunk);
                    Ok(chunk.len())
                }
                Err(_) => Ok(0),
            }
        }
    }

    #[test]
    fn silent_host_times_out_and_late_output_is_harmless() {
        let (tx, rx) = mpsc::channel();
        let start = Instant::now();
        let err = await_ready(Silent(rx), "p", Duration::from_millis(150)).unwrap_err();
        assert!(start.elapsed() >= Duration::from_millis(150));
        assert!(err.contains("限定时间"));
        // The reader outlives the wait. Output after the deadline must not panic.
        tx.send(b"{\"event\":\"host_ready\",\"pipe\":\"p\"}\n".to_vec())
            .unwrap();
        drop(tx);
    }

    #[test]
    fn output_after_ready_keeps_draining() {
        let mut out = b"{\"event\":\"host_ready\",\"pipe\":\"p\"}\n".to_vec();
        out.extend(std::iter::repeat_n(b'x', 256 * 1024));
        assert!(await_ready(Cursor::new(out), "p", READY_TIMEOUT).is_ok());
    }
}
