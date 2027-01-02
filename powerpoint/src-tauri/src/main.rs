#![cfg_attr(all(windows, not(debug_assertions)), windows_subsystem = "windows")]
#![cfg_attr(not(windows), allow(dead_code))]

mod bridge;
mod geometry;
#[cfg(windows)]
mod native;
#[cfg(windows)]
mod picker;

#[cfg(windows)]
mod windows_app {
    use crate::{bridge::Bridge, native::Native, picker as dialog};
    use serde_json::{json, Value};
    use tauri::{Emitter, Manager, State, WebviewWindow};

    #[tauri::command]
    async fn request(
        bridge: State<'_, Bridge>,
        op: String,
        args: Option<Value>,
    ) -> Result<Value, String> {
        bridge.request(op, args.unwrap_or_else(|| json!({}))).await
    }

    #[tauri::command]
    async fn dock(
        service: State<'_, Native>,
        title: Option<String>,
        mode: String,
    ) -> Result<bool, String> {
        service.dock(title.unwrap_or_default(), mode).await
    }

    #[tauri::command]
    async fn picker(
        window: WebviewWindow,
        kind: String,
        english: Option<bool>,
    ) -> Result<Option<String>, String> {
        let owner = window.hwnd().map_err(|e| e.to_string())?.0 as isize;
        tauri::async_runtime::spawn_blocking(move || {
            dialog::choose(owner, &kind, english.unwrap_or(false))
        })
        .await
        .map_err(|e| e.to_string())?
    }

    #[tauri::command]
    async fn picker_many(
        window: WebviewWindow,
        kind: String,
        english: Option<bool>,
    ) -> Result<Vec<String>, String> {
        let owner = window.hwnd().map_err(|e| e.to_string())?.0 as isize;
        tauri::async_runtime::spawn_blocking(move || {
            dialog::choose_many(owner, &kind, english.unwrap_or(false))
        })
        .await
        .map_err(|e| e.to_string())?
    }

    pub fn run() {
        let app = tauri::Builder::default()
            .setup(|app| {
                let own = app
                    .get_webview_window("main")
                    .ok_or("主窗口不可用")?
                    .hwnd()?
                    .0 as isize;
                let messages = app.handle().clone();
                app.manage(Bridge::start(move |message| {
                    let _ = messages.emit("bridge", message);
                }));
                let hotkeys = app.handle().clone();
                let warning = app.handle().clone();
                let state = app.handle().clone();
                app.manage(Native::start(
                    own,
                    move |value| {
                        let _ = state.emit("bridge", json!({"event":"docking","data":value}));
                    },
                    move || {
                        if let Some(panel) = hotkeys.get_webview_window("main") {
                            let _ = panel.unminimize();
                            let _ = panel.set_focus();
                        }
                        let _ = hotkeys.emit("reference", ());
                    },
                    move || {
                        let _ = warning.emit(
                            "bridge",
                            json!({"event":"warning","data":"Alt+L 已被占用，请使用引用按钮。"}),
                        );
                    },
                ));
                Ok(())
            })
            .invoke_handler(tauri::generate_handler![request, picker, picker_many, dock])
            .build(tauri::generate_context!())
            .expect("PowerPoint Live 无法启动，请检查 WebView2 Runtime");
        app.run(|app, event| {
            if let tauri::RunEvent::Exit = event {
                app.state::<Native>().stop();
                app.state::<Bridge>().close();
            }
        });
    }
}

#[cfg(windows)]
fn main() {
    windows_app::run();
}
#[cfg(not(windows))]
fn main() {
    eprintln!("PowerPoint Live requires the Windows desktop version of PowerPoint.");
}
