//! WinEvent hooks and hotkeys are owned by a single message-pump thread.
//! The UI and the COM bridge only exchange plain values with this thread.
#[cfg(windows)]
pub use win::Dock;
#[cfg(windows)]
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Binding {
    pub hwnd: isize,
    pub docked: bool,
    pub error: Option<String>,
}

#[cfg(any(windows, test))]
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct Frame {
    left: i32,
    top: i32,
    right: i32,
    bottom: i32,
}

#[cfg(any(windows, test))]
impl Frame {
    fn width(self) -> i32 {
        self.right - self.left
    }
    fn height(self) -> i32 {
        self.bottom - self.top
    }

    fn split(self) -> (Self, Self) {
        let x = self.left + (self.width() * 68 + 50) / 100;
        (Self { right: x, ..self }, Self { left: x, ..self })
    }

    fn panes(self, dpi: u32) -> (Self, Self) {
        // Monitor coordinates are physical. Reserve enough room for Chat at
        // higher scaling while keeping Excel at least half the screen wide.
        let min_chat = (316 * dpi.max(96) as i32 + 48) / 96;
        let x = self
            .split()
            .0
            .right
            .min(self.right - min_chat)
            .max(self.left + self.width() / 2);
        (Self { right: x, ..self }, Self { left: x, ..self })
    }

    // Use physical monitor coordinates, including negative origins. Excel can
    // be maximized: keep the sidecar reachable until the user requests a split.
    fn beside(self, excel: Self, dpi: u32, split: bool) -> Self {
        let width = if split {
            self.panes(dpi).1.width()
        } else {
            (420 * dpi.max(96) as i32 + 48) / 96
        }
        .min(self.width());
        let height = excel.height().min(self.height());
        let left = excel.right.clamp(self.left, self.right - width);
        let top = excel.top.clamp(self.top, self.bottom - height);
        Self {
            left,
            top,
            right: left + width,
            bottom: top + height,
        }
    }

    fn with_borders(self, outer: Self, visible: Self) -> Self {
        Self {
            left: self.left + outer.left - visible.left,
            top: self.top + outer.top - visible.top,
            right: self.right + outer.right - visible.right,
            bottom: self.bottom + outer.bottom - visible.bottom,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::Frame;
    const WORK: Frame = Frame {
        left: -1920,
        top: 40,
        right: 0,
        bottom: 1080,
    };

    #[test]
    fn two_windows_tile_the_monitor_at_each_dpi() {
        for dpi in [96, 120, 144, 168, 192] {
            for w in [720, 820, 960, 1180, 1366, 1920, 2559] {
                let client = Frame {
                    left: 0,
                    top: 0,
                    right: w * dpi / 96,
                    bottom: 739 * dpi / 96,
                };
                let (x, c) = client.panes(dpi as u32);
                assert_eq!(x.right, c.left);
                assert_eq!(x.width() + c.width(), client.width());
                assert!(c.width() >= 316 * dpi / 96);
                assert_eq!(x.height(), c.height());
                if w >= 1000 {
                    assert_eq!((x, c), client.split());
                }
            }
        }
    }

    #[test]
    fn split_uses_work_area_and_leaves_no_gap() {
        for width in [1280, 1366, 1920, 2559, 3840] {
            let work = Frame {
                left: -width,
                ..WORK
            };
            let (excel, side) = work.split();
            assert!((excel.width() * 100 - width * 68).abs() <= 50);
            assert_eq!(excel.width() + side.width(), width);
            assert_eq!(excel.right, side.left);
            assert_eq!(work.beside(excel, 96, true), side);
        }
    }

    #[test]
    fn follows_at_scaled_width_without_moving_excel() {
        let excel = Frame {
            left: -1800,
            top: 88,
            right: -900,
            bottom: 866,
        };
        let side = WORK.beside(excel, 144, false);
        assert_eq!(
            (side.left, side.top, side.width(), side.height()),
            (-900, 88, 630, 778)
        );
        assert_eq!(WORK.beside(excel, 96, false).width(), 420);
    }

    #[test]
    fn maximized_excel_keeps_sidecar_on_screen() {
        let side = WORK.beside(WORK, 96, false);
        assert_eq!(side, Frame { left: -420, ..WORK });
    }

    #[test]
    fn compensates_for_invisible_resize_borders() {
        let visible = Frame {
            left: 8,
            top: 0,
            right: 592,
            bottom: 792,
        };
        let outer = Frame {
            left: 0,
            top: 0,
            right: 600,
            bottom: 800,
        };
        let frame = WORK.with_borders(outer, visible);
        assert_eq!(
            frame,
            Frame {
                left: -1928,
                top: 40,
                right: 8,
                bottom: 1088
            }
        );
    }
}

#[cfg(windows)]
mod win {
    use super::{Binding, Frame};
    use std::{
        cell::Cell,
        fs,
        mem::size_of,
        path::PathBuf,
        sync::mpsc::{self, Sender},
        thread::{self, JoinHandle},
        time::{Duration, Instant},
    };
    use windows::Win32::{
        Foundation::{HWND, LPARAM, RECT, WPARAM},
        Graphics::{
            Dwm::{DwmGetWindowAttribute, DWMWA_CLOAKED, DWMWA_EXTENDED_FRAME_BOUNDS},
            Gdi::{GetMonitorInfoW, MonitorFromWindow, MONITORINFO, MONITOR_DEFAULTTONEAREST},
        },
        System::Threading::GetCurrentThreadId,
        UI::{
            Accessibility::{SetWinEventHook, UnhookWinEvent, HWINEVENTHOOK},
            HiDpi::{
                GetDpiForWindow, SetThreadDpiAwarenessContext,
                DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2,
            },
            Input::KeyboardAndMouse::{
                RegisterHotKey, UnregisterHotKey, MOD_ALT, MOD_NOREPEAT, VK_L,
            },
            WindowsAndMessaging::*,
        },
    };

    const REFRESH: u32 = WM_APP + 1;
    const COMMAND: u32 = WM_APP + 2;
    const ATTACH: i32 = 0x4c;
    const GONE: &str = "窗口跟随线程已退出";
    type Reply = Sender<Result<(), String>>;
    enum Action {
        Enable(bool, Reply),
        Pin(bool, Reply),
        Snap(Reply),
        Imported(isize, u32, Reply),
        Clear(Reply),
    }

    pub struct Dock {
        id: u32,
        commands: Sender<Action>,
        worker: Option<JoinHandle<()>>,
    }

    impl Dock {
        pub fn start(
            sidecar_hwnd: isize,
            hwnd_file: PathBuf,
            status: impl Fn(Binding) + Send + 'static,
            attach: impl Fn() + Send + 'static,
        ) -> Result<Self, String> {
            let (tx, rx) = mpsc::channel();
            let (ready, started) = mpsc::channel();
            let worker = thread::Builder::new()
                .name("excel-dock".into())
                .spawn(move || {
                    // Handles are reconstructed on this thread. The callback only
                    // posts messages; it never calls back into the UI or Excel.
                    let mut msg = MSG::default();
                    unsafe {
                        let _ = SetThreadDpiAwarenessContext(
                            DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2,
                        );
                        let _ = PeekMessageW(&mut msg, None, 0, 0, PM_NOREMOVE);
                    }
                    let mut state = State {
                        side: HWND(sidecar_hwnd as *mut _),
                        excel: HWND::default(),
                        file: hwnd_file,
                        status: Box::new(status),
                        published: None,
                        binding: None,
                        error: None,
                        enabled: true,
                        pinned: false,
                        split: false,
                        hotkey: false,
                        minimized: false,
                        was_visible: false,
                        foreground: false,
                        hooks: Vec::new(),
                        timer: 0,
                    };
                    let init = state.install().and_then(|_| state.select());
                    if let Err(e) = init {
                        let _ = ready.send(Err(e));
                        return;
                    }
                    if ready.send(Ok(unsafe { GetCurrentThreadId() })).is_err() {
                        return;
                    }
                    state.refresh();
                    while unsafe { GetMessageW(&mut msg, None, 0, 0) }.0 > 0 {
                        match msg.message {
                            COMMAND => {
                                for action in rx.try_iter() {
                                    state.command(action);
                                }
                            }
                            REFRESH | WM_TIMER => {
                                PENDING.set(false);
                                state.refresh();
                            }
                            WM_HOTKEY if msg.wParam.0 == ATTACH as usize => {
                                if state.select().is_ok() && state.hotkey && state.focused() {
                                    unsafe {
                                        if IsIconic(state.side).as_bool() {
                                            let _ = ShowWindowAsync(state.side, SW_RESTORE);
                                        }
                                        let _ = SetForegroundWindow(state.side);
                                    }
                                    attach();
                                }
                            }
                            _ => unsafe {
                                let _ = DispatchMessageW(&msg);
                            },
                        }
                    }
                })
                .map_err(|e| e.to_string())?;
            let id = started
                .recv_timeout(Duration::from_secs(4))
                .map_err(|_| GONE.to_string())??;
            Ok(Self {
                id,
                commands: tx,
                worker: Some(worker),
            })
        }

        fn post(&self, action: Action) -> Result<(), String> {
            self.commands.send(action).map_err(|_| GONE.to_string())?;
            unsafe { PostThreadMessageW(self.id, COMMAND, WPARAM(0), LPARAM(0)) }
                .map_err(|e| e.to_string())
        }

        pub fn set_enabled(&self, enabled: bool) -> Result<(), String> {
            self.request(|reply| Action::Enable(enabled, reply))
        }

        pub fn set_pinned(&self, enabled: bool) -> Result<(), String> {
            self.request(|reply| Action::Pin(enabled, reply))
        }

        fn request(&self, action: impl FnOnce(Reply) -> Action) -> Result<(), String> {
            let (tx, rx) = mpsc::channel();
            self.post(action(tx))?;
            rx.recv_timeout(Duration::from_secs(3))
                .map_err(|_| "窗口响应超时，请检查 Excel 是否有未处理的对话框。".to_owned())?
        }
        pub fn imported(&self, handle: isize, pid: u32) -> Result<(), String> {
            self.request(|reply| Action::Imported(handle, pid, reply))
        }
        pub fn clear(&self) -> Result<(), String> {
            self.request(Action::Clear)
        }
        pub fn snap(&self) -> Result<(), String> {
            self.request(Action::Snap)
        }
    }

    impl Drop for Dock {
        fn drop(&mut self) {
            let _ = unsafe { PostThreadMessageW(self.id, WM_QUIT, WPARAM(0), LPARAM(0)) };
            if let Some(worker) = self.worker.take() {
                if worker.is_finished() {
                    let _ = worker.join();
                }
            }
        }
    }

    thread_local! {
        static TARGET: Cell<isize> = const { Cell::new(0) };
        static PENDING: Cell<bool> = const { Cell::new(false) };
    }

    // WINEVENT_OUTOFCONTEXT delivers on the registering thread and can reenter.
    // Only coalesce a wake-up; no RefCell borrows or shared pointers cross FFI.
    unsafe extern "system" fn on_event(
        _: HWINEVENTHOOK,
        event: u32,
        hwnd: HWND,
        object: i32,
        child: i32,
        _: u32,
        _: u32,
    ) {
        if event != EVENT_SYSTEM_FOREGROUND
            && (object != 0 || child != 0 || hwnd.0 as isize != TARGET.get())
        {
            return;
        }
        if !PENDING.replace(true)
            && unsafe { PostThreadMessageW(GetCurrentThreadId(), REFRESH, WPARAM(0), LPARAM(0)) }
                .is_err()
        {
            PENDING.set(false);
        }
    }

    struct State {
        side: HWND,
        excel: HWND,
        file: PathBuf,
        status: Box<dyn Fn(Binding)>,
        binding: Option<Binding>,
        error: Option<String>,
        published: Option<isize>,
        enabled: bool,
        pinned: bool,
        split: bool,
        hotkey: bool,
        minimized: bool,
        was_visible: bool,
        foreground: bool,
        hooks: Vec<HWINEVENTHOOK>,
        timer: usize,
    }

    impl State {
        fn install(&mut self) -> Result<(), String> {
            if !unsafe { IsWindow(Some(self.side)) }.as_bool() {
                return Err("无法识别 Sidecar 窗口".into());
            }
            for (first, last) in [
                (EVENT_SYSTEM_FOREGROUND, EVENT_SYSTEM_FOREGROUND),
                (EVENT_OBJECT_LOCATIONCHANGE, EVENT_OBJECT_LOCATIONCHANGE),
                (EVENT_OBJECT_DESTROY, EVENT_OBJECT_DESTROY),
                (EVENT_SYSTEM_MINIMIZESTART, EVENT_SYSTEM_MINIMIZEEND),
            ] {
                let hook = unsafe {
                    SetWinEventHook(
                        first,
                        last,
                        None,
                        Some(on_event),
                        0,
                        0,
                        WINEVENT_OUTOFCONTEXT,
                    )
                };
                if hook.is_invalid() {
                    return Err(format!("无法监听窗口事件 {first:#x}"));
                }
                self.hooks.push(hook);
            }
            // Slow watchdog for Excel starting in the background and missed
            // events. Position changes and foreground switches use the hooks.
            self.timer = unsafe { SetTimer(None, 0, 800, None) };
            if self.timer == 0 {
                return Err("无法启动 Excel 窗口检测".into());
            }
            Ok(())
        }

        fn command(&mut self, action: Action) {
            match action {
                Action::Enable(on, reply) => {
                    self.enabled = on;
                    self.split = false;
                    self.error = None;
                    self.notify();
                    let _ = reply.send(Ok(()));
                    self.refresh();
                }
                Action::Pin(on, reply) => {
                    let after = if on { HWND_TOPMOST } else { HWND_NOTOPMOST };
                    let result = set_z_order(self.side, after).map_err(|e| e.to_string());
                    if result.is_ok() {
                        self.pinned = on;
                        self.foreground = false;
                    }
                    let _ = reply.send(result);
                    self.refresh();
                }
                Action::Snap(reply) => {
                    let result = self.snap();
                    self.error = result.as_ref().err().cloned();
                    self.notify();
                    let _ = reply.send(result);
                }
                Action::Imported(handle, pid, reply) => self.bind(handle, pid, reply),
                Action::Clear(reply) => {
                    self.update_hotkey(false);
                    let _ = reply.send(self.publish(HWND::default()));
                }
            }
        }
        fn bind(&mut self, handle: isize, pid: u32, reply: Reply) {
            let target = HWND(handle as *mut _);
            let result = (|| {
                let mut actual = 0;
                unsafe {
                    GetWindowThreadProcessId(target, Some(&mut actual));
                }
                if pid == 0 || pid != actual || !is_excel(target) {
                    return Err("未能核对副本的 Excel 窗口和进程。".into());
                }
                self.publish(target)
            })();
            self.error = result.as_ref().err().cloned();
            self.notify();
            let bound = result.is_ok();
            let _ = reply.send(result);
            if bound {
                self.update_hotkey(self.focused());
                self.follow();
                self.notify();
            }
        }

        fn notify(&mut self) {
            let state = Binding {
                hwnd: self.published.unwrap_or_default(),
                docked: self.enabled,
                error: self.error.clone(),
            };
            if self.binding.as_ref() != Some(&state) {
                self.binding = Some(state.clone());
                (self.status)(state);
            }
        }

        fn focused(&self) -> bool {
            !self.excel.is_invalid() && unsafe { GetForegroundWindow() } == self.excel
        }

        fn update_hotkey(&mut self, active: bool) {
            if active != self.hotkey {
                self.hotkey = active
                    && unsafe {
                        RegisterHotKey(None, ATTACH, MOD_ALT | MOD_NOREPEAT, VK_L.0 as u32)
                    }
                    .is_ok();
                if !active {
                    let _ = unsafe { UnregisterHotKey(None, ATTACH) };
                }
            }
        }

        fn select(&mut self) -> Result<(), String> {
            self.update_hotkey(self.focused());
            if !self.excel.is_invalid() && !excel_class(self.excel) {
                self.publish(HWND::default())?;
            }
            Ok(())
        }
        fn publish(&mut self, chosen: HWND) -> Result<(), String> {
            if self.excel != chosen {
                self.excel = chosen;
                self.error = None;
                self.was_visible = false;
                self.foreground = false;
                self.split = false;
                TARGET.set(chosen.0 as isize);
            }
            let handle = chosen.0 as isize;
            if self.published != Some(handle) {
                // Never expose a half-written decimal handle to the two
                // independent bridge processes.
                let tmp = self.file.with_extension("next");
                fs::write(&tmp, handle.to_string())
                    .and_then(|_| fs::rename(tmp, &self.file))
                    .map_err(|e| format!("无法更新 Excel 窗口标识：{e}"))?;
                self.published = Some(handle);
                self.notify();
            }
            Ok(())
        }

        fn refresh(&mut self) {
            let result = self.select();
            if let Err(error) = result {
                self.error = Some(error);
            } else {
                self.follow();
            }
            self.notify();
        }

        fn restore_side(&mut self) {
            if self.minimized {
                self.minimized = false;
                unsafe {
                    let _ = ShowWindowAsync(self.side, SW_SHOWNOACTIVATE);
                }
            }
        }

        fn follow(&mut self) {
            if !self.enabled {
                self.restore_side();
                return;
            }
            if self.excel.is_invalid() {
                self.restore_side();
                if !self.split
                    && !unsafe { IsIconic(self.side).as_bool() || IsZoomed(self.side).as_bool() }
                {
                    if let Ok(work) = work_area(self.side) {
                        self.split = place(
                            self.side,
                            work.panes(unsafe { GetDpiForWindow(self.side) }).1,
                            false,
                        )
                        .is_ok();
                    }
                }
                return;
            }
            if unsafe { IsIconic(self.excel) }.as_bool() {
                if self.was_visible && !unsafe { IsIconic(self.side) }.as_bool() {
                    self.minimized =
                        unsafe { ShowWindowAsync(self.side, SW_SHOWMINNOACTIVE) }.as_bool();
                }
                self.was_visible = false;
                self.foreground = false;
                return;
            }
            if unsafe { IsHungAppWindow(self.excel) }.as_bool() {
                return;
            }
            self.restore_side();
            self.was_visible = true;
            if unsafe { IsIconic(self.side).as_bool() || IsZoomed(self.side).as_bool() } {
                self.foreground = false;
                return;
            }
            // Split once when a new workbook window appears. Later location
            // events move the sidecar only, leaving user adjustments intact.
            if !self.split {
                if let Err(e) = self.split_current() {
                    // Do not repeatedly reposition a busy window every tick.
                    self.error = Some(e);
                    self.enabled = false;
                }
                return;
            }
            let Ok(work) = work_area(self.excel) else {
                return;
            };
            let Ok((_, excel)) = bounds(self.excel) else {
                return;
            };
            let dest = work.beside(excel, unsafe { GetDpiForWindow(self.excel) }, self.split);
            if let Err(error) = place(self.side, dest, false) {
                self.error = Some(error);
            }
            let active = self.focused();
            self.foreground = active && !self.pinned && (self.foreground || follow_foreground(self.side, self.excel));
        }

        fn snap(&mut self) -> Result<(), String> {
            self.select()?;
            self.split_current()
        }

        fn split_current(&mut self) -> Result<(), String> {
            if self.excel.is_invalid() {
                return Err("请先打开 Excel 工作簿".into());
            }
            let work = work_area(self.excel)?;
            if unsafe { IsHungAppWindow(self.excel) }.as_bool() {
                return Err("Excel 正忙，请稍后重新贴合。".into());
            }
            let (left, right) = work.panes(unsafe { GetDpiForWindow(self.excel) });
            for hwnd in [self.excel, self.side] {
                let needs_restore =
                    || unsafe { IsIconic(hwnd).as_bool() || IsZoomed(hwnd).as_bool() };
                if needs_restore() {
                    if !unsafe { ShowWindowAsync(hwnd, SW_SHOWNOACTIVATE) }.as_bool() {
                        return Err("无法还原窗口".into());
                    }
                    let until = Instant::now() + Duration::from_millis(750);
                    while needs_restore() {
                        if Instant::now() >= until {
                            return Err("窗口正忙，请稍后重新贴合".into());
                        }
                        thread::sleep(Duration::from_millis(10));
                    }
                }
            }
            if !is_excel(self.excel) {
                return Err("Excel 窗口已关闭".into());
            }
            place(self.excel, left, true)?;
            place(self.side, right, !self.focused())?;
            self.foreground = self.focused() && !self.pinned && follow_foreground(self.side, self.excel);
            self.minimized = false;
            self.enabled = true;
            self.error = None;
            self.split = true;
            Ok(())
        }
    }

    impl Drop for State {
        fn drop(&mut self) {
            unsafe {
                if self.hotkey {
                    let _ = UnregisterHotKey(None, ATTACH);
                }
                if self.timer != 0 {
                    let _ = KillTimer(None, self.timer);
                }
                for hook in self.hooks.drain(..) {
                    let _ = UnhookWinEvent(hook);
                }
            }
            let _ = fs::remove_file(&self.file);
        }
    }

    fn excel_class(hwnd: HWND) -> bool {
        let mut class = [0u16; 32];
        !hwnd.is_invalid()
            && unsafe { GetClassNameW(hwnd, &mut class) } == 6
            && class[..6].iter().copied().eq("XLMAIN".encode_utf16())
    }
    fn is_excel(hwnd: HWND) -> bool {
        unsafe {
            if !excel_class(hwnd) || !IsWindowVisible(hwnd).as_bool() {
                return false;
            }
            // Ignore windows on a different virtual desktop.
            let mut cloaked = 0u32;
            let _ = DwmGetWindowAttribute(
                hwnd,
                DWMWA_CLOAKED,
                (&raw mut cloaked).cast(),
                size_of::<u32>() as _,
            );
            cloaked == 0
        }
    }

    impl TryFrom<RECT> for Frame {
        type Error = String;
        fn try_from(r: RECT) -> Result<Self, String> {
            if r.right <= r.left || r.bottom <= r.top {
                return Err("无效的窗口尺寸".into());
            }
            Ok(Self {
                left: r.left,
                top: r.top,
                right: r.right,
                bottom: r.bottom,
            })
        }
    }

    fn work_area(hwnd: HWND) -> Result<Frame, String> {
        let monitor = unsafe { MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST) };
        let mut info = MONITORINFO {
            cbSize: size_of::<MONITORINFO>() as _,
            ..Default::default()
        };
        if !unsafe { GetMonitorInfoW(monitor, &mut info) }.as_bool() {
            return Err("无法读取显示器工作区".into());
        }
        info.rcWork.try_into()
    }

    fn bounds(hwnd: HWND) -> Result<(Frame, Frame), String> {
        let mut raw = RECT::default();
        unsafe { GetWindowRect(hwnd, &mut raw) }.map_err(|e| e.to_string())?;
        let outer = Frame::try_from(raw)?;
        let mut visible = RECT::default();
        let dwm = unsafe {
            DwmGetWindowAttribute(
                hwnd,
                DWMWA_EXTENDED_FRAME_BOUNDS,
                (&raw mut visible).cast(),
                size_of::<RECT>() as _,
            )
        };
        let frame = dwm
            .ok()
            .and_then(|_| Frame::try_from(visible).ok())
            .unwrap_or(outer);
        Ok((outer, frame))
    }

    fn set_z_order(side: HWND, after: HWND) -> windows::core::Result<()> {
        let flags = SWP_NOACTIVATE | SWP_NOOWNERZORDER | SWP_NOSIZE | SWP_NOMOVE;
        unsafe { SetWindowPos(side, Some(after), 0, 0, 0, 0, flags) }
    }

    fn follow_foreground(side: HWND, excel: HWND) -> bool {
        let place = |after| set_z_order(side, after).is_ok();
        let topmost = |hwnd| unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) & WS_EX_TOPMOST.0 as isize != 0 };
        let adjacent = || unsafe { GetWindow(excel, GW_HWNDNEXT).ok() == Some(side) && !topmost(side) };
        let normal_band = || {
            if topmost(side) {
                place(HWND_NOTOPMOST);
                if topmost(side) {
                    place(HWND_BOTTOM);
                }
            }
            !topmost(side)
        };
        let ready = || unsafe {
            GetForegroundWindow() == excel && IsWindowVisible(side).as_bool()
                && !IsIconic(side).as_bool() && !IsHungAppWindow(side).as_bool()
        };
        if !ready() || !normal_band() {
            return false;
        }
        if topmost(excel) {
            return place(HWND_TOP) && normal_band();
        }
        if adjacent() || (place(excel) && adjacent()) {
            return true;
        }
        let (Ok((_, a)), Ok((_, b))) = (bounds(excel), bounds(side)) else {
            return false;
        };
        if a.left < b.right && b.left < a.right && a.top < b.bottom && b.top < a.bottom {
            return false;
        }
        if !ready() || !normal_band() {
            return false;
        }
        // A maximized third-party window can block a normal-band insertion.
        // Promote only our HWND, then always demote before checking focus again.
        place(HWND_TOPMOST);
        if !normal_band() || !ready() || topmost(excel) {
            return false;
        }
        place(excel);
        normal_band() && adjacent()
    }

    fn place(hwnd: HWND, target: Frame, raise: bool) -> Result<(), String> {
        let (outer, visible) = bounds(hwnd)?;
        if visible == target && !raise {
            return Ok(());
        }
        let position = target.with_borders(outer, visible);
        let mut flags = SWP_ASYNCWINDOWPOS | SWP_NOACTIVATE | SWP_NOOWNERZORDER;
        if !raise {
            flags |= SWP_NOZORDER;
        }
        if visible == target {
            flags |= SWP_NOSIZE | SWP_NOMOVE;
        }
        unsafe {
            SetWindowPos(
                hwnd,
                Some(HWND_TOP),
                position.left,
                position.top,
                position.width(),
                position.height(),
                flags,
            )
        }
        .map_err(|e| format!("调整窗口失败：{e}"))
    }
}
