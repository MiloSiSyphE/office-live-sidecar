//! Follow a top-level PowerPoint frame without reparenting Office or activating it.
use crate::geometry::{self, BoxPx};
use std::{
    mem::size_of,
    ptr::{null, null_mut},
    sync::mpsc::{self, Receiver, Sender},
    thread,
    time::Duration,
};
use tokio::sync::oneshot;
use windows_sys::Win32::{
    Foundation::{HWND, RECT},
    Graphics::{
        Dwm::{DwmGetWindowAttribute, DWMWA_EXTENDED_FRAME_BOUNDS},
        Gdi::{GetMonitorInfoW, MonitorFromWindow, MONITORINFO, MONITOR_DEFAULTTONEAREST},
    },
    UI::{
        HiDpi::GetDpiForWindow,
        Input::KeyboardAndMouse::{RegisterHotKey, UnregisterHotKey, MOD_ALT, MOD_NOREPEAT},
        WindowsAndMessaging::*,
    },
};

const FRAME: &str = "PPTFrameClass";
const SHORTCUT_ID: i32 = 1239;
enum Event {
    Dock(String, String, oneshot::Sender<Result<bool, String>>),
    Stop,
}
pub struct Native(Sender<Event>);

impl Native {
    pub fn start(
        own: isize,
        state: impl Fn(&str) + Send + 'static,
        hotkey: impl Fn() + Send + 'static,
        failed: impl Fn() + Send + 'static,
    ) -> Self {
        let (tx, rx) = mpsc::channel();
        thread::spawn(move || monitor(own as HWND, rx, state, hotkey, failed));
        Self(tx)
    }

    pub async fn dock(&self, title: String, mode: String) -> Result<bool, String> {
        let (tx, rx) = oneshot::channel();
        self.0
            .send(Event::Dock(title, mode, tx))
            .map_err(|_| "贴合服务已停止")?;
        rx.await.map_err(|_| "贴合服务已停止")?
    }
    pub fn stop(&self) {
        let _ = self.0.send(Event::Stop);
    }
}

fn monitor(
    own: HWND,
    rx: Receiver<Event>,
    state: impl Fn(&str),
    hotkey: impl Fn(),
    failed: impl Fn(),
) {
    let mut enabled = false;
    let mut wanted = String::new();
    let mut retries = 0;
    let mut last = "";
    let mut target: HWND = null_mut();
    let mut last_foreground: HWND = null_mut();
    let mut pinned: HWND = null_mut();
    let mut raise_on_split = false;
    // With a null HWND this thread owns the shortcut and pumps WM_HOTKEY.
    let registered = unsafe {
        RegisterHotKey(
            null_mut(),
            SHORTCUT_ID,
            MOD_ALT | MOD_NOREPEAT,
            u32::from(b'L'),
        ) != 0
    };
    if !registered {
        failed();
    }
    loop {
        let mut msg = MSG::default();
        while unsafe { PeekMessageW(&mut msg, null_mut(), WM_HOTKEY, WM_HOTKEY, PM_REMOVE) } != 0 {
            if msg.wParam == SHORTCUT_ID as usize {
                hotkey();
            }
        }
        match rx.recv_timeout(Duration::from_millis(110)) {
            Ok(Event::Stop) | Err(mpsc::RecvTimeoutError::Disconnected) => break,
            Ok(Event::Dock(title, mode, reply)) => {
                let outcome = match mode.as_str() {
                    "pause" => {
                        enabled = false;
                        Ok(true)
                    }
                    "follow" | "split" => {
                        wanted = title;
                        enabled = true;
                        target = null_mut();
                        let split = mode == "split";
                        retries = if split { 12 } else { 0 };
                        raise_on_split = split;
                        pinned = null_mut();
                        last_foreground = null_mut();
                        arrange(
                            own,
                            &mut target,
                            &mut pinned,
                            &wanted,
                            split,
                            &mut raise_on_split,
                        )
                    }
                    _ => Err("无法识别的贴合方式".into()),
                };
                if outcome.is_err() {
                    retries = 0;
                }
                last = "";
                let _ = reply.send(outcome);
            }
            Err(mpsc::RecvTimeoutError::Timeout) if enabled => {
                let retry = retries > 0 && (raise_on_split || !adjacent(own, target));
                if retry {
                    retries -= 1;
                } else {
                    retries = 0;
                }
                if arrange(
                    own,
                    &mut target,
                    &mut pinned,
                    &wanted,
                    retry,
                    &mut raise_on_split,
                )
                .is_err()
                {
                    retries = 0;
                }
                if !target.is_null() && ready_to_follow(own, target) {
                    let foreground = unsafe { GetForegroundWindow() };
                    if foreground != last_foreground && foreground == target {
                        if follow_foreground(own, target) {
                            last_foreground = foreground;
                        }
                    } else {
                        if foreground != last_foreground && foreground == own {
                            raise(target, own);
                        }
                        last_foreground = foreground;
                    }
                } else {
                    last_foreground = null_mut();
                }
            }
            _ => (),
        }
        let observed = if !enabled {
            "paused"
        } else if !is_frame(target) {
            "waiting"
        } else if unsafe { IsIconic(target) != 0 || IsIconic(own) != 0 } {
            "minimized"
        } else if adjacent(own, target) {
            "docked"
        } else if retries > 0 {
            "moving"
        } else {
            "detached"
        };
        if observed != last {
            state(observed);
            last = observed;
        }
    }
    if registered {
        unsafe {
            UnregisterHotKey(null_mut(), SHORTCUT_ID);
        }
    }
}

fn rect(r: RECT) -> BoxPx {
    BoxPx {
        x: r.left,
        y: r.top,
        w: r.right - r.left,
        h: r.bottom - r.top,
    }
}

fn is_frame(w: HWND) -> bool {
    let mut text = [0u16; 128];
    if w.is_null() || unsafe { IsWindowVisible(w) } == 0 {
        return false;
    }
    let len = unsafe { GetClassNameW(w, text.as_mut_ptr(), text.len() as i32) };
    len > 0 && String::from_utf16_lossy(&text[..len as usize]).eq_ignore_ascii_case(FRAME)
}

fn window_title(hwnd: HWND) -> String {
    let mut value = [0u16; 1024];
    let n = unsafe { GetWindowTextW(hwnd, value.as_mut_ptr(), value.len() as i32) };
    String::from_utf16_lossy(&value[..n.max(0) as usize])
}

// COM DocumentWindow.HWND is not exposed via IDispatch on every Office build.
// Enumerate only visible PowerPoint frames. Never resize an unrelated deck.
fn locate(target: &mut HWND, wanted: &str) -> bool {
    *target = null_mut();
    let class: Vec<u16> = FRAME.encode_utf16().chain(std::iter::once(0)).collect();
    let mut w: HWND = null_mut();
    let mut candidate: HWND = null_mut();
    for _ in 0..512 {
        w = unsafe { FindWindowExW(null_mut(), w, class.as_ptr(), null()) };
        if w.is_null() {
            *target = candidate;
            return !candidate.is_null();
        }
        if is_frame(w) && geometry::matches_name(&window_title(w), wanted) {
            if !candidate.is_null() {
                return false;
            }
            candidate = w;
        }
    }
    false
}

fn adjacent(own: HWND, target: HWND) -> bool {
    if !is_frame(target) {
        return false;
    }
    if let (Some((_, ppt)), Some((_, side))) = (bounds(target), bounds(own)) {
        return geometry::aligned(ppt, side);
    }
    false
}

fn work_area(frame: HWND) -> Option<BoxPx> {
    let mut data = MONITORINFO {
        cbSize: size_of::<MONITORINFO>() as u32,
        ..Default::default()
    };
    let display = unsafe { MonitorFromWindow(frame, MONITOR_DEFAULTTONEAREST) };
    if unsafe { GetMonitorInfoW(display, &mut data) } == 0 {
        return None;
    }
    Some(rect(data.rcWork))
}

// Account for the invisible resizing margin in GetWindowRect on Windows 10+.
// The user sees DWM's bounds, but SetWindowPos accepts the outer rectangle.
fn bounds(w: HWND) -> Option<(BoxPx, BoxPx)> {
    let mut raw = RECT::default();
    let mut visible = RECT::default();
    if unsafe { GetWindowRect(w, &mut raw) } == 0 {
        return None;
    }
    let result = unsafe {
        DwmGetWindowAttribute(
            w,
            DWMWA_EXTENDED_FRAME_BOUNDS as u32,
            (&mut visible as *mut RECT).cast(),
            size_of::<RECT>() as u32,
        )
    };
    if result < 0 || visible.bottom <= visible.top || visible.right <= visible.left {
        visible = raw;
    }
    Some((rect(raw), rect(visible)))
}

const POSITION_FLAGS: SET_WINDOW_POS_FLAGS =
    SWP_NOACTIVATE | SWP_NOOWNERZORDER | SWP_ASYNCWINDOWPOS;

fn raise(w: HWND, after: HWND) -> bool {
    unsafe {
        SetWindowPos(
            w,
            after,
            0,
            0,
            0,
            0,
            POSITION_FLAGS | SWP_NOSIZE | SWP_NOMOVE,
        ) != 0
    }
}

fn follow_foreground(own: HWND, target: HWND) -> bool {
    let flags = SWP_NOACTIVATE | SWP_NOOWNERZORDER | SWP_NOSIZE | SWP_NOMOVE;
    let place = |after| unsafe { SetWindowPos(own, after, 0, 0, 0, 0, flags) != 0 };
    let topmost = |w| unsafe { GetWindowLongPtrW(w, GWL_EXSTYLE) & WS_EX_TOPMOST as isize != 0 };
    let placed = || unsafe { GetWindow(target, GW_HWNDNEXT) == own && !topmost(own) };
    let keep_normal_band = || {
        if topmost(own) {
            place(HWND_NOTOPMOST);
        }
        if topmost(own) {
            // HWND_BOTTOM also clears topmost if demotion did not take effect.
            place(HWND_BOTTOM);
        }
        !topmost(own)
    };

    if unsafe { IsHungAppWindow(own) != 0 || GetForegroundWindow() != target } {
        return false;
    }
    if !keep_normal_band() {
        return false;
    }
    if topmost(target) {
        // Keep the sidebar in the normal band even if PowerPoint is topmost.
        let raised = place(HWND_TOP);
        return keep_normal_band() && raised;
    }
    if placed() || (place(target) && placed()) {
        return true;
    }
    if !keep_normal_band() {
        return false;
    }
    // Avoid flashing over the editor if its placement has not settled yet.
    let Some((_, ppt)) = bounds(target) else {
        return false;
    };
    let Some((_, sidebar)) = bounds(own) else {
        return false;
    };
    let overlaps = ppt.x < sidebar.x + sidebar.w
        && sidebar.x < ppt.x + ppt.w
        && ppt.y < sidebar.y + sidebar.h
        && sidebar.y < ppt.y + ppt.h;
    if overlaps || unsafe { GetForegroundWindow() != target } || !ready_to_follow(own, target) {
        return false;
    }
    // A normal-band request from a background process can leave the sidebar
    // behind a maximized window. Promote and demote synchronously on our HWND.
    place(HWND_TOPMOST);
    if !keep_normal_band() || unsafe { GetForegroundWindow() != target } || topmost(target) {
        return false;
    }
    place(target);
    keep_normal_band() && placed()
}

fn position(w: HWND, goal: BoxPx, bring_to_top: bool) -> bool {
    let Some((raw, seen)) = bounds(w) else {
        return false;
    };
    if seen == goal {
        return !bring_to_top || raise(w, HWND_TOP);
    }
    let flags = POSITION_FLAGS | if bring_to_top { 0 } else { SWP_NOZORDER };
    unsafe {
        SetWindowPos(
            w,
            HWND_TOP,
            goal.x + raw.x - seen.x,
            goal.y + raw.y - seen.y,
            goal.w + raw.w - seen.w,
            goal.h + raw.h - seen.h,
            flags,
        ) != 0
    }
}

fn in_slide_show(ppt: HWND) -> bool {
    // A visible slide show in the editor's process may be on another monitor.
    let class: Vec<u16> = "screenClass"
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();
    let mut ppt_pid = 0;
    unsafe { GetWindowThreadProcessId(ppt, &mut ppt_pid) };
    if ppt_pid == 0 {
        return false;
    }
    let mut show = null_mut();
    for _ in 0..512 {
        show = unsafe { FindWindowExW(null_mut(), show, class.as_ptr(), null()) };
        if show.is_null() {
            return false;
        }
        let mut show_pid = 0;
        unsafe {
            GetWindowThreadProcessId(show, &mut show_pid);
            if show_pid == ppt_pid && IsWindowVisible(show) != 0 && IsIconic(show) == 0 {
                return true;
            }
        }
    }
    true
}

fn ready_to_follow(own: HWND, ppt: HWND) -> bool {
    unsafe {
        IsIconic(ppt) == 0
            && IsIconic(own) == 0
            && IsZoomed(own) == 0
            && IsHungAppWindow(ppt) == 0
            && !in_slide_show(ppt)
    }
}

fn arrange(
    own: HWND,
    target: &mut HWND,
    pinned: &mut HWND,
    wanted: &str,
    split: bool,
    raise_on_split: &mut bool,
) -> Result<bool, String> {
    if !locate(target, wanted) || (!pinned.is_null() && *target != *pinned) {
        *target = null_mut();
        return Ok(false);
    }
    let ppt = *target;
    *pinned = ppt;
    if unsafe { IsHungAppWindow(ppt) != 0 } || in_slide_show(ppt) {
        return Ok(false);
    }
    let result = match work_area(ppt) {
        Some(work) => work,
        None => return Ok(false),
    };
    let dpi = unsafe { GetDpiForWindow(ppt) };
    if split {
        let Some((left, right)) = geometry::split(result, dpi) else {
            return Err("当前显示器工作区太窄，请降低显示缩放或暂停贴合。".into());
        };
        // Do not synchronously enter a busy Office message loop.
        for h in [ppt, own] {
            if unsafe { IsZoomed(h) != 0 || IsIconic(h) != 0 } {
                unsafe {
                    ShowWindowAsync(h, SW_SHOWNOACTIVATE);
                }
                for _ in 0..20 {
                    thread::sleep(Duration::from_millis(25));
                    if unsafe { IsZoomed(h) == 0 && IsIconic(h) == 0 } {
                        break;
                    }
                }
                if unsafe { IsZoomed(h) != 0 || IsIconic(h) != 0 } {
                    return Ok(false);
                }
            }
        }
        if !locate(target, wanted) || *target != ppt {
            *target = null_mut();
            return Ok(false);
        }
        if !ready_to_follow(own, ppt) {
            return Ok(false);
        }
        let placed = position(ppt, left, *raise_on_split) && position(own, right, *raise_on_split);
        if placed {
            *raise_on_split = false;
        }
        return Ok(placed);
    }
    if unsafe { IsIconic(ppt) != 0 || IsIconic(own) != 0 || IsZoomed(own) != 0 } {
        return Ok(false);
    }
    let (Some((_, frame)), Some((_, side))) = (bounds(ppt), bounds(own)) else {
        return Ok(false);
    };
    Ok(position(
        own,
        geometry::follow(result, frame, side.w, dpi),
        false,
    ))
}
