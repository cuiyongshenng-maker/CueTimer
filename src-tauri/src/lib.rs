use serde::Serialize;
use std::process::Command;
use std::sync::Mutex;
use std::time::Duration;
use tauri::{
    image::Image,
    menu::{Menu, MenuItem, PredefinedMenuItem},
    tray::TrayIconBuilder,
    AppHandle, Emitter, Manager, PhysicalPosition, PhysicalSize, State, WebviewWindow, WindowEvent,
    Wry,
};
use tauri_plugin_global_shortcut::{Code, GlobalShortcutExt, Modifiers, Shortcut, ShortcutState};

#[derive(Clone, Copy)]
struct SavedBounds {
    position: PhysicalPosition<i32>,
    size: PhysicalSize<u32>,
}

#[derive(Clone, Copy, Debug, PartialEq)]
struct ShowRect {
    left: f64,
    top: f64,
    width: f64,
    height: f64,
}

#[derive(Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OverlayState {
    pub click_through: bool,
    pub is_fullscreen: bool,
    pub is_transparent: bool,
    pub timer_running: bool,
    pub ppt_bind_enabled: bool,
    pub ppt_target_slide: u32,
    pub ppt_auto_start: bool,
    pub ppt_align: String,
    pub ppt_current_slide: Option<u32>,
    pub ppt_in_slideshow: bool,
    pub ppt_hidden_by_slide: bool,
    pub ppt_permission_denied: bool,
}

#[derive(Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PptDetectResult {
    pub slide: Option<u32>,
    pub in_slideshow: bool,
    pub running: bool,
    pub permission_denied: bool,
    pub error: Option<String>,
}

#[derive(Debug, Clone, PartialEq)]
enum PptProbe {
    NotRunning,
    Idle,
    Edit { slide: u32, ppt_frontmost: bool },
    Show { slide: u32, rect: Option<ShowRect> },
    PermissionDenied(String),
    Error(String),
}

struct TrayItems {
    toggle_run: MenuItem<Wry>,
    click_through: MenuItem<Wry>,
    bg_mode: MenuItem<Wry>,
    fullscreen: MenuItem<Wry>,
    ppt_bind: MenuItem<Wry>,
}

struct AppState {
    click_through: Mutex<bool>,
    is_fullscreen: Mutex<bool>,
    is_transparent: Mutex<bool>,
    timer_running: Mutex<bool>,
    ppt_bind_enabled: Mutex<bool>,
    ppt_target_slide: Mutex<u32>,
    ppt_auto_start: Mutex<bool>,
    ppt_align: Mutex<String>,
    ppt_current_slide: Mutex<Option<u32>>,
    ppt_in_slideshow: Mutex<bool>,
    ppt_last_show_rect: Mutex<Option<ShowRect>>,
    ppt_saved_edit_bounds: Mutex<Option<SavedBounds>>,
    ppt_saved_show_bounds: Mutex<Option<SavedBounds>>,
    ppt_hidden_by_slide: Mutex<bool>,
    ppt_permission_denied: Mutex<bool>,
    saved_bounds: Mutex<Option<SavedBounds>>,
    tray_items: Mutex<Option<TrayItems>>,
}

impl Default for AppState {
    fn default() -> Self {
        Self {
            click_through: Mutex::new(false),
            is_fullscreen: Mutex::new(false),
            is_transparent: Mutex::new(false),
            timer_running: Mutex::new(false),
            ppt_bind_enabled: Mutex::new(false),
            ppt_target_slide: Mutex::new(1),
            ppt_auto_start: Mutex::new(false),
            ppt_align: Mutex::new("center".to_string()),
            ppt_current_slide: Mutex::new(None),
            ppt_in_slideshow: Mutex::new(false),
            ppt_last_show_rect: Mutex::new(None),
            ppt_saved_edit_bounds: Mutex::new(None),
            ppt_saved_show_bounds: Mutex::new(None),
            ppt_hidden_by_slide: Mutex::new(false),
            ppt_permission_denied: Mutex::new(false),
            saved_bounds: Mutex::new(None),
            tray_items: Mutex::new(None),
        }
    }
}

#[cfg(target_os = "macos")]
const SC_MOD: &str = "⌘⇧";

#[cfg(not(target_os = "macos"))]
const SC_MOD: &str = "Ctrl+Shift+";

#[cfg(target_os = "macos")]
const PPT_APPLESCRIPT: &str = r#"
if application "Microsoft PowerPoint" is not running then
  return "NOT_RUNNING"
end if
tell application "Microsoft PowerPoint"
  set isFront to frontmost
  try
    if (count of slide show windows) > 0 then
      set sw to slide show window 1
      set ssv to slideshow view of sw
      if (slide state of ssv) is slide show state done then
        return "IDLE"
      end if
      set rectStr to ""
      try
        set rectStr to ":" & (left position of sw as text) & "," & (top of sw as text) & "," & (width of sw as text) & "," & (height of sw as text)
      end try
      try
        set idx to slide index of (slide of ssv)
        return "SHOW:" & (idx as text) & rectStr
      on error
        set pos to current show position of ssv
        return "SHOW:" & (pos as text) & rectStr
      end try
    end if
  end try
  try
    set idx to slide index of (slide of view of active window)
    return "EDIT:" & (idx as text) & ":" & (isFront as text)
  end try
  return "IDLE"
end tell
"#;

fn parse_show_rect(s: &str) -> Option<ShowRect> {
    let mut nums = s.split(',').filter_map(|p| p.trim().parse::<f64>().ok());
    let left = nums.next()?;
    let top = nums.next()?;
    let width = nums.next()?;
    let height = nums.next()?;
    if width > 100.0 && height > 100.0 {
        Some(ShowRect {
            left,
            top,
            width,
            height,
        })
    } else {
        None
    }
}

#[cfg(target_os = "macos")]
fn query_powerpoint_slide() -> PptProbe {
    let output = Command::new("/usr/bin/osascript")
        .arg("-e")
        .arg(PPT_APPLESCRIPT)
        .output();

    let out = match output {
        Ok(o) => o,
        Err(e) => return PptProbe::Error(format!("无法启动 osascript: {e}")),
    };

    if !out.status.success() {
        let stderr = String::from_utf8_lossy(&out.stderr).trim().to_string();
        if stderr.contains("-1743")
            || stderr.contains("-1744")
            || stderr.contains("Not authorized")
            || stderr.contains("not permitted")
            || stderr.contains("未经授权")
            || stderr.contains("不允许")
            || stderr.contains("无权")
        {
            return PptProbe::PermissionDenied(stderr);
        }
        return PptProbe::Error(stderr);
    }

    let text = String::from_utf8_lossy(&out.stdout).trim().to_string();
    if let Some(rest) = text.strip_prefix("SHOW:") {
        let mut parts = rest.splitn(2, ':');
        if let Some(num) = parts.next() {
            if let Ok(n) = num.trim().parse::<u32>() {
                let rect = parts.next().and_then(parse_show_rect);
                return PptProbe::Show { slide: n, rect };
            }
        }
    }
    if let Some(rest) = text.strip_prefix("EDIT:") {
        let mut parts = rest.split(':');
        if let Some(num) = parts.next() {
            if let Ok(n) = num.trim().parse::<u32>() {
                let ppt_frontmost = parts.next().map(|s| s.trim() == "true").unwrap_or(true);
                return PptProbe::Edit {
                    slide: n,
                    ppt_frontmost,
                };
            }
        }
    }
    if text == "IDLE" {
        return PptProbe::Idle;
    }
    if text == "NOT_RUNNING" {
        return PptProbe::NotRunning;
    }
    PptProbe::Error(format!("未知返回: {text}"))
}

#[cfg(target_os = "windows")]
fn query_powerpoint_slide() -> PptProbe {
    use std::os::windows::process::CommandExt;
    const CREATE_NO_WINDOW: u32 = 0x08000000;
    const PS_SCRIPT: &str = r#"
Add-Type @"
using System;
using System.Runtime.InteropServices;
public class CueWin32 {
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
}
"@ -ErrorAction SilentlyContinue
$fgName = ""
try {
  $hwnd = [CueWin32]::GetForegroundWindow()
  $fgPid = 0
  [void][CueWin32]::GetWindowThreadProcessId($hwnd, [ref]$fgPid)
  if ($fgPid -gt 0) { $fgName = (Get-Process -Id $fgPid -ErrorAction SilentlyContinue).ProcessName }
} catch {}
$isPptFront = ($fgName -eq "POWERPNT")
$isSelfFront = ($fgName -eq "CueTimer")
try {
  $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
} catch {
  Write-Output "NOT_RUNNING"
  exit 0
}
try {
  if ($ppt.SlideShowWindows.Count -gt 0) {
    $sw = $ppt.SlideShowWindows.Item(1)
    $view = $sw.View
    if ($view.State -eq 5) { Write-Output "IDLE"; exit 0 }
    $ptToPx = 96.0 / 72.0
    $rect = ""
    try {
      $l = [Math]::Round($sw.Left * $ptToPx, 1)
      $t = [Math]::Round($sw.Top * $ptToPx, 1)
      $w = [Math]::Round($sw.Width * $ptToPx, 1)
      $h = [Math]::Round($sw.Height * $ptToPx, 1)
      $rect = ":$l,$t,$w,$h"
    } catch {}
    Write-Output ("SHOW:" + $view.Slide.SlideIndex + $rect)
    exit 0
  }
} catch {}
try {
  $idx = $ppt.ActiveWindow.View.Slide.SlideIndex
  if ($idx) {
    $frontFlag = if ($isPptFront -or $isSelfFront) { "true" } else { "false" }
    Write-Output ("EDIT:" + $idx + ":" + $frontFlag)
    exit 0
  }
} catch {}
Write-Output "IDLE"
"#;
    let output = Command::new("powershell.exe")
        .creation_flags(CREATE_NO_WINDOW)
        .args(["-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden", "-Command", PS_SCRIPT])
        .output();
    let Ok(out) = output else {
        return PptProbe::NotRunning;
    };
    let text = String::from_utf8_lossy(&out.stdout).trim().to_string();
    if let Some(rest) = text.strip_prefix("SHOW:") {
        let mut parts = rest.splitn(2, ':');
        if let Some(num) = parts.next() {
            if let Ok(n) = num.trim().parse::<u32>() {
                let rect = parts.next().and_then(parse_show_rect);
                return PptProbe::Show { slide: n, rect };
            }
        }
    }
    if let Some(rest) = text.strip_prefix("EDIT:") {
        let mut parts = rest.split(':');
        if let Some(num) = parts.next() {
            if let Ok(n) = num.trim().parse::<u32>() {
                let ppt_frontmost = parts.next().map(|s| s.trim() == "true").unwrap_or(true);
                return PptProbe::Edit {
                    slide: n,
                    ppt_frontmost,
                };
            }
        }
    }
    if text == "IDLE" {
        return PptProbe::Idle;
    }
    PptProbe::NotRunning
}

#[cfg(not(any(target_os = "macos", target_os = "windows")))]
fn query_powerpoint_slide() -> PptProbe {
    PptProbe::NotRunning
}

#[cfg(target_os = "macos")]
fn apply_macos_overlay(window: &WebviewWindow, level: isize) {
    use objc2_app_kit::{NSWindow, NSWindowCollectionBehavior, NSWindowStyleMask};

    if let Ok(ns_win_ptr) = window.ns_window() {
        // SAFETY: Tauri guarantees ns_window() returns a valid NSWindow* on the main thread.
        unsafe {
            let ns_window: &NSWindow = &*(ns_win_ptr as *const NSWindow);
            // 1000 = NSScreenSaverWindowLevel; 1001 keeps the unlock pill strictly above the overlay & PPT slides.
            ns_window.setLevel(level);
            ns_window.setCollectionBehavior(
                NSWindowCollectionBehavior::CanJoinAllSpaces
                    | NSWindowCollectionBehavior::FullScreenAuxiliary,
            );
            if window.label() == "main" {
                let mask = ns_window.styleMask();
                ns_window.setStyleMask(mask | NSWindowStyleMask::Miniaturizable);
            }
            ns_window.setOpaque(false);
            ns_window.setHasShadow(false);
            ns_window.setAcceptsMouseMovedEvents(true);
        }
    }
}

#[cfg(not(target_os = "macos"))]
fn apply_macos_overlay(_window: &WebviewWindow, _level: isize) {}

#[cfg(target_os = "macos")]
fn set_macos_window_visible(app: &AppHandle, window: &WebviewWindow, visible: bool, level: isize) {
    use objc2_app_kit::NSWindow;

    let win = window.clone();
    let _ = app.run_on_main_thread(move || {
        apply_macos_overlay(&win, level);
        if let Ok(ns_win_ptr) = win.ns_window() {
            // SAFETY: Tauri guarantees ns_window() returns a valid NSWindow* on the main thread.
            unsafe {
                let ns_window: &NSWindow = &*(ns_win_ptr as *const NSWindow);
                if visible {
                    ns_window.setAlphaValue(1.0);
                    ns_window.orderFrontRegardless();
                } else {
                    ns_window.setAlphaValue(0.0);
                }
            }
        } else if visible {
            let _ = win.show();
        } else {
            let _ = win.hide();
        }
    });
}

#[cfg(not(target_os = "macos"))]
fn set_macos_window_visible(_app: &AppHandle, window: &WebviewWindow, visible: bool, _level: isize) {
    if visible {
        let _ = window.show();
    } else {
        let _ = window.hide();
    }
}

fn set_slide_visibility(app: &AppHandle, hidden: bool) {
    let ct = *app.state::<AppState>().click_through.lock().unwrap();
    if hidden {
        if let Some(main_win) = app.get_webview_window("main") {
            let _ = main_win.set_ignore_cursor_events(true);
            set_macos_window_visible(app, &main_win, false, 1000);
        }
        if let Some(pill) = app.get_webview_window("pill") {
            let _ = pill.set_ignore_cursor_events(true);
            set_macos_window_visible(app, &pill, false, 1001);
        }
    } else {
        if let Some(main_win) = app.get_webview_window("main") {
            let _ = main_win.set_ignore_cursor_events(ct);
            set_macos_window_visible(app, &main_win, true, 1000);
        }
        if ct {
            if let Some(pill) = app.get_webview_window("pill") {
                let _ = pill.set_ignore_cursor_events(false);
                set_macos_window_visible(app, &pill, true, 1001);
            }
        }
    }
}

fn snapshot_state(state: &AppState) -> OverlayState {
    OverlayState {
        click_through: *state.click_through.lock().unwrap(),
        is_fullscreen: *state.is_fullscreen.lock().unwrap(),
        is_transparent: *state.is_transparent.lock().unwrap(),
        timer_running: *state.timer_running.lock().unwrap(),
        ppt_bind_enabled: *state.ppt_bind_enabled.lock().unwrap(),
        ppt_target_slide: *state.ppt_target_slide.lock().unwrap(),
        ppt_auto_start: *state.ppt_auto_start.lock().unwrap(),
        ppt_align: state.ppt_align.lock().unwrap().clone(),
        ppt_current_slide: *state.ppt_current_slide.lock().unwrap(),
        ppt_in_slideshow: *state.ppt_in_slideshow.lock().unwrap(),
        ppt_hidden_by_slide: *state.ppt_hidden_by_slide.lock().unwrap(),
        ppt_permission_denied: *state.ppt_permission_denied.lock().unwrap(),
    }
}

fn sync_tray_and_frontend(app: &AppHandle) {
    let state = app.state::<AppState>();
    let snap = snapshot_state(&state);

    if let Some(items) = state.tray_items.lock().unwrap().as_ref() {
        let run_label = if snap.timer_running {
            format!("暂停倒计时 ({SC_MOD}P)")
        } else {
            format!("开始倒计时 ({SC_MOD}P)")
        };
        let ct_label = if snap.click_through {
            format!("✓ 解除鼠标穿透 ({SC_MOD}L)")
        } else {
            format!("开启鼠标穿透 · 自动透明底 ({SC_MOD}L)")
        };
        let bg_label = if snap.is_transparent {
            format!("切换为黑底 ({SC_MOD}B)")
        } else {
            format!("切换为透明底 ({SC_MOD}B)")
        };
        let fs_label = if snap.is_fullscreen {
            format!("退出全屏 · 悬浮窗 ({SC_MOD}F)")
        } else {
            format!("进入全屏模式 ({SC_MOD}F)")
        };
        let ppt_label = if snap.ppt_bind_enabled {
            if snap.ppt_hidden_by_slide {
                format!(
                    "✓ 取消 PPT 绑页（第{}页 · 已自动隐藏）",
                    snap.ppt_target_slide
                )
            } else {
                format!("✓ 取消 PPT 绑页（已绑第{}页）", snap.ppt_target_slide)
            }
        } else {
            "PPT 绑页：未启用".to_string()
        };
        let _ = items.toggle_run.set_text(run_label);
        let _ = items.click_through.set_text(ct_label);
        let _ = items.bg_mode.set_text(bg_label);
        let _ = items.fullscreen.set_text(fs_label);
        let _ = items.ppt_bind.set_text(ppt_label);
    }

    let _ = app.emit("overlay-state", snap);
}

fn position_and_show_pill(app: &AppHandle) {
    let Some(pill) = app.get_webview_window("pill") else {
        return;
    };
    let Some(main_win) = app.get_webview_window("main") else {
        return;
    };

    let state = app.state::<AppState>();
    let is_fullscreen = *state.is_fullscreen.lock().unwrap();
    let hidden_by_slide = *state.ppt_hidden_by_slide.lock().unwrap();

    let monitor = main_win
        .current_monitor()
        .ok()
        .flatten()
        .or_else(|| main_win.primary_monitor().ok().flatten());

    if let Some(mon) = monitor {
        let mon_pos = *mon.position();
        let mon_size = *mon.size();
        let scale = mon.scale_factor();

        let pill_size = pill.outer_size().unwrap_or(PhysicalSize::new(
            (440.0 * scale) as u32,
            (54.0 * scale) as u32,
        ));
        let pill_w = pill_size.width as i32;
        let pill_h = pill_size.height as i32;
        let mon_w = mon_size.width as i32;
        let mon_h = mon_size.height as i32;
        let margin = (16.0 * scale) as i32;

        let (raw_x, raw_y) = if is_fullscreen {
            let x = mon_pos.x + (mon_w - pill_w) / 2;
            let y = mon_pos.y + mon_h - pill_h - (32.0 * scale) as i32;
            (x, y)
        } else if let (Ok(main_pos), Ok(main_size)) =
            (main_win.outer_position(), main_win.outer_size())
        {
            let x = main_pos.x + (main_size.width as i32 - pill_w) / 2;
            let below_y = main_pos.y + main_size.height as i32 + (10.0 * scale) as i32;
            let y = if below_y + pill_h <= mon_pos.y + mon_h - margin {
                below_y
            } else {
                main_pos.y - pill_h - (10.0 * scale) as i32
            };
            (x, y)
        } else {
            let x = mon_pos.x + (mon_w - pill_w) / 2;
            let y = mon_pos.y + mon_h - pill_h - (40.0 * scale) as i32;
            (x, y)
        };

        let min_x = mon_pos.x + margin;
        let max_x = (mon_pos.x + mon_w - pill_w - margin).max(min_x);
        let min_y = mon_pos.y + margin;
        let max_y = (mon_pos.y + mon_h - pill_h - margin).max(min_y);

        let clamped_x = raw_x.clamp(min_x, max_x);
        let clamped_y = raw_y.clamp(min_y, max_y);
        let _ = pill.set_position(PhysicalPosition::new(clamped_x, clamped_y));
    }

    let _ = pill.set_ignore_cursor_events(false);
    let _ = pill.set_always_on_top(true);
    let _ = pill.set_visible_on_all_workspaces(true);
    if !hidden_by_slide {
        let _ = pill.show();
        set_macos_window_visible(app, &pill, true, 1001);
    }
}

fn hide_pill(app: &AppHandle) {
    if let Some(pill) = app.get_webview_window("pill") {
        let _ = pill.hide();
    }
}

fn apply_click_through(app: &AppHandle, enabled: bool) -> Result<(), String> {
    let window = app
        .get_webview_window("main")
        .ok_or_else(|| "main window not found".to_string())?;
    window
        .set_ignore_cursor_events(enabled)
        .map_err(|e| e.to_string())?;
    {
        let state = app.state::<AppState>();
        if enabled {
            // Hard safety invariant: click-through ALWAYS requires transparent background.
            *state.is_transparent.lock().unwrap() = true;
        }
        *state.click_through.lock().unwrap() = enabled;
    }

    if enabled {
        position_and_show_pill(app);
    } else {
        hide_pill(app);
        if !*app.state::<AppState>().ppt_hidden_by_slide.lock().unwrap() {
            let _ = window.set_focus();
        }
    }

    sync_tray_and_frontend(app);
    Ok(())
}

fn apply_fullscreen_overlay(app: &AppHandle, enabled: bool) -> Result<(), String> {
    let window = app
        .get_webview_window("main")
        .ok_or_else(|| "main window not found".to_string())?;
    let state = app.state::<AppState>();
    let current = *state.is_fullscreen.lock().unwrap();
    if current == enabled {
        return Ok(());
    }

    if enabled {
        if let (Ok(pos), Ok(size)) = (window.outer_position(), window.outer_size()) {
            *state.saved_bounds.lock().unwrap() = Some(SavedBounds {
                position: pos,
                size,
            });
        }
        let monitor = window
            .current_monitor()
            .ok()
            .flatten()
            .or_else(|| window.primary_monitor().ok().flatten());

        if let Some(mon) = monitor {
            let pos = *mon.position();
            let size = *mon.size();
            let _ = window.set_position(pos);
            let _ = window.set_size(size);
        }
        let _ = window.set_always_on_top(true);
        let _ = window.set_visible_on_all_workspaces(true);
        let win_clone = window.clone();
        let _ = app.run_on_main_thread(move || {
            apply_macos_overlay(&win_clone, 1000);
        });
    } else {
        let saved = *state.saved_bounds.lock().unwrap();
        if let Some(bounds) = saved {
            let _ = window.set_size(bounds.size);
            let _ = window.set_position(bounds.position);
        } else {
            let _ = window.set_size(tauri::LogicalSize::new(760.0, 300.0));
            let _ = window.center();
        }
    }

    *state.is_fullscreen.lock().unwrap() = enabled;

    if *state.click_through.lock().unwrap() {
        position_and_show_pill(app);
    }

    sync_tray_and_frontend(app);
    Ok(())
}

fn apply_transparent_mode(app: &AppHandle, transparent: bool) {
    let state = app.state::<AppState>();
    let mut disabled_ct = false;

    if !transparent {
        let mut ct = state.click_through.lock().unwrap();
        if *ct {
            *ct = false;
            disabled_ct = true;
        }
    }

    *state.is_transparent.lock().unwrap() = transparent;

    if disabled_ct {
        if let Some(window) = app.get_webview_window("main") {
            let _ = window.set_ignore_cursor_events(false);
            if !*state.ppt_hidden_by_slide.lock().unwrap() {
                let _ = window.set_focus();
            }
        }
        hide_pill(app);
    }

    sync_tray_and_frontend(app);
}

#[cfg(target_os = "macos")]
fn is_greentimer_active() -> bool {
    use objc2_app_kit::NSRunningApplication;
    NSRunningApplication::currentApplication().isActive()
}

#[cfg(not(target_os = "macos"))]
fn is_greentimer_active() -> bool {
    false
}

fn align_window_to_show_rect(app: &AppHandle, rect: ShowRect, align: &str) {
    let Some(main_win) = app.get_webview_window("main") else {
        return;
    };
    let state = app.state::<AppState>();
    let is_fullscreen = *state.is_fullscreen.lock().unwrap();
    let click_through = *state.click_through.lock().unwrap();

    if is_fullscreen {
        let _ = main_win.set_position(tauri::LogicalPosition::new(rect.left, rect.top));
        let _ = main_win.set_size(tauri::LogicalSize::new(rect.width, rect.height));
        if click_through {
            position_and_show_pill(app);
        }
        return;
    }

    if align == "custom" {
        if let Some(saved) = *state.ppt_saved_show_bounds.lock().unwrap() {
            let _ = main_win.set_size(saved.size);
            let _ = main_win.set_position(saved.position);
            if click_through {
                position_and_show_pill(app);
            }
        }
        return;
    }

    let scale = main_win.scale_factor().unwrap_or(1.0);
    let phys_size = main_win
        .outer_size()
        .unwrap_or(PhysicalSize::new((760.0 * scale) as u32, (300.0 * scale) as u32));
    let win_w = phys_size.width as f64 / scale;
    let win_h = phys_size.height as f64 / scale;

    let pad_x = (rect.width * 0.035).clamp(16.0, 64.0);
    let pad_y = (rect.height * 0.045).clamp(16.0, 64.0);

    let (raw_x, raw_y) = match align {
        "top-center" => (rect.left + (rect.width - win_w) / 2.0, rect.top + pad_y),
        "bottom-center" => (
            rect.left + (rect.width - win_w) / 2.0,
            rect.top + rect.height - win_h - pad_y,
        ),
        "top-left" => (rect.left + pad_x, rect.top + pad_y),
        "top-right" => (rect.left + rect.width - win_w - pad_x, rect.top + pad_y),
        "bottom-left" => (rect.left + pad_x, rect.top + rect.height - win_h - pad_y),
        "bottom-right" => (
            rect.left + rect.width - win_w - pad_x,
            rect.top + rect.height - win_h - pad_y,
        ),
        _ => (
            rect.left + (rect.width - win_w) / 2.0,
            rect.top + (rect.height - win_h) / 2.0,
        ),
    };

    let max_x = (rect.left + rect.width - win_w).max(rect.left);
    let max_y = (rect.top + rect.height - win_h).max(rect.top);
    let clamped_x = raw_x.clamp(rect.left, max_x);
    let clamped_y = raw_y.clamp(rect.top, max_y);

    let _ = main_win.set_position(tauri::LogicalPosition::new(clamped_x, clamped_y));
    if click_through {
        position_and_show_pill(app);
    }
}

fn evaluate_ppt_probe(app: &AppHandle, probe: PptProbe) {
    let state = app.state::<AppState>();
    let bind_enabled = *state.ppt_bind_enabled.lock().unwrap();
    let target_slide = *state.ppt_target_slide.lock().unwrap();
    let align = state.ppt_align.lock().unwrap().clone();

    if !bind_enabled {
        return;
    }

    let (next_in_show, next_slide, next_show_rect, next_perm, next_hidden) = match probe {
        PptProbe::Show { slide, rect } => (true, Some(slide), rect, false, slide != target_slide),
        PptProbe::Edit {
            slide,
            ppt_frontmost,
        } => {
            let on_target = slide == target_slide;
            let app_or_ppt_active = ppt_frontmost || is_greentimer_active();
            let hidden = !on_target || !app_or_ppt_active;
            (false, Some(slide), None, false, hidden)
        }
        PptProbe::Idle | PptProbe::NotRunning | PptProbe::Error(_) => {
            (false, None, None, false, false)
        }
        PptProbe::PermissionDenied(_) => (false, None, None, true, false),
    };

    let prev_hidden = *state.ppt_hidden_by_slide.lock().unwrap();
    let prev_in_show = *state.ppt_in_slideshow.lock().unwrap();
    let prev_slide = *state.ppt_current_slide.lock().unwrap();
    let prev_perm = *state.ppt_permission_denied.lock().unwrap();

    if prev_in_show && next_in_show && next_slide == Some(target_slide) && align == "custom" {
        if let Some(main_win) = app.get_webview_window("main") {
            if !*state.is_fullscreen.lock().unwrap() {
                if let (Ok(pos), Ok(size)) = (main_win.outer_position(), main_win.outer_size()) {
                    *state.ppt_saved_show_bounds.lock().unwrap() = Some(SavedBounds {
                        position: pos,
                        size,
                    });
                }
            }
        }
    }

    let changed = prev_hidden != next_hidden
        || prev_in_show != next_in_show
        || prev_slide != next_slide
        || prev_perm != next_perm;

    if !changed {
        return;
    }

    if !prev_in_show && next_in_show {
        if let Some(main_win) = app.get_webview_window("main") {
            if !*state.is_fullscreen.lock().unwrap() {
                if let (Ok(pos), Ok(size)) = (main_win.outer_position(), main_win.outer_size()) {
                    *state.ppt_saved_edit_bounds.lock().unwrap() = Some(SavedBounds {
                        position: pos,
                        size,
                    });
                }
            }
        }
    }

    *state.ppt_in_slideshow.lock().unwrap() = next_in_show;
    *state.ppt_current_slide.lock().unwrap() = next_slide;
    *state.ppt_last_show_rect.lock().unwrap() = next_show_rect;
    *state.ppt_hidden_by_slide.lock().unwrap() = next_hidden;
    *state.ppt_permission_denied.lock().unwrap() = next_perm;

    let was_on_target_in_show = prev_in_show && prev_slide == Some(target_slide);
    let now_on_target_in_show = next_in_show && next_slide == Some(target_slide);

    if now_on_target_in_show && !was_on_target_in_show {
        if let Some(rect) = next_show_rect {
            align_window_to_show_rect(app, rect, &align);
        }
    }

    if prev_in_show && !next_in_show {
        if !*state.is_fullscreen.lock().unwrap() {
            if let Some(saved) = *state.ppt_saved_edit_bounds.lock().unwrap() {
                if let Some(main_win) = app.get_webview_window("main") {
                    let _ = main_win.set_size(saved.size);
                    let _ = main_win.set_position(saved.position);
                }
            }
        }
    }

    if prev_hidden != next_hidden {
        set_slide_visibility(app, next_hidden);
    }

    if !was_on_target_in_show && now_on_target_in_show {
        let _ = app.emit("ppt-slide-event", "entered-target");
    } else if was_on_target_in_show && !now_on_target_in_show {
        let _ = app.emit("ppt-slide-event", "left-target");
    }

    sync_tray_and_frontend(app);
}

fn apply_ppt_bind(
    app: &AppHandle,
    enabled: bool,
    target_slide: u32,
    auto_start: bool,
    align: String,
) {
    let clamped_slide = target_slide.clamp(1, 999);
    let normalized_align = match align.as_str() {
        "center" | "top-center" | "bottom-center" | "top-left" | "top-right" | "bottom-left"
        | "bottom-right" | "custom" => align,
        _ => "center".to_string(),
    };
    let was_hidden;
    let in_show_now;
    let show_rect_now;
    let on_target_now;
    {
        let state = app.state::<AppState>();
        was_hidden = *state.ppt_hidden_by_slide.lock().unwrap();
        in_show_now = *state.ppt_in_slideshow.lock().unwrap();
        show_rect_now = *state.ppt_last_show_rect.lock().unwrap();
        on_target_now = *state.ppt_current_slide.lock().unwrap() == Some(clamped_slide);
        *state.ppt_bind_enabled.lock().unwrap() = enabled;
        *state.ppt_target_slide.lock().unwrap() = clamped_slide;
        *state.ppt_auto_start.lock().unwrap() = auto_start;
        *state.ppt_align.lock().unwrap() = normalized_align.clone();
        if !enabled {
            *state.ppt_hidden_by_slide.lock().unwrap() = false;
            *state.ppt_in_slideshow.lock().unwrap() = false;
            *state.ppt_current_slide.lock().unwrap() = None;
            *state.ppt_last_show_rect.lock().unwrap() = None;
            *state.ppt_permission_denied.lock().unwrap() = false;
        }
    }

    if !enabled {
        if was_hidden {
            set_slide_visibility(app, false);
        }
        sync_tray_and_frontend(app);
        return;
    }

    if in_show_now && on_target_now {
        if let Some(rect) = show_rect_now {
            align_window_to_show_rect(app, rect, &normalized_align);
        }
    }

    let app_clone = app.clone();
    std::thread::spawn(move || {
        let probe = query_powerpoint_slide();
        evaluate_ppt_probe(&app_clone, probe);
    });
    sync_tray_and_frontend(app);
}

fn spawn_ppt_watcher(app: AppHandle) {
    std::thread::spawn(move || loop {
        let enabled = *app.state::<AppState>().ppt_bind_enabled.lock().unwrap();
        if !enabled {
            std::thread::sleep(Duration::from_millis(350));
            continue;
        }
        let probe = query_powerpoint_slide();
        evaluate_ppt_probe(&app, probe);
        std::thread::sleep(Duration::from_millis(250));
    });
}

fn reset_window_center(app: &AppHandle) {
    let (slide, align) = {
        let state = app.state::<AppState>();
        let slide = *state.ppt_target_slide.lock().unwrap();
        let align = state.ppt_align.lock().unwrap().clone();
        (slide, align)
    };
    apply_ppt_bind(app, false, slide, false, align);
    let _ = apply_click_through(app, false);
    let _ = apply_fullscreen_overlay(app, false);
    if let Some(window) = app.get_webview_window("main") {
        let _ = window.set_size(tauri::LogicalSize::new(760.0, 300.0));
        let _ = window.center();
        let _ = window.show();
        set_macos_window_visible(app, &window, true, 1000);
        let _ = window.set_focus();
    }
    let _ = app.emit("tray-action", "recenter-clock");
}

#[tauri::command]
fn get_overlay_state(state: State<'_, AppState>) -> OverlayState {
    snapshot_state(&state)
}

#[tauri::command]
fn set_click_through(app: AppHandle, enabled: bool) -> Result<(), String> {
    apply_click_through(&app, enabled)
}

#[tauri::command]
fn set_fullscreen_overlay(app: AppHandle, enabled: bool) -> Result<(), String> {
    apply_fullscreen_overlay(&app, enabled)
}

#[tauri::command]
fn set_transparent_mode(app: AppHandle, transparent: bool) {
    apply_transparent_mode(&app, transparent);
}

#[tauri::command]
fn set_ppt_bind(
    app: AppHandle,
    enabled: bool,
    target_slide: u32,
    auto_start: bool,
    align: String,
) {
    apply_ppt_bind(&app, enabled, target_slide, auto_start, align);
}

#[tauri::command]
fn snap_window_position(app: AppHandle, align: String) {
    let Some(main_win) = app.get_webview_window("main") else {
        return;
    };
    let monitor = main_win
        .current_monitor()
        .ok()
        .flatten()
        .or_else(|| main_win.primary_monitor().ok().flatten());
    if let Some(mon) = monitor {
        let scale = mon.scale_factor();
        let pos = *mon.position();
        let size = *mon.size();
        let rect = ShowRect {
            left: pos.x as f64 / scale,
            top: pos.y as f64 / scale,
            width: size.width as f64 / scale,
            height: size.height as f64 / scale,
        };
        align_window_to_show_rect(&app, rect, &align);
    }
}

#[tauri::command]
async fn detect_ppt_slide() -> PptDetectResult {
    let probe = tauri::async_runtime::spawn_blocking(query_powerpoint_slide)
        .await
        .unwrap_or_else(|e| PptProbe::Error(e.to_string()));

    match probe {
        PptProbe::Show { slide, .. } => PptDetectResult {
            slide: Some(slide),
            in_slideshow: true,
            running: true,
            permission_denied: false,
            error: None,
        },
        PptProbe::Edit { slide, .. } => PptDetectResult {
            slide: Some(slide),
            in_slideshow: false,
            running: true,
            permission_denied: false,
            error: None,
        },
        PptProbe::Idle => PptDetectResult {
            slide: None,
            in_slideshow: false,
            running: true,
            permission_denied: false,
            error: None,
        },
        PptProbe::NotRunning => PptDetectResult {
            slide: None,
            in_slideshow: false,
            running: false,
            permission_denied: false,
            error: None,
        },
        PptProbe::PermissionDenied(err) => PptDetectResult {
            slide: None,
            in_slideshow: false,
            running: true,
            permission_denied: true,
            error: Some(err),
        },
        PptProbe::Error(err) => PptDetectResult {
            slide: None,
            in_slideshow: false,
            running: false,
            permission_denied: false,
            error: Some(err),
        },
    }
}

#[tauri::command]
fn open_automation_settings() {
    #[cfg(target_os = "macos")]
    {
        let _ = Command::new("/usr/bin/open")
            .arg("x-apple.systempreferences:com.apple.preference.security?Privacy_Automation")
            .spawn();
    }
}

#[tauri::command]
fn sync_timer_state(app: AppHandle, running: bool) {
    let state = app.state::<AppState>();
    let mut cur = state.timer_running.lock().unwrap();
    if *cur == running {
        return;
    }
    *cur = running;
    drop(cur);
    sync_tray_and_frontend(&app);
}

#[tauri::command]
fn pill_action(app: AppHandle, action: String) -> Result<(), String> {
    match action.as_str() {
        "unlock" => apply_click_through(&app, false)?,
        "toggle-run" => {
            let _ = app.emit("tray-action", "toggle-run");
        }
        "reset" => {
            let _ = app.emit("tray-action", "reset");
        }
        "exit-fullscreen" => {
            let _ = apply_click_through(&app, false);
            apply_fullscreen_overlay(&app, false)?;
        }
        _ => {}
    }
    Ok(())
}

fn show_main_window(app: &AppHandle) {
    if let Some(window) = app.get_webview_window("main") {
        let _ = window.unminimize();
        let _ = window.show();
        set_macos_window_visible(app, &window, true, 1000);
        let _ = window.set_focus();
    }
}

#[tauri::command]
fn minimize_app(app: AppHandle) -> Result<(), String> {
    let is_ct = *app.state::<AppState>().click_through.lock().unwrap();
    if is_ct {
        let _ = apply_click_through(&app, false);
    }
    let is_fs = *app.state::<AppState>().is_fullscreen.lock().unwrap();
    if is_fs {
        let _ = apply_fullscreen_overlay(&app, false);
    }
    if let Some(window) = app.get_webview_window("main") {
        let win = window.clone();
        let _ = app.run_on_main_thread(move || {
            if win.minimize().is_err() {
                let _ = win.hide();
            }
        });
    }
    Ok(())
}

#[tauri::command]
fn quit_app(app: AppHandle) {
    app.exit(0);
}

fn setup_tray(app: &tauri::App) -> tauri::Result<()> {
    let handle = app.handle();
    let toggle_run = MenuItem::with_id(
        handle,
        "toggle-run",
        format!("开始倒计时 ({SC_MOD}P)"),
        true,
        None::<&str>,
    )?;
    let reset_timer = MenuItem::with_id(handle, "reset-timer", "重置倒计时", true, None::<&str>)?;
    let sep1 = PredefinedMenuItem::separator(handle)?;
    let bg_mode = MenuItem::with_id(
        handle,
        "toggle-bg",
        format!("切换为透明底 ({SC_MOD}B)"),
        true,
        None::<&str>,
    )?;
    let fullscreen = MenuItem::with_id(
        handle,
        "toggle-fs",
        format!("进入全屏模式 ({SC_MOD}F)"),
        true,
        None::<&str>,
    )?;
    let click_through = MenuItem::with_id(
        handle,
        "toggle-ct",
        format!("开启鼠标穿透 · 自动透明底 ({SC_MOD}L)"),
        true,
        None::<&str>,
    )?;
    let ppt_bind = MenuItem::with_id(handle, "toggle-ppt", "PPT 绑页：未启用", true, None::<&str>)?;
    let sep2 = PredefinedMenuItem::separator(handle)?;
    let show_win = MenuItem::with_id(handle, "show-win", "显示窗口", true, None::<&str>)?;
    let recenter = MenuItem::with_id(handle, "recenter", "居中复位窗口", true, None::<&str>)?;
    let quit = MenuItem::with_id(handle, "quit", "退出 CueTimer", true, None::<&str>)?;

    let menu = Menu::with_items(
        handle,
        &[
            &toggle_run,
            &reset_timer,
            &sep1,
            &bg_mode,
            &fullscreen,
            &click_through,
            &ppt_bind,
            &sep2,
            &show_win,
            &recenter,
            &quit,
        ],
    )?;

    let state = handle.state::<AppState>();
    *state.tray_items.lock().unwrap() = Some(TrayItems {
        toggle_run: toggle_run.clone(),
        click_through: click_through.clone(),
        bg_mode: bg_mode.clone(),
        fullscreen: fullscreen.clone(),
        ppt_bind: ppt_bind.clone(),
    });

    let tray_icon = Image::from_bytes(include_bytes!("../icons/tray-template.png"))?;

    #[cfg(target_os = "macos")]
    let builder = TrayIconBuilder::with_id("main-tray").icon_templated(tray_icon);
    #[cfg(not(target_os = "macos"))]
    let builder = TrayIconBuilder::with_id("main-tray").icon(tray_icon);

    let builder = builder
        .tooltip("CueTimer 倒计时")
        .menu(&menu)
        .show_menu_on_left_click(true)
        .on_menu_event(|app, event| match event.id().as_ref() {
            "toggle-run" => {
                let _ = app.emit("tray-action", "toggle-run");
            }
            "reset-timer" => {
                let _ = app.emit("tray-action", "reset");
            }
            "toggle-bg" => {
                let next = !*app.state::<AppState>().is_transparent.lock().unwrap();
                apply_transparent_mode(app, next);
            }
            "toggle-fs" => {
                let next = !*app.state::<AppState>().is_fullscreen.lock().unwrap();
                let _ = apply_fullscreen_overlay(app, next);
            }
            "toggle-ct" => {
                let next = !*app.state::<AppState>().click_through.lock().unwrap();
                let _ = apply_click_through(app, next);
            }
            "toggle-ppt" => {
                let (enabled, slide, auto_start, align) = {
                    let state = app.state::<AppState>();
                    let enabled = *state.ppt_bind_enabled.lock().unwrap();
                    let slide = *state.ppt_target_slide.lock().unwrap();
                    let auto_start = *state.ppt_auto_start.lock().unwrap();
                    let align = state.ppt_align.lock().unwrap().clone();
                    (enabled, slide, auto_start, align)
                };
                apply_ppt_bind(app, !enabled, slide, auto_start, align);
            }
            "show-win" => {
                show_main_window(app);
            }
            "recenter" => {
                reset_window_center(app);
            }
            "quit" => {
                app.exit(0);
            }
            _ => {}
        });

    builder.build(app)?;
    Ok(())
}

fn setup_global_shortcuts(app: &tauri::App) {
    #[cfg(target_os = "macos")]
    let (sc_click_through, sc_bg, sc_fs, sc_play) = (
        Shortcut::new(Some(Modifiers::SUPER | Modifiers::SHIFT), Code::KeyL),
        Shortcut::new(Some(Modifiers::SUPER | Modifiers::SHIFT), Code::KeyB),
        Shortcut::new(Some(Modifiers::SUPER | Modifiers::SHIFT), Code::KeyF),
        Shortcut::new(Some(Modifiers::SUPER | Modifiers::SHIFT), Code::KeyP),
    );

    #[cfg(not(target_os = "macos"))]
    let (sc_click_through, sc_bg, sc_fs, sc_play) = (
        Shortcut::new(Some(Modifiers::CONTROL | Modifiers::SHIFT), Code::KeyL),
        Shortcut::new(Some(Modifiers::CONTROL | Modifiers::SHIFT), Code::KeyB),
        Shortcut::new(Some(Modifiers::CONTROL | Modifiers::SHIFT), Code::KeyF),
        Shortcut::new(Some(Modifiers::CONTROL | Modifiers::SHIFT), Code::KeyP),
    );

    let gs = app.global_shortcut();

    let _ = gs.on_shortcut(sc_click_through, |app, _shortcut, event| {
        if event.state() == ShortcutState::Pressed {
            let next = !*app.state::<AppState>().click_through.lock().unwrap();
            let _ = apply_click_through(app, next);
        }
    });

    let _ = gs.on_shortcut(sc_bg, |app, _shortcut, event| {
        if event.state() == ShortcutState::Pressed {
            let next = !*app.state::<AppState>().is_transparent.lock().unwrap();
            apply_transparent_mode(app, next);
        }
    });

    let _ = gs.on_shortcut(sc_fs, |app, _shortcut, event| {
        if event.state() == ShortcutState::Pressed {
            let next = !*app.state::<AppState>().is_fullscreen.lock().unwrap();
            let _ = apply_fullscreen_overlay(app, next);
        }
    });

    let _ = gs.on_shortcut(sc_play, |app, _shortcut, event| {
        if event.state() == ShortcutState::Pressed {
            let _ = app.emit("tray-action", "toggle-run");
        }
    });
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .manage(AppState::default())
        .plugin(tauri_plugin_global_shortcut::Builder::new().build())
        .on_window_event(|window, event| {
            if window.label() == "main" && matches!(event, WindowEvent::CloseRequested { .. }) {
                window.app_handle().exit(0);
            }
        })
        .setup(|app| {
            if let Some(window) = app.get_webview_window("main") {
                let _ = window.set_always_on_top(true);
                let _ = window.set_visible_on_all_workspaces(true);
                apply_macos_overlay(&window, 1000);
            }
            if let Some(pill) = app.get_webview_window("pill") {
                let _ = pill.set_always_on_top(true);
                let _ = pill.set_visible_on_all_workspaces(true);
                apply_macos_overlay(&pill, 1001);
                let _ = pill.hide();
            }
            if let Err(e) = setup_tray(app) {
                eprintln!("Tray setup warning: {e}");
            }
            setup_global_shortcuts(app);
            spawn_ppt_watcher(app.handle().clone());
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            get_overlay_state,
            set_click_through,
            set_fullscreen_overlay,
            set_transparent_mode,
            set_ppt_bind,
            snap_window_position,
            detect_ppt_slide,
            open_automation_settings,
            sync_timer_state,
            pill_action,
            minimize_app,
            quit_app,
        ])
        .build(tauri::generate_context!())
        .expect("error while building CueTimer")
        .run(|app_handle, event| {
            #[cfg(target_os = "macos")]
            if let tauri::RunEvent::Reopen { .. } = event {
                show_main_window(app_handle);
            }
        });
}
