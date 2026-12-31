#![cfg(target_os = "windows")]

use base64::{engine::general_purpose::STANDARD as BASE64_STANDARD, Engine as _};
use serde::Serialize;
use std::ffi::c_void;
use std::thread;
use std::time::{Duration, Instant};
use tauri::{AppHandle, Manager, WebviewWindow};
use windows::core::BOOL;
use windows::Win32::Foundation::HWND;
use windows::Win32::Graphics::Dwm::{DwmFlush, DwmSetWindowAttribute, DWMWA_TRANSITIONS_FORCEDISABLED};
use windows::Win32::UI::WindowsAndMessaging::IsWindowVisible;

/// Longest wait for a hidden window to leave the screen before the screenshot freezes it.
const HIDE_WAIT_MS: u64 = 400;
const CF_UNICODETEXT: u32 = 13;
const GMEM_MOVEABLE: u32 = 0x0002;
const CLIPBOARD_OPEN_RETRIES: usize = 25;
const CLIPBOARD_OPEN_RETRY_DELAY_MS: u64 = 20;
const SW_MINIMIZE: i32 = 6;
const SW_RESTORE: i32 = 9;
const FOREGROUND_RESTORE_RETRIES: usize = 8;
const FOREGROUND_RESTORE_RETRY_DELAY_MS: u64 = 80;

#[link(name = "user32")]
unsafe extern "system" {
    fn OpenClipboard(hwnd: *mut c_void) -> i32;
    fn CloseClipboard() -> i32;
    fn EmptyClipboard() -> i32;
    fn SetClipboardData(format: u32, memory: *mut c_void) -> *mut c_void;
    fn FindWindowW(class_name: *const u16, window_name: *const u16) -> *mut c_void;
    fn ShowWindowAsync(hwnd: *mut c_void, command: i32) -> i32;
    fn SetForegroundWindow(hwnd: *mut c_void) -> i32;
    fn BringWindowToTop(hwnd: *mut c_void) -> i32;
    fn GetForegroundWindow() -> *mut c_void;
    fn GetWindowThreadProcessId(hwnd: *mut c_void, process_id: *mut u32) -> u32;
    fn AttachThreadInput(thread_id_attach: u32, thread_id_attach_to: u32, attach: i32) -> i32;
    fn SetFocus(hwnd: *mut c_void) -> *mut c_void;
}

#[link(name = "kernel32")]
unsafe extern "system" {
    fn GlobalAlloc(flags: u32, bytes: usize) -> *mut c_void;
    fn GlobalLock(memory: *mut c_void) -> *mut c_void;
    fn GlobalUnlock(memory: *mut c_void) -> i32;
    fn GlobalFree(memory: *mut c_void) -> *mut c_void;
    fn GetCurrentThreadId() -> u32;
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct WindowsQuickOcrCapture {
    data_base64: String,
    extension: String,
}

/// Hides a window at once for the screenshot, which freezes the screen as it is: Windows' fade-out
/// would still show the window half transparent. The window's DWM transitions are turned off, the
/// window hidden, then the wait goes on until it is no longer visible and DWM has composed the screen
/// without it. [`restore_after_capture`] turns the transitions back on.
pub(crate) fn hide_for_capture(window: &WebviewWindow) -> Result<(), String> {
    let hwnd = window.hwnd().ok().map(|hwnd| HWND(hwnd.0 as *mut c_void));
    if let Some(hwnd) = hwnd {
        set_transitions(hwnd, false);
    }
    window.hide().map_err(|error| format!("Unable to hide VisualTeX for the screenshot: {error}"))?;
    if let Some(hwnd) = hwnd {
        let started = Instant::now();
        while unsafe { IsWindowVisible(hwnd) }.as_bool() && started.elapsed() < Duration::from_millis(HIDE_WAIT_MS) {
            thread::sleep(Duration::from_millis(5));
        }
    }
    unsafe {
        // two compositions: the frame being built when the window went, then one without it
        let _ = DwmFlush();
        let _ = DwmFlush();
    }
    Ok(())
}

/// Turns a window's transitions back on after [`hide_for_capture`] (call it once the window is shown).
pub(crate) fn restore_after_capture(window: &WebviewWindow) {
    if let Ok(hwnd) = window.hwnd() {
        set_transitions(HWND(hwnd.0 as *mut c_void), true);
    }
}

fn set_transitions(hwnd: HWND, enabled: bool) {
    let disabled = BOOL::from(!enabled);
    unsafe {
        let _ = DwmSetWindowAttribute(
            hwnd,
            DWMWA_TRANSITIONS_FORCEDISABLED,
            &disabled as *const BOOL as *const c_void,
            std::mem::size_of::<BOOL>() as u32,
        );
    }
}

/// VisualTeX's own region screenshot (`screen_capture`) as base64 PNG; None when cancelled.
pub(crate) fn capture_windows_quick_ocr_image() -> Result<Option<WindowsQuickOcrCapture>, String> {
    Ok(capture_windows_quick_ocr_bytes()?.map(|png| WindowsQuickOcrCapture {
        data_base64: BASE64_STANDARD.encode(png),
        extension: "png".to_string(),
    }))
}

#[tauri::command]
pub(crate) fn minimize_visualtex_main_window(app: AppHandle) -> Result<(), String> {
    if let Some(window) = app.get_webview_window("main") {
        if window.minimize().is_ok() {
            thread::sleep(Duration::from_millis(45));
            if window.is_minimized().unwrap_or(false) {
                return Ok(());
            }
        }
    }

    let title = "VisualTeX"
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect::<Vec<_>>();
    let hwnd = unsafe { FindWindowW(std::ptr::null(), title.as_ptr()) };
    if hwnd.is_null() {
        return Err("Unable to locate the VisualTeX main window to minimize".to_string());
    }
    if unsafe { ShowWindowAsync(hwnd, SW_MINIMIZE) } == 0 {
        return Err(format!(
            "Windows refused to minimize the VisualTeX main window: {}",
            std::io::Error::last_os_error()
        ));
    }
    Ok(())
}

fn restore_visualtex_foreground_window() -> Result<(), String> {
    let title = "VisualTeX"
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect::<Vec<_>>();
    let hwnd = unsafe { FindWindowW(std::ptr::null(), title.as_ptr()) };
    if hwnd.is_null() {
        return Err("Unable to locate the VisualTeX main window after screenshot capture".to_string());
    }

    for _ in 0..FOREGROUND_RESTORE_RETRIES {
        unsafe {
            let _ = ShowWindowAsync(hwnd, SW_RESTORE);
        }
        let foreground = unsafe { GetForegroundWindow() };
        let current_thread = unsafe { GetCurrentThreadId() };
        let foreground_thread = if foreground.is_null() {
            0
        } else {
            unsafe { GetWindowThreadProcessId(foreground, std::ptr::null_mut()) }
        };
        let target_thread = unsafe { GetWindowThreadProcessId(hwnd, std::ptr::null_mut()) };

        let attached_foreground = foreground_thread != 0 && foreground_thread != current_thread;
        let attached_target = target_thread != 0
            && target_thread != current_thread
            && target_thread != foreground_thread;
        if attached_foreground {
            unsafe {
                let _ = AttachThreadInput(current_thread, foreground_thread, 1);
            }
        }
        if attached_target {
            unsafe {
                let _ = AttachThreadInput(current_thread, target_thread, 1);
            }
        }
        unsafe {
            let _ = BringWindowToTop(hwnd);
            let _ = SetForegroundWindow(hwnd);
            let _ = SetFocus(hwnd);
        }
        if attached_target {
            unsafe {
                let _ = AttachThreadInput(current_thread, target_thread, 0);
            }
        }
        if attached_foreground {
            unsafe {
                let _ = AttachThreadInput(current_thread, foreground_thread, 0);
            }
        }

        if unsafe { GetForegroundWindow() } == hwnd {
            return Ok(());
        }
        thread::sleep(Duration::from_millis(FOREGROUND_RESTORE_RETRY_DELAY_MS));
    }

    Err(format!(
        "Windows refused to activate the VisualTeX main window: {}",
        std::io::Error::last_os_error()
    ))
}

/// VisualTeX's own region screenshot (`screen_capture`) as PNG bytes; None when cancelled.
pub(crate) fn capture_windows_quick_ocr_bytes() -> Result<Option<Vec<u8>>, String> {
    crate::screen_capture::capture_region_png()
}

pub(crate) fn write_clipboard_text(text: &str) -> Result<(), String> {
    let mut opened = false;
    for _ in 0..CLIPBOARD_OPEN_RETRIES {
        if unsafe { OpenClipboard(std::ptr::null_mut()) } != 0 {
            opened = true;
            break;
        }
        thread::sleep(Duration::from_millis(CLIPBOARD_OPEN_RETRY_DELAY_MS));
    }
    if !opened {
        return Err(format!(
            "Unable to open the Windows clipboard: {}",
            std::io::Error::last_os_error()
        ));
    }

    let result = (|| {
        if unsafe { EmptyClipboard() } == 0 {
            return Err(format!(
                "Unable to clear the Windows clipboard: {}",
                std::io::Error::last_os_error()
            ));
        }

        let utf16 = text.encode_utf16().chain(std::iter::once(0)).collect::<Vec<_>>();
        let byte_len = utf16.len() * std::mem::size_of::<u16>();
        let memory = unsafe { GlobalAlloc(GMEM_MOVEABLE, byte_len) };
        if memory.is_null() {
            return Err(format!(
                "Unable to allocate Windows clipboard memory: {}",
                std::io::Error::last_os_error()
            ));
        }

        let locked = unsafe { GlobalLock(memory) };
        if locked.is_null() {
            unsafe {
                let _ = GlobalFree(memory);
            }
            return Err(format!(
                "Unable to lock Windows clipboard memory: {}",
                std::io::Error::last_os_error()
            ));
        }
        unsafe {
            std::ptr::copy_nonoverlapping(
                utf16.as_ptr(),
                locked.cast::<u16>(),
                utf16.len(),
            );
            let _ = GlobalUnlock(memory);
        }

        if unsafe { SetClipboardData(CF_UNICODETEXT, memory) }.is_null() {
            unsafe {
                let _ = GlobalFree(memory);
            }
            return Err(format!(
                "Unable to write text to the Windows clipboard: {}",
                std::io::Error::last_os_error()
            ));
        }

        // Ownership of memory transfers to the system after SetClipboardData.
        Ok(())
    })();

    unsafe {
        let _ = CloseClipboard();
    }
    result
}

#[tauri::command]
pub(crate) async fn capture_windows_quick_ocr(
    app: AppHandle,
) -> Result<Option<WindowsQuickOcrCapture>, String> {
    // The screenshot freezes the screen at once, so the window must already be gone (hidden at once,
    // then shown again by ensure_main_window).
    let main = app.get_webview_window("main");
    if let Some(ocr) = app.try_state::<crate::ocr::OcrState>() {
        ocr.warm_for_capture(&app);
    }
    let capture_result = tauri::async_runtime::spawn_blocking({
        let main = main.clone();
        move || {
            if let Some(window) = main.as_ref() {
                hide_for_capture(window)?;
            }
            capture_windows_quick_ocr_image()
        }
    })
    .await
    .map_err(|error| format!("Screenshot task failed: {error}"))
    .and_then(|result| result);

    let restore_result = crate::app_lifecycle::ensure_main_window(&app)
        .map(|_| ())
        .and_then(|_| restore_visualtex_foreground_window());
    if let Some(window) = main.as_ref() {
        restore_after_capture(window);
    }
    match (capture_result, restore_result) {
        (Ok(capture), Ok(())) => Ok(capture),
        (Err(capture_error), Ok(())) => Err(capture_error),
        (Ok(_), Err(restore_error)) => Err(format!(
            "Unable to restore VisualTeX after quick OCR: {restore_error}"
        )),
        (Err(capture_error), Err(restore_error)) => Err(format!(
            "{capture_error}; additionally unable to restore VisualTeX: {restore_error}"
        )),
    }
}

#[tauri::command]
pub(crate) async fn write_windows_ocr_clipboard_text(text: String) -> Result<(), String> {
    tauri::async_runtime::spawn_blocking(move || write_clipboard_text(&text))
        .await
        .map_err(|error| format!("Windows clipboard task failed: {error}"))?
}
