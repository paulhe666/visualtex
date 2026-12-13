//! Settings > Keyboard shortcuts > Formula input method, "Switch to English input in formulas": in VisualTeX's own
//! document the input method follows the caret (document/documentFormulaShortcut.ts). The window that has the keyboard
//! (the page's, in the WebView2's process) gets its input method's English mode when the caret goes into a formula,
//! and the Chinese mode used in the body text when it goes back there. (In another application VisualTeX's own input
//! method takes the formula's keys: nothing is switched there.)

use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Mutex, OnceLock};
use tauri::{AppHandle, Manager};
use windows::Win32::Foundation::{HWND, LPARAM, WPARAM};
use windows::Win32::UI::WindowsAndMessaging::{
    GetForegroundWindow, GetGUIThreadInfo, GetWindowThreadProcessId, SendMessageTimeoutW, GUITHREADINFO, SMTO_ABORTIFHUNG,
};

/// Saved beside the shortcuts (hotkey.rs); on unless turned off.
const SETTING_FILE: &str = "anywhere-english-input.json";
/// The input method window's commands (IMM32; Chinese, Japanese and Korean input methods answer them, TSF ones too).
const WM_IME_CONTROL: u32 = 0x0283;
const IMC_GETCONVERSIONMODE: usize = 0x0001;
const IMC_SETCONVERSIONMODE: usize = 0x0002;
const IMC_GETOPENSTATUS: usize = 0x0005;
/// The conversion mode's own-language bit (Chinese, kana, Hangul): without it the input method types Latin letters.
const IME_CMODE_NATIVE: usize = 0x0001;
/// An input method that has not answered within this is left as it is.
const ANSWER_MS: u32 = 300;

#[link(name = "imm32")]
extern "system" {
    fn ImmGetDefaultIMEWnd(window: HWND) -> HWND;
}

static SETTING: OnceLock<AtomicBool> = OnceLock::new();

fn setting_file(app: &AppHandle) -> Option<std::path::PathBuf> {
    app.path().app_data_dir().ok().map(|folder| folder.join(SETTING_FILE))
}

fn setting(app: &AppHandle) -> &'static AtomicBool {
    SETTING.get_or_init(|| {
        let saved = setting_file(app).and_then(|path| std::fs::read_to_string(path).ok());
        AtomicBool::new(saved.map(|text| text.trim() != "false").unwrap_or(true))
    })
}

pub(super) fn enabled(app: &AppHandle) -> bool {
    setting(app).load(Ordering::SeqCst)
}

pub(super) fn set_enabled(app: &AppHandle, on: bool) -> Result<(), String> {
    setting(app).store(on, Ordering::SeqCst);
    let path = setting_file(app).ok_or_else(|| "No settings folder".to_string())?;
    if let Some(folder) = path.parent() {
        std::fs::create_dir_all(folder).map_err(|error| format!("The setting could not be saved: {error}"))?;
    }
    std::fs::write(&path, if on { "true" } else { "false" }).map_err(|error| format!("The setting could not be saved: {error}"))
}

/// The conversion mode of the body text's Chinese: the one going into a formula last switched from.
static CHINESE_MODE: Mutex<Option<usize>> = Mutex::new(None);
/// IMC_SETOPENSTATUS: an input method turned off is turned on for the body text's Chinese.
const IMC_SETOPENSTATUS: usize = 0x0006;

fn control(window: HWND, command: usize, value: usize) -> Option<usize> {
    let mut answer = 0usize;
    let sent = unsafe {
        SendMessageTimeoutW(window, WM_IME_CONTROL, WPARAM(command), LPARAM(value as isize), SMTO_ABORTIFHUNG, ANSWER_MS, Some(&mut answer))
    };
    (sent.0 != 0).then_some(answer)
}

/// The input method window of the window that has the keyboard.
fn focused_ime_window() -> Option<HWND> {
    let foreground = unsafe { GetForegroundWindow() };
    let thread = unsafe { GetWindowThreadProcessId(foreground, None) };
    let mut info = GUITHREADINFO { cbSize: std::mem::size_of::<GUITHREADINFO>() as u32, ..Default::default() };
    let focus = if thread != 0 && unsafe { GetGUIThreadInfo(thread, &mut info) }.is_ok() && !info.hwndFocus.is_invalid() {
        info.hwndFocus
    } else {
        foreground
    };
    let ime_window = unsafe { ImmGetDefaultIMEWnd(focus) };
    if ime_window.is_invalid() {
        super::log("english input: the window has no input method window");
        return None;
    }
    Some(ime_window)
}

/// The caret went into a formula: English for the window that has the keyboard, when the setting is on and its input
/// method types its own language now (that mode is the body text's Chinese from now on). True when it was switched.
pub(super) fn select(app: &AppHandle) -> bool {
    if !enabled(app) {
        return false;
    }
    let Some(ime_window) = focused_ime_window() else { return false };
    let (Some(open), Some(mode)) = (control(ime_window, IMC_GETOPENSTATUS, 0), control(ime_window, IMC_GETCONVERSIONMODE, 0)) else {
        super::log("english input: the input method did not answer");
        return false;
    };
    if open == 0 || mode & IME_CMODE_NATIVE == 0 {
        super::log(&format!("english input: already Latin letters (open={open} mode={mode:#x})"));
        return false;
    }
    // Latin letters, half-width, the Latin punctuation (the mode's other bits are its own language's)
    if control(ime_window, IMC_SETCONVERSIONMODE, 0) != Some(0) {
        super::log(&format!("english input: the input method refused (mode={mode:#x})"));
        return false;
    }
    if let Ok(mut chinese) = CHINESE_MODE.lock() {
        *chinese = Some(mode);
    }
    let now = control(ime_window, IMC_GETCONVERSIONMODE, 0);
    super::log(&format!("english input: mode {mode:#x} -> {now:?}"));
    true
}

/// The caret went back to the body text: the Chinese mode used there, when the setting is on and the input method
/// types Latin letters now. Before a formula has switched from Chinese once, the plain own-language mode of an input
/// method that is on; one a formula switched from is turned on again when it is off. True when it was switched.
pub(super) fn chinese(app: &AppHandle) -> bool {
    if !enabled(app) {
        return false;
    }
    let known = CHINESE_MODE.lock().ok().and_then(|chinese| *chinese);
    let Some(ime_window) = focused_ime_window() else { return false };
    let (Some(open), Some(now)) = (control(ime_window, IMC_GETOPENSTATUS, 0), control(ime_window, IMC_GETCONVERSIONMODE, 0)) else {
        super::log("english input: the input method did not answer");
        return false;
    };
    if open != 0 && now & IME_CMODE_NATIVE != 0 {
        return false;
    }
    if open == 0 {
        if known.is_none() {
            return false;
        }
        let _ = control(ime_window, IMC_SETOPENSTATUS, 1);
    }
    let mode = known.unwrap_or(IME_CMODE_NATIVE);
    let given = control(ime_window, IMC_SETCONVERSIONMODE, mode);
    super::log(&format!("english input: mode {mode:#x} for the body text ({})", if given == Some(0) { "ok" } else { "refused" }));
    given == Some(0)
}
