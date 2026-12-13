//! Settings > Keyboard shortcuts > Formula input method, "Switch to English input in formulas" (as on Windows). In
//! VisualTeX's own document the input source follows the caret (document/documentFormulaShortcut.ts): an ASCII-capable
//! keyboard layout when it goes into a formula, the Chinese input source used in the body text when it goes back there.
//! In the pasting strip without the input method a formula is typed in English and the input source it had comes back
//! when it ends (with the input method, the input method takes the formula's keys: nothing is switched).

use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Mutex, OnceLock};
use tauri::{AppHandle, Manager};

/// Saved beside the shortcuts (hotkey.rs); on unless turned off.
const SETTING_FILE: &str = "anywhere-english-input.json";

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

/// Where the Chinese input source of the document's body text is kept (the one a formula last switched from).
const CHINESE_SOURCE_FILE: &str = "anywhere-chinese-input.txt";

/// The input source the document's body text is typed in: the one going into a formula last switched from.
static CHINESE_SOURCE: Mutex<Option<String>> = Mutex::new(None);

fn chinese_source(app: &AppHandle) -> Option<String> {
    let mut source = CHINESE_SOURCE.lock().ok()?;
    if source.is_none() {
        *source = app
            .path()
            .app_data_dir()
            .ok()
            .and_then(|folder| std::fs::read_to_string(folder.join(CHINESE_SOURCE_FILE)).ok())
            .map(|text| text.trim().to_string())
            .filter(|id| !id.is_empty());
    }
    source.clone()
}

fn remember_chinese_source(app: &AppHandle, id: &str) {
    if let Ok(mut source) = CHINESE_SOURCE.lock() {
        if source.as_deref() == Some(id) {
            return;
        }
        *source = Some(id.to_string());
    }
    if let Ok(folder) = app.path().app_data_dir() {
        let _ = std::fs::create_dir_all(&folder);
        let _ = std::fs::write(folder.join(CHINESE_SOURCE_FILE), id);
    }
}

/// The caret went into a formula of the main window's document: an ASCII-capable layout, when the setting is on and
/// the input source is not one already (the one it was is the body text's Chinese input source from now on). True
/// when it was switched.
pub(super) fn english_for_document(app: &AppHandle) -> bool {
    if !enabled(app) {
        return false;
    }
    let Some(from) = super::ime::select_ascii(app) else {
        super::log("english input (document): already an ASCII layout");
        return false;
    };
    remember_chinese_source(app, &from);
    super::log(&format!("english input (document): from {from}"));
    true
}

/// The caret went back to the body text: the Chinese input source used there, when the setting is on and the input
/// source is an ASCII-capable layout now (another input source the user chose stays). True when it was switched.
pub(super) fn chinese_for_document(app: &AppHandle) -> bool {
    if !enabled(app) {
        return false;
    }
    let Some(id) = chinese_source(app) else {
        super::log("english input (document): no Chinese input source known yet");
        return false;
    };
    if super::ime::current_is_ascii(app) != Some(true) {
        return false;
    }
    let switched = super::ime::select_source(app, &id);
    super::log(&format!("english input (document): {id} for the body text ({})", if switched { "ok" } else { "refused" }));
    switched
}
