use crate::office::background;
#[cfg(target_os = "macos")]
use crate::office::certificate::ensure_companion_data_runtime;
#[cfg(not(target_os = "macos"))]
use crate::office::certificate::ensure_companion_runtime;
use crate::office::certificate::ensure_companion_tls;
use crate::office::formula_cache::FormulaMetadataCache;
use crate::office::server;
use crate::office::sessions::SessionStore;
use crate::office::state::{OfficeCompanionState, OfficeCompanionStatus, OfficePaths};
use crate::ocr::OcrState;
use std::process::Command;
use tauri::{AppHandle, Manager};

/// The local OCR engine is available: ONNX Runtime is loaded (whether the model is installed is separate).
fn local_ocr_engine_available(ocr: &OcrState) -> bool {
    ocr.engine_available()
}

pub fn initialize(app: &AppHandle, ocr: OcrState) -> Result<OfficeCompanionState, String> {
    let app_data = app.path().app_data_dir().map_err(|error| {
        format!("Unable to resolve VisualTeX application data directory: {error}")
    })?;
    let root = app_data.join("office");
    let paths = OfficePaths {
        certificate: root.join("localhost-cert.pem"),
        private_key: root.join("localhost-key.pem"),
        certificate_metadata: root.join("certificate.json"),
        install: root.join("install.json"),
        sessions: root.join("sessions"),
        recovery: root.join("recovery"),
        formula_cache: root.join("formulas"),
        root,
    };
    #[cfg(target_os = "macos")]
    let install_token = ensure_companion_data_runtime(&paths)?;
    #[cfg(not(target_os = "macos"))]
    let install_token = ensure_companion_runtime(&paths)?;
    let session_store = SessionStore::new(&paths).map_err(|error| error.to_string())?;
    let maintenance_store = session_store.clone();
    crate::spawn_background_task("visualtex-office-session-cleanup", move || {
        // Give an initial URL activation priority over maintenance I/O. The
        // SessionStore lock would otherwise let a large expiry scan delay the
        // first formula import even though the scan itself was moved off setup.
        std::thread::sleep(std::time::Duration::from_secs(5));
        if let Err(error) = maintenance_store.cleanup_expired_now() {
            eprintln!("Unable to clean expired Office Sessions: {error}");
        }
    });
    let formula_cache = FormulaMetadataCache::new(&paths).map_err(|error| error.to_string())?;
    let ocr_available = local_ocr_engine_available(&ocr);
    Ok(OfficeCompanionState::new(
        Some(app.clone()),
        ocr,
        paths,
        install_token,
        session_store,
        formula_cache,
        ocr_available,
    ))
}

pub fn start(state: OfficeCompanionState) {
    if state.snapshot().running {
        return;
    }
    let service = state.clone();
    tauri::async_runtime::spawn(async move {
        if let Err(error) = ensure_companion_tls(&service.paths) {
            service.update_status(|status| {
                status.running = false;
                status.last_error = Some(error);
            });
            return;
        }
        if let Err(error) = server::run(service.clone()).await {
            service.update_status(|status| {
                status.running = false;
                status.last_error = Some(error);
            });
        }
    });
}

#[tauri::command]
pub fn get_office_companion_status(
    state: tauri::State<'_, OfficeCompanionState>,
) -> OfficeCompanionStatus {
    state.snapshot()
}

#[tauri::command]
pub fn start_office_companion(
    state: tauri::State<'_, OfficeCompanionState>,
) -> Result<OfficeCompanionStatus, String> {
    if state.snapshot().running {
        return Ok(state.snapshot());
    }
    start(state.inner().clone());
    Ok(state.snapshot())
}

#[tauri::command]
pub fn stop_office_companion(
    state: tauri::State<'_, OfficeCompanionState>,
) -> Result<OfficeCompanionStatus, String> {
    server::stop(state.inner())?;
    state.update_status(|status| status.running = false);
    Ok(state.snapshot())
}

#[tauri::command]
pub fn set_office_background_start(enabled: bool) -> Result<(), String> {
    if enabled {
        background::install_launch_agent().map(|_| ())
    } else {
        background::uninstall_launch_agent().map(|_| ())
    }
}

fn open_office_application(name: &str) -> Result<(), String> {
    Command::new("/usr/bin/open")
        .args(["-a", name])
        .spawn()
        .map(|_| ())
        .map_err(|error| format!("Unable to launch {name}: {error}"))
}

#[tauri::command]
pub fn open_word() -> Result<(), String> {
    open_office_application("Microsoft Word")
}

#[tauri::command]
pub fn open_powerpoint() -> Result<(), String> {
    open_office_application("Microsoft PowerPoint")
}
