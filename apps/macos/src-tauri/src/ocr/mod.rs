//! OCR: the local MathCraft engine on ONNX Runtime and its model pack (the part both backends share,
//! visualtex-backend/src/ocr_local.rs), the online providers (provider.rs), and the macOS parts: where the files
//! live, the old OCR data, the quick OCR status window.
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::collections::VecDeque;
use std::path::PathBuf;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex};
use std::time::Duration;
use tauri::{AppHandle, Emitter, Manager, State};

pub(crate) mod provider;
#[path = "../../../../shared/visualtex-backend/src/ocr_common.rs"]
mod common;
#[path = "../../../../shared/visualtex-backend/src/ocr_local.rs"]
mod local;

pub(crate) use common::*;
pub(crate) use local::*;

/// The bundled ONNX Runtime (Contents/Frameworks, scripts/prepare_onnxruntime.mjs and tauri.macos.conf.json).
const ONNXRUNTIME_LIBRARY: &str = "libonnxruntime.1.24.4.dylib";

/// `<app data>/ocr-models` (~/Library/Application Support/com.visualtex.studio/ocr-models).
fn platform_models_parent(app: &AppHandle) -> Result<PathBuf, String> {
    Ok(platform_settings_dir(app)?.join("ocr-models"))
}

fn platform_settings_dir(app: &AppHandle) -> Result<PathBuf, String> {
    app.path()
        .app_data_dir()
        .map_err(|error| format!("Unable to resolve the application data directory: {error}"))
}

/// No GPU: Core ML runs the int8 models slower than the CPU and reads them wrongly (measured 11-30 on an Apple M
/// chip, each model alone: formula and text recognisers give garbage, every model is slower), so the Mac runs OCR on
/// the CPU and offers no GPU switch.
fn platform_gpu() -> Option<visualtex_ocr::Gpu> {
    None
}

fn platform_gpu_adapter() -> GpuAdapter {
    GpuAdapter { name: None, memory_mb: 0 }
}

/// Contents/Frameworks of the app bundle (Tauri copies bundle.macOS.frameworks there; a development build has
/// them in target/<profile>/../Frameworks too), else src-tauri/resources/onnxruntime in a development build.
fn platform_onnxruntime_candidates(_app: &AppHandle) -> Vec<PathBuf> {
    let mut candidates = Vec::new();
    if let Some(directory) = std::env::current_exe().ok().and_then(|exe| exe.parent().map(PathBuf::from)) {
        candidates.push(directory.join("../Frameworks").join(ONNXRUNTIME_LIBRARY));
        candidates.push(directory.join(ONNXRUNTIME_LIBRARY));
    }
    #[cfg(debug_assertions)]
    candidates.push(PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("resources").join("onnxruntime").join(ONNXRUNTIME_LIBRARY));
    candidates
}

fn platform_legacy_candidates(app: &AppHandle) -> Vec<PathBuf> {
    platform_settings_dir(app)
        .map(|settings| visualtex_ocr::service::macos_legacy_candidates(&settings))
        .unwrap_or_default()
}

fn platform_after_legacy_cleanup(_app: &AppHandle) {}

fn platform_progress_hook(app: &AppHandle, progress: &Value) {
    crate::quick_ocr::handle_ocr_progress(app, progress);
}

fn platform_log(message: String) {
    eprintln!("VisualTeX OCR: {message}");
}

#[tauri::command]
pub(crate) async fn get_ocr_provider_configuration(
    app: AppHandle,
    state: State<'_, OcrState>,
) -> Result<provider::OcrProviderConfigurationView, String> {
    let state = state.inner().clone();
    tauri::async_runtime::spawn_blocking(move || state.provider_configuration(&app))
        .await
        .map_err(|error| format!("Unable to finish OCR provider configuration lookup: {error}"))?
}

#[tauri::command]
pub(crate) fn save_ocr_provider_configuration(
    app: AppHandle,
    state: State<'_, OcrState>,
    configuration: provider::OcrProviderConfigurationUpdate,
) -> Result<provider::OcrProviderConfigurationView, String> {
    let saved = state.save_provider_configuration(&app, configuration)?;
    let _ = app.emit("ocr-provider-configuration-changed", &saved);
    Ok(saved)
}
