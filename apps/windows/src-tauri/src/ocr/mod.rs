//! OCR: the local MathCraft engine on ONNX Runtime and its model pack (the part both backends share,
//! visualtex-backend/src/ocr_local.rs), the online providers (provider.rs), and the Windows parts: where the files
//! live, DirectML on the first adapter, the old OCR data, the silent OCR status window.
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::collections::VecDeque;
use std::env;
use std::path::PathBuf;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex};
use std::time::Duration;
use tauri::{AppHandle, Manager, State};

pub(crate) mod provider;
#[path = "../../../../shared/visualtex-backend/src/ocr_common.rs"]
mod common;
#[path = "../../../../shared/visualtex-backend/src/ocr_local.rs"]
mod local;

pub(crate) use common::*;
pub(crate) use local::*;

/// `<app data>/ocr-models`: %LOCALAPPDATA%\VisualTeXData\ocr-models (beside the old ocr-runtime).
fn platform_models_parent(app: &AppHandle) -> Result<PathBuf, String> {
    if let Some(local_appdata) = env::var_os("LOCALAPPDATA") {
        return Ok(PathBuf::from(local_appdata).join("VisualTeXData").join("ocr-models"));
    }
    Ok(platform_settings_dir(app)?.join("ocr-models"))
}

/// The settings folder (%APPDATA%\com.visualtex.studio).
fn platform_settings_dir(app: &AppHandle) -> Result<PathBuf, String> {
    app.path()
        .app_data_dir()
        .map_err(|error| format!("Unable to resolve the application data directory: {error}"))
}

fn platform_gpu() -> Option<visualtex_ocr::Gpu> {
    Some(visualtex_ocr::Gpu::DirectMl(0))
}

/// DirectML's adapter 0 as DXGI enumerates it: its name and dedicated memory.
fn platform_gpu_adapter() -> GpuAdapter {
    #[cfg(windows)]
    {
        use windows::Win32::Graphics::Dxgi::{CreateDXGIFactory1, IDXGIFactory1};
        let description = unsafe {
            CreateDXGIFactory1::<IDXGIFactory1>()
                .and_then(|factory| factory.EnumAdapters1(0))
                .and_then(|adapter| adapter.GetDesc1())
        };
        if let Ok(description) = description {
            let length = description.Description.iter().position(|unit| *unit == 0).unwrap_or(description.Description.len());
            let name = String::from_utf16_lossy(&description.Description[..length]).trim().to_string();
            return GpuAdapter {
                name: (!name.is_empty()).then_some(name),
                memory_mb: (description.DedicatedVideoMemory as u64) / (1024 * 1024),
            };
        }
    }
    GpuAdapter::default()
}

/// onnxruntime.dll beside visualtex.exe (DirectML.dll and onnxruntime_providers_shared.dll are there too); a
/// development build also looks in src-tauri/resources/onnxruntime (scripts/prepare_onnxruntime.mjs).
fn platform_onnxruntime_candidates(_app: &AppHandle) -> Vec<PathBuf> {
    let mut candidates = Vec::new();
    if let Some(directory) = env::current_exe().ok().and_then(|exe| exe.parent().map(PathBuf::from)) {
        candidates.push(directory.join("onnxruntime.dll"));
    }
    #[cfg(debug_assertions)]
    candidates.push(PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("resources").join("onnxruntime").join("onnxruntime.dll"));
    candidates
}

/// The old Python/Paddle OCR roots (visualtex_ocr::service::legacy decides which really are).
fn platform_legacy_candidates(app: &AppHandle) -> Vec<PathBuf> {
    let variable = |name: &str| env::var_os(name).map(PathBuf::from);
    let (Some(appdata), Some(local_appdata), Some(profile)) = (variable("APPDATA"), variable("LOCALAPPDATA"), variable("USERPROFILE")) else {
        return Vec::new();
    };
    let documents = app.path().document_dir().ok();
    let mut candidates = visualtex_ocr::service::windows_legacy_candidates(&appdata, &local_appdata, &profile, documents.as_deref());
    if let Ok(settings) = platform_settings_dir(app) {
        let legacy = settings.join("ocr-runtime");
        if !candidates.contains(&legacy) {
            candidates.push(legacy);
        }
    }
    candidates
}

/// The old storage pointer (%APPDATA%\VisualTeX\ocr-storage.json) goes after the roots it named; the online
/// provider settings (%APPDATA%\com.visualtex.studio\ocr\) stay.
fn platform_after_legacy_cleanup(_app: &AppHandle) {
    let Some(appdata) = env::var_os("APPDATA").map(PathBuf::from) else {
        return;
    };
    let pointer = appdata.join("VisualTeX").join(visualtex_ocr::service::legacy::LEGACY_STORAGE_CONFIG_FILE);
    if pointer.is_file() {
        match std::fs::remove_file(&pointer) {
            Ok(()) => platform_log(format!("old OCR storage configuration removed: {}", pointer.display())),
            Err(error) => platform_log(format!("old OCR storage configuration could not be removed: {}: {error}", pointer.display())),
        }
    }
}

fn platform_progress_hook(app: &AppHandle, progress: &Value) {
    #[cfg(windows)]
    crate::windows_silent_ocr_hotkey::handle_ocr_progress(app, progress);
    #[cfg(not(windows))]
    let _ = (app, progress);
}

/// Whether the user typed or used the mouse within `within` while one of VisualTeX's windows (main, Office editor)
/// was in front.
#[cfg(windows)]
pub(crate) fn user_active(within: Duration) -> bool {
    use windows::Win32::UI::Input::KeyboardAndMouse::{GetLastInputInfo, LASTINPUTINFO};
    use windows::Win32::UI::WindowsAndMessaging::{GetForegroundWindow, GetWindowThreadProcessId};
    #[link(name = "kernel32")]
    unsafe extern "system" {
        fn GetTickCount() -> u32;
    }
    unsafe {
        let mut process = 0u32;
        GetWindowThreadProcessId(GetForegroundWindow(), Some(&mut process));
        if process != std::process::id() {
            return false;
        }
        let mut input = LASTINPUTINFO { cbSize: std::mem::size_of::<LASTINPUTINFO>() as u32, dwTime: 0 };
        GetLastInputInfo(&mut input).as_bool()
            && u128::from(GetTickCount().wrapping_sub(input.dwTime)) <= within.as_millis()
    }
}

fn platform_log(message: String) {
    crate::app_lifecycle::append_lifecycle_log(message);
}

#[tauri::command]
pub(crate) fn get_ocr_provider_configuration(
    app: AppHandle,
    state: State<'_, OcrState>,
) -> Result<provider::OcrProviderConfigurationView, String> {
    state.provider_configuration(&app)
}

#[tauri::command]
pub(crate) fn save_ocr_provider_configuration(
    app: AppHandle,
    state: State<'_, OcrState>,
    configuration: provider::OcrProviderConfigurationUpdate,
) -> Result<provider::OcrProviderConfigurationView, String> {
    state.save_provider_configuration(&app, configuration)
}

#[cfg(windows)]
#[tauri::command]
pub(crate) fn configure_silent_ocr(
    app: AppHandle,
    enabled: bool,
    copy_format: String,
) -> Result<String, String> {
    crate::windows_silent_ocr_hotkey::configure(&app, enabled, &copy_format)
}
