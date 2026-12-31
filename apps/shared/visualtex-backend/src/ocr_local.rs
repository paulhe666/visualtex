//! The OCR state both backends share: the online providers (provider.rs, per backend), the event bus the Office
//! editor polls, and the local engine, `visualtex_ocr::service::LocalOcr` (MathCraft int8, mixed mode, on ONNX
//! Runtime), with its model pack (download, install from a file, remove), the device setting, warm-up, the clean-up
//! of the old Python/Paddle OCR data, and the Tauri commands for all of it.
//!
//! Each backend includes this file as its ocr::local module and re-exports it, so `super` is that backend's ocr
//! module. It provides the platform parts:
//! - `platform_models_parent(app)`: `<app data>/ocr-models` (the pack goes to its `mathcraft-int8` folder),
//! - `platform_settings_dir(app)`: where `ocr-settings.json` and the legacy clean-up marker live,
//! - `platform_gpu()`: the GPU the engine asks for (DirectML adapter 0), or None where no GPU helps (macOS: Core ML
//!   reads the int8 models wrongly and slower than the CPU, measured 11-30),
//! - `platform_gpu_adapter()`: that GPU's name and dedicated memory,
//! - `platform_onnxruntime_candidates(app)`: where the bundled ONNX Runtime library may be,
//! - `platform_legacy_candidates(app)` and `platform_after_legacy_cleanup(app)`: the old OCR data,
//! - `platform_progress_hook(app, progress)`: the silent OCR status window,
//! - `platform_log(message)`.

use super::*;

use serde::{Deserialize, Serialize};
use serde_json::json;
use std::fs;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicU64, Ordering};
use std::sync::{Arc, Mutex, OnceLock};
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};
use tauri::{AppHandle, Emitter, Manager, State};
use visualtex_ocr::service::{
    self as engine_service, DownloadCancel, DownloadProgress, DownloadState, ErrorCode, LocalOcr, LocalOcrOptions,
    OcrOutput, PackStatus, ServiceError,
};
use visualtex_ocr::{Device, Stage};

const OCR_SETTINGS_FILE: &str = "ocr-settings.json";
const LEGACY_CLEANUP_MARKER_FILE: &str = "ocr-legacy-cleanup.json";
const STARTUP_WARMUP_DELAY: Duration = Duration::from_secs(15);
/// The loaded engine is released after this long without any VisualTeX activity.
const IDLE_RELEASE_AFTER: Duration = Duration::from_secs(30 * 60);
const IDLE_CHECK_INTERVAL: Duration = Duration::from_secs(60);

/// `<app data>/ocr-settings.json`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct OcrSettings {
    #[serde(default = "default_true")]
    pub(crate) use_gpu: bool,
    /// The 识别 menu's 保留编号: results keep their equation numbers (`\tag`); off, every result loses them.
    #[serde(default = "default_true")]
    pub(crate) keep_equation_numbers: bool,
}

fn default_true() -> bool {
    true
}

impl Default for OcrSettings {
    fn default() -> Self {
        Self { use_gpu: true, keep_equation_numbers: true }
    }
}

/// The GPU the engine runs on when asked to.
#[derive(Debug, Clone, Default)]
pub(crate) struct GpuAdapter {
    pub(crate) name: Option<String>,
    /// Dedicated memory in MB (0 = unknown); only picks the GPU batch size.
    pub(crate) memory_mb: u64,
}

/// get_ocr_runtime_status (the frontend's OcrRuntimeStatus).
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct OcrRuntimeStatus {
    pub(crate) engine: &'static str,
    pub(crate) model_installed: bool,
    pub(crate) model_version: Option<String>,
    pub(crate) model_path: Option<String>,
    pub(crate) model_problems: Vec<String>,
    /// "gpu" | "cpu": where recognition runs (or will run).
    pub(crate) device: &'static str,
    /// Whether this platform offers the GPU switch at all.
    pub(crate) gpu_available: bool,
    pub(crate) gpu_requested: bool,
    pub(crate) gpu_name: Option<String>,
    pub(crate) gpu_fallback_reason: Option<String>,
    pub(crate) warm: bool,
    pub(crate) download_url: &'static str,
    pub(crate) download_size_bytes: u64,
    pub(crate) message: Option<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "kebab-case")]
pub(crate) enum ModelDownloadState {
    Downloading,
    Verifying,
    Installing,
    Complete,
    Cancelled,
    Failed,
}

/// `ocr-model-download-progress` and get_ocr_model_download_status.
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct OcrModelDownloadSnapshot {
    pub(crate) model: &'static str,
    pub(crate) state: ModelDownloadState,
    pub(crate) downloaded_bytes: u64,
    pub(crate) total_bytes: u64,
    pub(crate) percent: u8,
    pub(crate) speed_bytes_per_second: u64,
    pub(crate) eta_seconds: Option<u64>,
    pub(crate) message: String,
    pub(crate) error: Option<String>,
}

impl OcrModelDownloadSnapshot {
    fn new(state: ModelDownloadState, message: impl Into<String>) -> Self {
        Self {
            model: LOCAL_OCR_MODEL,
            state,
            downloaded_bytes: 0,
            total_bytes: engine_service::PACK_SIZE,
            percent: 0,
            speed_bytes_per_second: 0,
            eta_seconds: None,
            message: message.into(),
            error: None,
        }
    }

    fn from_progress(progress: &DownloadProgress) -> Self {
        let total = if progress.total_bytes > 0 { progress.total_bytes } else { engine_service::PACK_SIZE };
        let (state, message) = match progress.state {
            DownloadState::Connecting | DownloadState::Downloading => (ModelDownloadState::Downloading, "正在下载 OCR 模型".to_string()),
            DownloadState::Retrying => (
                ModelDownloadState::Downloading,
                format!("下载中断，正在重试（第 {} 次）", progress.attempt.saturating_add(1)),
            ),
            DownloadState::Verifying => (ModelDownloadState::Verifying, "正在校验 OCR 模型".to_string()),
            DownloadState::Complete => (ModelDownloadState::Installing, "正在安装 OCR 模型".to_string()),
        };
        Self {
            model: LOCAL_OCR_MODEL,
            state,
            downloaded_bytes: progress.downloaded_bytes,
            total_bytes: total,
            percent: percent_of(progress.downloaded_bytes, total),
            speed_bytes_per_second: progress.speed_bytes_per_second,
            eta_seconds: progress.eta_seconds,
            message,
            error: progress.error.clone(),
        }
    }
}

fn percent_of(done: u64, total: u64) -> u8 {
    if total == 0 {
        return 0;
    }
    ((done.min(total) as u128 * 100) / total as u128) as u8
}

#[derive(Default)]
struct ModelDownload {
    running: AtomicBool,
    cancel: DownloadCancel,
    snapshot: Mutex<Option<OcrModelDownloadSnapshot>>,
}

impl ModelDownload {
    fn set(&self, snapshot: OcrModelDownloadSnapshot) {
        if let Ok(mut guard) = self.snapshot.lock() {
            *guard = Some(snapshot);
        }
    }

    fn snapshot(&self) -> Option<OcrModelDownloadSnapshot> {
        self.snapshot.lock().ok().and_then(|guard| guard.clone())
    }
}

/// Only one model operation (download, install, removal) at a time.
struct ModelOperationLease(Arc<AtomicBool>);

impl Drop for ModelOperationLease {
    fn drop(&mut self) {
        self.0.store(false, Ordering::SeqCst);
    }
}

#[derive(Clone)]
pub(crate) struct OcrState {
    providers: provider::OcrProviderState,
    events: OcrEventBus,
    /// Bumped by every cancel: an online request in flight stops.
    cancel_generation: Arc<AtomicU64>,
    /// The ONNX Runtime library loaded at start-up, or why it could not be.
    runtime: Arc<OnceLock<Result<PathBuf, String>>>,
    engine: Arc<Mutex<Option<Arc<LocalOcr>>>>,
    /// The last verified state of the model pack (hashing ~80 MB is not done for every status read).
    pack: Arc<Mutex<Option<PackStatus>>>,
    settings: Arc<Mutex<Option<OcrSettings>>>,
    model_operation: Arc<AtomicBool>,
    download: Arc<ModelDownload>,
    /// The frontend asked for a warm-up: the start-up warm-up is not needed.
    warmup_requested: Arc<AtomicBool>,
    /// The last time VisualTeX was used, in the main app or from Office (see `start_idle_release`).
    last_activity: Arc<Mutex<Instant>>,
}

impl Default for OcrState {
    fn default() -> Self {
        Self {
            providers: provider::OcrProviderState::default(),
            events: OcrEventBus::default(),
            cancel_generation: Arc::new(AtomicU64::new(0)),
            runtime: Arc::new(OnceLock::new()),
            engine: Arc::new(Mutex::new(None)),
            pack: Arc::new(Mutex::new(None)),
            settings: Arc::new(Mutex::new(None)),
            model_operation: Arc::new(AtomicBool::new(false)),
            download: Arc::new(ModelDownload::default()),
            warmup_requested: Arc::new(AtomicBool::new(false)),
            last_activity: Arc::new(Mutex::new(Instant::now())),
        }
    }
}

/// The model pack's folder: `<app data>/ocr-models/mathcraft-int8`.
pub(crate) fn local_models_dir(app: &AppHandle) -> Result<PathBuf, String> {
    Ok(platform_models_parent(app)?.join(engine_service::PACK_INSTALL_DIR))
}

fn settings_path(app: &AppHandle) -> Result<PathBuf, String> {
    Ok(platform_settings_dir(app)?.join(OCR_SETTINGS_FILE))
}

fn read_settings_file(path: &Path) -> OcrSettings {
    fs::read(path)
        .ok()
        .and_then(|bytes| serde_json::from_slice::<OcrSettings>(&bytes).ok())
        .unwrap_or_default()
}

fn write_settings_file(path: &Path, settings: &OcrSettings) -> Result<(), String> {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent).map_err(|error| format!("Unable to create {}: {error}", parent.display()))?;
    }
    let bytes = serde_json::to_vec_pretty(settings).map_err(|error| format!("Unable to encode the OCR settings: {error}"))?;
    fs::write(path, bytes).map_err(|error| format!("Unable to save the OCR settings to {}: {error}", path.display()))
}

fn device_for(settings: OcrSettings) -> Device {
    match platform_gpu() {
        Some(gpu) if settings.use_gpu => Device::Gpu(gpu),
        _ => Device::Cpu,
    }
}

fn gpu_adapter() -> &'static GpuAdapter {
    static ADAPTER: OnceLock<GpuAdapter> = OnceLock::new();
    ADAPTER.get_or_init(platform_gpu_adapter)
}

/// The app-facing text of an engine error: OCR_CANCELLED alone, a missing model as OCR_MODEL_MISSING (the frontend
/// opens the OCR window for it), anything else with its code.
pub(crate) fn service_error_text(error: &ServiceError) -> String {
    match error.code {
        ErrorCode::Cancelled => OCR_CANCELLED.to_string(),
        ErrorCode::ModelsMissing => format!("OCR_MODEL_MISSING: the OCR model is not installed or damaged. {}", error.message),
        code => format!("{}: {}", code.as_str(), error.message),
    }
}

/// The progress stage the frontend knows for an engine stage: loading the models is "model-wait" (as waiting for
/// a running request is).
fn progress_stage(stage: Stage) -> (&'static str, &'static str) {
    match stage {
        Stage::LoadModels => ("model-wait", "正在加载 OCR 模型"),
        other => (other.as_str(), stage_message(other.as_str())),
    }
}

fn stage_message(stage: &str) -> &'static str {
    match stage {
        "preprocess" => "正在预处理图像",
        "detect" => "正在检测公式和文字",
        "recognize-formulas" => "正在识别公式",
        "recognize-text" => "正在识别文字",
        "layout" => "正在整理识别结果",
        "model-wait" => "正在等待上一项识别完成",
        _ => "正在识别",
    }
}

/// `ocr-recognition-progress` to the windows, the Office editor's event bus and the silent OCR status window (the
/// online providers use it too, with their own stages and messages).
pub(crate) fn emit_recognition_progress(app: &AppHandle, request_id: &str, stage: &str, message: impl Into<String>, model: &str) {
    let progress = json!({
        "event": "progress",
        "id": request_id,
        "stage": stage,
        "message": message.into(),
        "model": model,
    });
    let _ = app.emit("ocr-recognition-progress", &progress);
    platform_progress_hook(app, &progress);
    if let Some(state) = app.try_state::<OcrState>() {
        state.events.publish("ocr-recognition-progress", &progress);
    }
}

/// The local engine's output as the commands return it.
pub(crate) fn local_recognition_result(output: OcrOutput) -> OcrRecognitionResult {
    let blocks = output
        .blocks
        .iter()
        .filter_map(|block| serde_json::to_value(block).ok())
        .collect::<Vec<_>>();
    OcrRecognitionResult {
        provider: provider::LOCAL_PROVIDER.to_string(),
        model: LOCAL_OCR_MODEL.to_string(),
        elapsed_ms: output.elapsed_ms,
        processed_width: output.processed_width,
        processed_height: output.processed_height,
        formulas: output.formulas.into_iter().map(|latex| OcrFormulaResult { latex }).collect(),
        markdown: Some(output.markdown),
        lines: Some(
            output
                .lines
                .into_iter()
                .map(|line| OcrLineResult {
                    latex: line.latex,
                    mode: if line.display { "display" } else { "inline" }.to_string(),
                    parts: line.parts,
                })
                .collect(),
        ),
        blocks: Some(blocks),
    }
}

fn idle_release_due(status: &engine_service::OcrStatus, idle: Duration) -> bool {
    status.loaded && !status.busy && idle >= IDLE_RELEASE_AFTER
}

fn request_id() -> String {
    let nonce = SystemTime::now().duration_since(UNIX_EPOCH).map(|elapsed| elapsed.as_nanos()).unwrap_or_default();
    format!("{}-{nonce}", std::process::id())
}

impl OcrState {
    pub(crate) fn provider_configuration(&self, app: &AppHandle) -> Result<provider::OcrProviderConfigurationView, String> {
        self.providers.configuration(app)
    }

    pub(crate) fn save_provider_configuration(
        &self,
        app: &AppHandle,
        configuration: provider::OcrProviderConfigurationUpdate,
    ) -> Result<provider::OcrProviderConfigurationView, String> {
        self.providers.save_configuration(app, configuration)
    }

    pub(crate) fn active_provider(&self, app: &AppHandle) -> Result<String, String> {
        self.providers.active_provider(app)
    }

    pub(crate) fn poll_events(&self, cursor: u64, event: Option<&str>) -> OcrEventEnvelope {
        self.events.poll(cursor, event)
    }

    /// At start-up: loads the bundled ONNX Runtime (once) and starts removing the old Python/Paddle OCR data
    /// (first start of this version only).
    pub(crate) fn initialize(&self, app: &AppHandle) {
        let _ = self.load_runtime(app);
        self.schedule_legacy_cleanup(app);
    }

    fn load_runtime(&self, app: &AppHandle) -> Result<PathBuf, String> {
        self.runtime
            .get_or_init(|| {
                let candidates = platform_onnxruntime_candidates(app);
                let result = match candidates.iter().find(|path| path.is_file()) {
                    None => Err(format!(
                        "The ONNX Runtime library is missing (looked for {})",
                        candidates.iter().map(|path| path.display().to_string()).collect::<Vec<_>>().join(", ")
                    )),
                    Some(path) => engine_service::load_onnxruntime(path).map(|_| path.clone()).map_err(|error| error.message),
                };
                match &result {
                    Ok(path) => platform_log(format!("ONNX Runtime loaded from {}", path.display())),
                    Err(error) => platform_log(format!("ONNX Runtime could not be loaded: {error}")),
                }
                result
            })
            .clone()
    }

    /// The local engine can run: ONNX Runtime is loaded (whether the model is installed is separate).
    pub(crate) fn engine_available(&self) -> bool {
        matches!(self.runtime.get(), Some(Ok(_)))
    }

    fn runtime_error(&self) -> Option<String> {
        match self.runtime.get() {
            Some(Ok(_)) => None,
            Some(Err(error)) => Some(error.clone()),
            None => Some("ONNX Runtime has not been loaded".to_string()),
        }
    }

    fn require_runtime(&self, app: &AppHandle) -> Result<(), String> {
        self.load_runtime(app).map(|_| ()).map_err(|error| format!("OCR_ENGINE_UNAVAILABLE: {error}"))
    }

    fn settings(&self, app: &AppHandle) -> OcrSettings {
        let mut guard = self.settings.lock().unwrap_or_else(|error| error.into_inner());
        if let Some(settings) = *guard {
            return settings;
        }
        let settings = settings_path(app).map(|path| read_settings_file(&path)).unwrap_or_default();
        *guard = Some(settings);
        settings
    }

    /// The engine (created on first use; nothing is loaded until a warm-up or recognition).
    fn local(&self, app: &AppHandle) -> Result<Arc<LocalOcr>, String> {
        let mut guard = self.engine.lock().map_err(|_| "The OCR engine state is unavailable".to_string())?;
        if let Some(engine) = guard.as_ref() {
            return Ok(engine.clone());
        }
        let models = local_models_dir(app)?;
        let engine = Arc::new(LocalOcr::new(
            models,
            LocalOcrOptions {
                device: device_for(self.settings(app)),
                ..Default::default()
            },
        ));
        *guard = Some(engine.clone());
        Ok(engine)
    }

    fn existing_local(&self) -> Option<Arc<LocalOcr>> {
        self.engine.lock().ok().and_then(|guard| guard.clone())
    }

    /// The model pack's state (blocking: hashes the files unless a checked state is cached).
    fn pack_status_blocking(&self, models: &Path, refresh: bool) -> PackStatus {
        if !refresh {
            if let Some(status) = self.pack.lock().ok().and_then(|guard| guard.clone()) {
                if status.root == models {
                    return status;
                }
            }
        }
        let status = engine_service::verify(models);
        if let Ok(mut guard) = self.pack.lock() {
            *guard = Some(status.clone());
        }
        status
    }

    fn forget_pack_status(&self) {
        if let Ok(mut guard) = self.pack.lock() {
            *guard = None;
        }
    }

    fn status_blocking(&self, app: &AppHandle, refresh: bool) -> Result<OcrRuntimeStatus, String> {
        let models = local_models_dir(app)?;
        let pack = self.pack_status_blocking(&models, refresh);
        let settings = self.settings(app);
        let engine = self.existing_local().map(|engine| engine.status());
        let fallback = engine.as_ref().and_then(|status| status.gpu_fallback_reason.clone());
        let device = match engine.as_ref().and_then(|status| status.active_device.as_deref()) {
            Some("cpu") => "cpu",
            Some(_) => "gpu",
            None if device_for(settings) != Device::Cpu && fallback.is_none() => "gpu",
            None => "cpu",
        };
        let mut problems = Vec::new();
        if pack.installed {
            problems.extend(pack.missing.iter().map(|file| format!("missing: {file}")));
            problems.extend(pack.corrupt.iter().map(|file| format!("damaged: {file}")));
        }
        let message = self.runtime_error().or_else(|| {
            engine
                .as_ref()
                .and_then(|status| status.last_error.as_ref())
                .filter(|error| !(error.code == ErrorCode::ModelsMissing && !pack.installed))
                .map(service_error_text)
        });
        Ok(OcrRuntimeStatus {
            engine: LOCAL_OCR_MODEL,
            model_installed: pack.installed,
            model_version: pack
                .pack
                .as_ref()
                .map(|info| format!("v{} · MathCraft-Models {}", info.version, info.upstream_release)),
            model_path: pack.installed.then(|| models.display().to_string()),
            model_problems: problems,
            device,
            gpu_available: platform_gpu().is_some(),
            gpu_requested: settings.use_gpu && platform_gpu().is_some(),
            gpu_name: gpu_adapter().name.clone(),
            gpu_fallback_reason: fallback,
            warm: engine.as_ref().is_some_and(|status| status.loaded),
            download_url: engine_service::PACK_URL,
            download_size_bytes: engine_service::PACK_SIZE,
            message,
        })
    }

    pub(crate) async fn runtime_status(&self, app: AppHandle, force_refresh: bool) -> Result<OcrRuntimeStatus, String> {
        let state = self.clone();
        tauri::async_runtime::spawn_blocking(move || state.status_blocking(&app, force_refresh))
            .await
            .map_err(|error| format!("OCR status task failed: {error}"))?
    }

    /// One recognition (the local engine or the chosen online provider). With the equation-number switch off the
    /// local engine writes no `\tag`; an online result (formulas only) has its `\tag`s removed.
    pub(crate) async fn recognize(&self, app: AppHandle, request: OcrImageRequest) -> Result<OcrRecognitionResult, String> {
        let keep_numbers = self.settings(&app).keep_equation_numbers;
        let provider = self.providers.active_provider(&app)?;
        if provider == provider::LOCAL_PROVIDER {
            return self.recognize_local(app, request, keep_numbers).await;
        }

        let expected_generation = self.cancel_generation.load(Ordering::SeqCst);
        let cancellation_generation = self.cancel_generation.clone();
        let mut result = tokio::select! {
            result = self.providers.recognize_remote(&app, &request) => result,
            _ = wait_for_ocr_cancellation(cancellation_generation, expected_generation) => {
                Err(OCR_CANCELLED.to_string())
            }
        }?;
        if !keep_numbers {
            for formula in &mut result.formulas {
                formula.latex = visualtex_ocr::service::remove_equation_tags(&formula.latex);
            }
        }
        Ok(result)
    }

    async fn recognize_local(&self, app: AppHandle, request: OcrImageRequest, keep_numbers: bool) -> Result<OcrRecognitionResult, String> {
        if request.bytes.is_empty() {
            return Err("The selected image is empty".to_string());
        }
        if request.bytes.len() > MAX_IMAGE_BYTES {
            return Err("The image is larger than the 20 MB limit".to_string());
        }
        self.require_runtime(&app)?;
        self.note_activity();
        let engine = self.local(&app)?;
        let id = request_id();
        if engine.status().busy {
            emit_recognition_progress(&app, &id, "model-wait", stage_message("model-wait"), LOCAL_OCR_MODEL);
        }
        let progress_app = app.clone();
        let progress_id = id.clone();
        let OcrImageRequest { bytes, extension, .. } = request;
        let output = tauri::async_runtime::spawn_blocking(move || {
            engine.recognize(bytes, &extension, keep_numbers, move |stage: Stage| {
                let (stage, message) = progress_stage(stage);
                emit_recognition_progress(&progress_app, &progress_id, stage, message, LOCAL_OCR_MODEL)
            })
        })
        .await;
        self.note_activity();
        let output = output
            .map_err(|error| format!("OCR recognition task failed: {error}"))?
            .map_err(|error| service_error_text(&error))?;
        if output.formulas.is_empty() && output.markdown.trim().is_empty() {
            return Err("OCR 没有识别到公式或文字".to_string());
        }
        Ok(local_recognition_result(output))
    }

    pub(crate) fn cancel(&self, _app: &AppHandle) -> Result<(), String> {
        self.cancel_generation.fetch_add(1, Ordering::SeqCst);
        if let Some(engine) = self.existing_local() {
            engine.cancel();
        }
        Ok(())
    }

    pub(crate) fn shutdown(&self, app: &AppHandle) -> Result<(), String> {
        self.download.cancel.cancel();
        self.cancel(app)
    }

    /// Loads the local engine before the first recognition (only when the local provider is active and the model
    /// is installed).
    pub(crate) async fn warmup(&self, app: AppHandle) -> Result<(), String> {
        if self.active_provider(&app)? != provider::LOCAL_PROVIDER {
            return Ok(());
        }
        self.warmup_requested.store(true, Ordering::SeqCst);
        self.note_activity();
        self.warmup_inner(app).await
    }

    /// A screenshot for OCR begins: loads the engine while the user selects the area.
    #[cfg_attr(not(windows), allow(dead_code))]
    pub(crate) fn warm_for_capture(&self, app: &AppHandle) {
        let state = self.clone();
        let app = app.clone();
        let _ = tauri::async_runtime::spawn(async move {
            // the recognition itself reports what is wrong
            if let Err(error) = state.warmup(app).await {
                platform_log(format!("OCR warm-up for a screenshot failed: {error}"));
            }
        });
    }

    /// VisualTeX is being used (OCR or not): the loaded engine stays.
    pub(crate) fn note_activity(&self) {
        *self.last_activity.lock().unwrap_or_else(|error| error.into_inner()) = Instant::now();
    }

    /// Releases the engine after `IDLE_RELEASE_AFTER` without activity. `user_active` says whether the user worked
    /// in a VisualTeX window within the given time.
    #[cfg_attr(not(windows), allow(dead_code))]
    pub(crate) fn start_idle_release(&self, user_active: fn(Duration) -> bool) {
        let state = self.clone();
        let _ = tauri::async_runtime::spawn(async move {
            loop {
                tokio::time::sleep(IDLE_CHECK_INTERVAL).await;
                if user_active(IDLE_CHECK_INTERVAL) {
                    state.note_activity();
                }
                let idle = state.last_activity.lock().unwrap_or_else(|error| error.into_inner()).elapsed();
                if state.existing_local().is_some_and(|engine| idle_release_due(&engine.status(), idle)) {
                    state.release_engine("no VisualTeX activity for 30 minutes").await;
                }
            }
        });
    }

    /// Frees the engine's memory (after the running recognition); the next recognition loads it again.
    #[cfg_attr(not(windows), allow(dead_code))]
    pub(crate) async fn release_engine(&self, reason: &'static str) {
        let Some(engine) = self.existing_local() else {
            return;
        };
        match tauri::async_runtime::spawn_blocking(move || engine.release()).await {
            Ok(Ok(true)) => platform_log(format!("OCR engine released: {reason}")),
            Ok(Ok(false)) => {}
            Ok(Err(error)) => platform_log(format!("OCR engine could not be released: {}", service_error_text(&error))),
            Err(error) => platform_log(format!("OCR engine release task failed: {error}")),
        }
    }

    async fn warmup_inner(&self, app: AppHandle) -> Result<(), String> {
        self.require_runtime(&app)?;
        let state = self.clone();
        tauri::async_runtime::spawn_blocking(move || {
            let models = local_models_dir(&app)?;
            if !state.pack_status_blocking(&models, false).installed {
                return Ok(());
            }
            let engine = state.local(&app)?;
            engine.warmup().map(|_| ()).map_err(|error| service_error_text(&error))
        })
        .await
        .map_err(|error| format!("OCR warm-up task failed: {error}"))?
    }

    /// After the start-up delay: warms the engine when the local provider is active, the model is installed and the
    /// frontend has not asked already. Not on Windows, where the engine takes GPU memory: it is loaded there when
    /// an OCR begins (`warm_for_capture`, the OCR window) and released when idle.
    #[cfg_attr(windows, allow(dead_code))]
    pub(crate) fn schedule_startup_warmup(&self, app: AppHandle) {
        let state = self.clone();
        let _ = tauri::async_runtime::spawn(async move {
            tokio::time::sleep(STARTUP_WARMUP_DELAY).await;
            if state.warmup_requested.load(Ordering::SeqCst) || !state.engine_available() {
                return;
            }
            if state.active_provider(&app).map(|provider| provider != provider::LOCAL_PROVIDER).unwrap_or(true) {
                return;
            }
            match state.warmup_inner(app).await {
                Ok(()) => {}
                Err(error) => platform_log(format!("OCR startup warmup failed: {error}")),
            }
        });
    }

    fn begin_model_operation(&self, operation: &str) -> Result<ModelOperationLease, String> {
        self.model_operation
            .compare_exchange(false, true, Ordering::SeqCst, Ordering::SeqCst)
            .map_err(|_| format!("Another OCR model operation is running; wait for it to finish before {operation}"))?;
        Ok(ModelOperationLease(self.model_operation.clone()))
    }

    /// Unloads the engine (it holds the model files) before the pack is replaced or removed.
    fn unload_engine(&self) -> Result<(), String> {
        match self.existing_local() {
            Some(engine) => engine.unload().map_err(|error| service_error_text(&error)),
            None => Ok(()),
        }
    }

    fn publish_download(&self, app: &AppHandle, snapshot: OcrModelDownloadSnapshot) {
        let _ = app.emit("ocr-model-download-progress", &snapshot);
        self.events.publish("ocr-model-download-progress", &snapshot);
        self.download.set(snapshot);
    }

    pub(crate) fn model_download_status(&self) -> Option<OcrModelDownloadSnapshot> {
        self.download.snapshot()
    }

    pub(crate) fn cancel_model_download(&self) -> bool {
        let running = self.download.running.load(Ordering::SeqCst);
        self.download.cancel.cancel();
        running
    }

    /// Downloads the model pack from the VisualTeX server (resuming a partial download) and installs it.
    pub(crate) async fn download_model(&self, app: AppHandle) -> Result<OcrRuntimeStatus, String> {
        let _lease = self.begin_model_operation("downloading the OCR model")?;
        self.download
            .running
            .compare_exchange(false, true, Ordering::SeqCst, Ordering::SeqCst)
            .map_err(|_| "The OCR model download is already running".to_string())?;
        struct Running(Arc<ModelDownload>);
        impl Drop for Running {
            fn drop(&mut self) {
                self.0.running.store(false, Ordering::SeqCst);
            }
        }
        let _running = Running(self.download.clone());
        self.download.cancel.reset();

        let result = self.download_and_install(&app).await;
        let snapshot = match &result {
            Ok(_) => OcrModelDownloadSnapshot {
                downloaded_bytes: engine_service::PACK_SIZE,
                percent: 100,
                ..OcrModelDownloadSnapshot::new(ModelDownloadState::Complete, "OCR 模型已安装")
            },
            Err(error) if error.as_str() == OCR_CANCELLED => {
                let mut snapshot = self
                    .download
                    .snapshot()
                    .unwrap_or_else(|| OcrModelDownloadSnapshot::new(ModelDownloadState::Cancelled, ""));
                snapshot.state = ModelDownloadState::Cancelled;
                snapshot.speed_bytes_per_second = 0;
                snapshot.eta_seconds = None;
                snapshot.message = "OCR 模型下载已取消，已下载的部分下次继续".to_string();
                snapshot.error = None;
                snapshot
            }
            Err(error) => {
                let mut snapshot = self
                    .download
                    .snapshot()
                    .unwrap_or_else(|| OcrModelDownloadSnapshot::new(ModelDownloadState::Failed, ""));
                snapshot.state = ModelDownloadState::Failed;
                snapshot.speed_bytes_per_second = 0;
                snapshot.eta_seconds = None;
                snapshot.message = "OCR 模型下载失败".to_string();
                snapshot.error = Some(error.clone());
                snapshot
            }
        };
        self.publish_download(&app, snapshot);
        result?;
        self.runtime_status(app, false).await
    }

    async fn download_and_install(&self, app: &AppHandle) -> Result<(), String> {
        let models = local_models_dir(app)?;
        let parent = models.parent().map(Path::to_path_buf).ok_or_else(|| "Invalid OCR model folder".to_string())?;
        let zip = parent.join(engine_service::PACK_FILE_NAME);
        self.publish_download(app, OcrModelDownloadSnapshot::new(ModelDownloadState::Downloading, "正在连接下载服务器"));

        let client = reqwest::Client::builder()
            .user_agent(concat!("VisualTeX/", env!("CARGO_PKG_VERSION"), " OCR model download"))
            .connect_timeout(Duration::from_secs(30))
            .read_timeout(Duration::from_secs(60))
            .build()
            .map_err(|error| format!("Unable to start the OCR model download: {error}"))?;
        let progress_state = self.clone();
        let progress_app = app.clone();
        engine_service::download_pack_with_client(
            &client,
            engine_service::PACK_URL,
            engine_service::PACK_SHA256,
            Some(engine_service::PACK_SIZE),
            &zip,
            move |progress| progress_state.publish_download(&progress_app, OcrModelDownloadSnapshot::from_progress(progress)),
            &self.download.cancel,
        )
        .await
        .map_err(|error| service_error_text(&error))?;
        if self.download.cancel.is_cancelled() {
            return Err(OCR_CANCELLED.to_string());
        }

        self.publish_download(
            app,
            OcrModelDownloadSnapshot {
                downloaded_bytes: engine_service::PACK_SIZE,
                percent: 100,
                ..OcrModelDownloadSnapshot::new(ModelDownloadState::Installing, "正在安装 OCR 模型")
            },
        );
        let state = self.clone();
        tauri::async_runtime::spawn_blocking(move || {
            let result = state.install_pack_blocking(&zip, &models);
            if result.is_ok() {
                let _ = fs::remove_file(&zip);
            }
            result
        })
        .await
        .map_err(|error| format!("OCR model installation task failed: {error}"))?
    }

    fn install_pack_blocking(&self, package: &Path, models: &Path) -> Result<(), String> {
        self.unload_engine()?;
        let result = engine_service::install_pack(package, models);
        self.forget_pack_status();
        let info = result.map_err(|error| service_error_text(&error))?;
        platform_log(format!("OCR model pack installed: {} v{} ({} files) in {}", info.name, info.version, info.files, info.root.display()));
        Ok(())
    }

    /// Installs a model pack (.zip) the user downloaded.
    pub(crate) async fn install_model_from_file(&self, app: AppHandle, package: PathBuf) -> Result<OcrRuntimeStatus, String> {
        let _lease = self.begin_model_operation("installing the OCR model")?;
        let state = self.clone();
        let install_app = app.clone();
        tauri::async_runtime::spawn_blocking(move || {
            let models = local_models_dir(&install_app)?;
            state.install_pack_blocking(&package, &models)
        })
        .await
        .map_err(|error| format!("OCR model installation task failed: {error}"))??;
        self.runtime_status(app, false).await
    }

    pub(crate) async fn remove_model(&self, app: AppHandle) -> Result<OcrRuntimeStatus, String> {
        let _lease = self.begin_model_operation("removing the OCR model")?;
        let state = self.clone();
        let remove_app = app.clone();
        tauri::async_runtime::spawn_blocking(move || {
            let models = local_models_dir(&remove_app)?;
            state.unload_engine()?;
            let result = engine_service::remove(&models);
            state.forget_pack_status();
            if result.map_err(|error| service_error_text(&error))? {
                platform_log(format!("OCR model removed from {}", models.display()));
            }
            Ok::<(), String>(())
        })
        .await
        .map_err(|error| format!("OCR model removal task failed: {error}"))??;
        self.runtime_status(app, false).await
    }

    /// The equation-number switch: saved, applied to the next result.
    pub(crate) fn set_keep_equation_numbers(&self, app: &AppHandle, keep: bool) -> Result<bool, String> {
        let settings = OcrSettings { keep_equation_numbers: keep, ..self.settings(app) };
        write_settings_file(&settings_path(app)?, &settings)?;
        if let Ok(mut guard) = self.settings.lock() {
            *guard = Some(settings);
        }
        Ok(keep)
    }

    pub(crate) fn keep_equation_numbers(&self, app: &AppHandle) -> bool {
        self.settings(app).keep_equation_numbers
    }

    /// The GPU switch: saved, applied before the next recognition (a warm engine is warmed again on the new device).
    pub(crate) async fn set_device(&self, app: AppHandle, use_gpu: bool) -> Result<OcrRuntimeStatus, String> {
        let settings = OcrSettings { use_gpu, ..self.settings(&app) };
        write_settings_file(&settings_path(&app)?, &settings)?;
        if let Ok(mut guard) = self.settings.lock() {
            *guard = Some(settings);
        }
        if let Some(engine) = self.existing_local() {
            let was_loaded = engine.status().loaded;
            engine.set_device(device_for(settings)).map_err(|error| service_error_text(&error))?;
            if was_loaded {
                let state = self.clone();
                let warm_app = app.clone();
                let _ = tauri::async_runtime::spawn(async move {
                    if let Err(error) = state.warmup_inner(warm_app).await {
                        platform_log(format!("OCR warm-up after the device change failed: {error}"));
                    }
                });
            }
        }
        self.runtime_status(app, false).await
    }

    /// First start of this version: removes the old Python/Paddle OCR environments (on a background thread) and
    /// records it, so later starts skip it.
    fn schedule_legacy_cleanup(&self, app: &AppHandle) {
        let Ok(settings_dir) = platform_settings_dir(app) else {
            return;
        };
        let marker = settings_dir.join(LEGACY_CLEANUP_MARKER_FILE);
        if marker.exists() {
            return;
        }
        let candidates = platform_legacy_candidates(app);
        let cleanup_app = app.clone();
        let _ = std::thread::Builder::new().name("visualtex-ocr-legacy-cleanup".into()).spawn(move || {
            let removed = engine_service::remove_legacy_ocr_data(&candidates);
            let mut failed = false;
            for item in &removed {
                match (&item.error, item.removed) {
                    (Some(error), _) => {
                        failed = true;
                        platform_log(format!("old OCR data could not be removed: {} ({}): {error}", item.path.display(), item.reason));
                    }
                    (None, true) => platform_log(format!("old OCR data removed: {} ({})", item.path.display(), item.reason)),
                    (None, false) => {}
                }
            }
            platform_after_legacy_cleanup(&cleanup_app);
            if failed {
                return; // tried again at the next start
            }
            let record = json!({
                "schemaVersion": 1,
                "completedAtMs": SystemTime::now().duration_since(UNIX_EPOCH).map(|elapsed| elapsed.as_millis() as u64).unwrap_or_default(),
                "removed": removed.iter().filter(|item| item.removed).map(|item| item.path.display().to_string()).collect::<Vec<_>>(),
            });
            if let Some(parent) = marker.parent() {
                let _ = fs::create_dir_all(parent);
            }
            if let Err(error) = fs::write(&marker, serde_json::to_vec_pretty(&record).unwrap_or_default()) {
                platform_log(format!("Unable to record the old OCR data clean-up in {}: {error}", marker.display()));
            }
        });
    }
}

#[tauri::command]
pub(crate) async fn get_ocr_runtime_status(
    app: AppHandle,
    state: State<'_, OcrState>,
    force_refresh: Option<bool>,
) -> Result<OcrRuntimeStatus, String> {
    state.runtime_status(app, force_refresh.unwrap_or(false)).await
}

#[tauri::command]
pub(crate) async fn recognize_formula_image(
    app: AppHandle,
    state: State<'_, OcrState>,
    request: OcrImageRequest,
) -> Result<OcrRecognitionResult, String> {
    state.recognize(app, request).await
}

#[tauri::command]
pub(crate) fn cancel_ocr_recognition(app: AppHandle, state: State<'_, OcrState>) -> Result<(), String> {
    state.cancel(&app)
}

#[tauri::command]
pub(crate) async fn warmup_ocr_model(app: AppHandle, state: State<'_, OcrState>) -> Result<(), String> {
    state.warmup(app).await
}

#[tauri::command]
pub(crate) async fn download_ocr_model(app: AppHandle, state: State<'_, OcrState>) -> Result<OcrRuntimeStatus, String> {
    state.download_model(app).await
}

#[tauri::command]
pub(crate) fn cancel_ocr_model_download(state: State<'_, OcrState>) -> bool {
    state.cancel_model_download()
}

#[tauri::command]
pub(crate) fn get_ocr_model_download_status(state: State<'_, OcrState>) -> Option<OcrModelDownloadSnapshot> {
    state.model_download_status()
}

#[tauri::command]
pub(crate) async fn install_ocr_model_from_file(
    app: AppHandle,
    state: State<'_, OcrState>,
    package_path: String,
) -> Result<OcrRuntimeStatus, String> {
    let package_path = package_path.trim();
    if package_path.is_empty() {
        return Err("No OCR model package was selected".to_string());
    }
    state.install_model_from_file(app, PathBuf::from(package_path)).await
}

#[tauri::command]
pub(crate) async fn remove_ocr_model(app: AppHandle, state: State<'_, OcrState>) -> Result<OcrRuntimeStatus, String> {
    state.remove_model(app).await
}

#[tauri::command]
pub(crate) async fn set_ocr_device(app: AppHandle, state: State<'_, OcrState>, use_gpu: bool) -> Result<OcrRuntimeStatus, String> {
    state.set_device(app, use_gpu).await
}

#[tauri::command]
pub(crate) fn get_ocr_keep_equation_numbers(app: AppHandle, state: State<'_, OcrState>) -> bool {
    state.keep_equation_numbers(&app)
}

#[tauri::command]
pub(crate) fn set_ocr_keep_equation_numbers(app: AppHandle, state: State<'_, OcrState>, keep: bool) -> Result<bool, String> {
    state.set_keep_equation_numbers(&app, keep)
}

#[cfg(test)]
mod local_tests {
    use super::*;

    #[test]
    fn settings_default_to_the_gpu_and_round_trip() {
        let root = tempfile::tempdir().unwrap();
        let path = root.path().join("nested").join(OCR_SETTINGS_FILE);
        assert_eq!(read_settings_file(&path), OcrSettings::default());
        let saved = OcrSettings { use_gpu: false, keep_equation_numbers: false };
        write_settings_file(&path, &saved).unwrap();
        assert_eq!(read_settings_file(&path), saved);
        assert_eq!(fs::read_to_string(&path).unwrap().contains("\"useGpu\": false"), true);
        assert_eq!(fs::read_to_string(&path).unwrap().contains("\"keepEquationNumbers\": false"), true);
        // older files (the GPU switch only) keep the numbers
        fs::write(&path, br#"{"useGpu": false}"#).unwrap();
        assert_eq!(read_settings_file(&path), OcrSettings { use_gpu: false, keep_equation_numbers: true });
        fs::write(&path, b"{}").unwrap();
        assert_eq!(read_settings_file(&path), OcrSettings::default());
        fs::write(&path, b"not json").unwrap();
        assert_eq!(read_settings_file(&path), OcrSettings::default());
    }

    #[test]
    fn missing_models_say_ocr_model_missing() {
        let error = ServiceError::new(ErrorCode::ModelsMissing, "mathcraft-text-det not installed");
        let text = service_error_text(&error);
        assert!(text.starts_with("OCR_MODEL_MISSING"), "{text}");
        assert!(text.contains("not installed"), "{text}");
        assert_eq!(service_error_text(&ServiceError::cancelled()), OCR_CANCELLED);
        assert!(service_error_text(&ServiceError::new(ErrorCode::Engine, "boom")).starts_with("OCR_ENGINE_FAILED: boom"));
    }

    #[test]
    fn progress_uses_the_frontend_stages() {
        assert_eq!(progress_stage(Stage::LoadModels), ("model-wait", "正在加载 OCR 模型"));
        for (stage, name) in [
            (Stage::Preprocess, "preprocess"),
            (Stage::Detect, "detect"),
            (Stage::RecognizeFormulas, "recognize-formulas"),
            (Stage::RecognizeText, "recognize-text"),
            (Stage::Layout, "layout"),
        ] {
            assert_eq!(progress_stage(stage).0, name);
            assert_ne!(progress_stage(stage).1, stage_message("unknown"));
        }
    }

    #[test]
    fn only_a_loaded_idle_engine_is_released() {
        let engine = LocalOcr::new(std::env::temp_dir(), LocalOcrOptions::default());
        let mut status = engine.status();
        assert!(!idle_release_due(&status, IDLE_RELEASE_AFTER), "nothing is loaded");
        status.loaded = true;
        assert!(idle_release_due(&status, IDLE_RELEASE_AFTER));
        assert!(!idle_release_due(&status, IDLE_RELEASE_AFTER - Duration::from_secs(1)));
        status.busy = true;
        assert!(!idle_release_due(&status, IDLE_RELEASE_AFTER), "a recognition is running");
    }

    #[test]
    fn download_snapshots_follow_the_contract() {
        let progress = DownloadProgress {
            state: DownloadState::Downloading,
            downloaded_bytes: engine_service::PACK_SIZE / 4,
            total_bytes: engine_service::PACK_SIZE,
            speed_bytes_per_second: 1000,
            eta_seconds: Some(9),
            attempt: 1,
            resumed_from: 0,
            error: None,
        };
        let value = serde_json::to_value(OcrModelDownloadSnapshot::from_progress(&progress)).unwrap();
        assert_eq!(value["model"], LOCAL_OCR_MODEL);
        assert_eq!(value["state"], "downloading");
        // (a quarter of an odd-sized pack rounds down to 24 %)
        assert_eq!(value["percent"], percent_of(engine_service::PACK_SIZE / 4, engine_service::PACK_SIZE));
        assert_eq!(value["totalBytes"], engine_service::PACK_SIZE);
        assert_eq!(value["etaSeconds"], 9);
        assert!(value["error"].is_null());
        for (state, expected) in [
            (DownloadState::Connecting, "downloading"),
            (DownloadState::Retrying, "downloading"),
            (DownloadState::Verifying, "verifying"),
            (DownloadState::Complete, "installing"),
        ] {
            let snapshot = OcrModelDownloadSnapshot::from_progress(&DownloadProgress { state, ..progress.clone() });
            assert_eq!(serde_json::to_value(snapshot).unwrap()["state"], expected);
        }
        assert_eq!(percent_of(5, 0), 0);
        assert_eq!(percent_of(15, 10), 100);
    }

    #[test]
    fn local_results_carry_markdown_and_blocks() {
        let output = OcrOutput {
            markdown: "Speed $v=t$".into(),
            lines: vec![visualtex_ocr::service::OcrLine {
                latex: "\\text{Speed }v=t".into(),
                display: false,
                parts: vec![OcrPart::Text("Speed ".into()), OcrPart::Math("v=t".into())],
            }],
            formulas: vec!["\\text{Speed }v=t".into()],
            blocks: Vec::new(),
            provider: "CPUExecutionProvider".into(),
            elapsed_ms: 12,
            processed_width: 40,
            processed_height: 20,
        };
        let value = serde_json::to_value(local_recognition_result(output)).unwrap();
        assert_eq!(value["provider"], provider::LOCAL_PROVIDER);
        assert_eq!(value["model"], LOCAL_OCR_MODEL);
        assert_eq!(value["markdown"], "Speed $v=t$");
        assert_eq!(value["blocks"], json!([]));
        assert_eq!(value["formulas"][0]["latex"], "\\text{Speed }v=t");
        assert_eq!(
            value["lines"],
            json!([{ "latex": "\\text{Speed }v=t", "mode": "inline", "parts": [{ "text": "Speed " }, { "math": "v=t" }] }])
        );
        assert_eq!(value["elapsedMs"], 12);
    }

    #[test]
    fn desktop_and_office_state_clones_share_one_engine() {
        let desktop = OcrState::default();
        let office = desktop.clone();
        assert!(Arc::ptr_eq(&desktop.engine, &office.engine));
        assert!(Arc::ptr_eq(&desktop.download, &office.download));
        assert!(Arc::ptr_eq(&desktop.runtime, &office.runtime));
        let lease = desktop.begin_model_operation("a test").unwrap();
        assert!(office.begin_model_operation("a second test").is_err());
        drop(lease);
        assert!(office.begin_model_operation("a third test").is_ok());
        assert!(!desktop.engine_available());
    }
}
