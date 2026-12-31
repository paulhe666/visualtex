//! [`LocalOcr`]: the local OCR engine on its own thread.
//!
//! One [`Engine`] lives on a dedicated worker thread; every request goes through a queue, so
//! requests are serialised and the caller's thread never runs ONNX Runtime. The methods block until
//! the worker answers: call them from a blocking context (Tauri: `tauri::async_runtime::
//! spawn_blocking`), never on the async runtime itself. [`LocalOcr::cancel`] and
//! [`LocalOcr::status`] do not wait and may be called from anywhere.
//!
//! - The engine is created lazily (first `warmup` or `recognize`).
//! - Cancellation: [`LocalOcr::cancel`] cancels every request submitted so far (the running one
//!   stops at its next pipeline stage, queued ones do not start) and they return
//!   [`ErrorCode::Cancelled`] (`OCR_CANCELLED`). Later requests are not affected.
//! - Device: [`LocalOcr::set_device`] takes effect before the next request (the engine is
//!   rebuilt). When the GPU sessions cannot be created, or ONNX Runtime fails while running on the
//!   GPU, the worker falls back to the CPU, retries the request there, and records the reason in
//!   [`OcrStatus::gpu_fallback_reason`]; it stays on the CPU until the next `set_device`.
//! - Before installing or removing the model pack call [`LocalOcr::unload`] (Windows cannot
//!   replace files ONNX Runtime still has open, and the sessions would keep the old models).

use std::panic::{catch_unwind, AssertUnwindSafe};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::mpsc::{channel, Sender};
use std::sync::{Arc, Mutex};
use std::thread::JoinHandle;
use std::time::Instant;

use serde::Serialize;

use super::output::OcrOutput;
use super::{ErrorCode, ServiceError, ServiceResult};
use crate::engine::{Device, Engine, EngineOptions, Gpu, ImageInput, Stage};
use crate::models;

/// Image types the decoder reads (the extension is only checked, decoding goes by content).
const IMAGE_EXTENSIONS: &[&str] = &["png", "jpg", "jpeg", "bmp", "tif", "tiff", "webp", "gif"];

#[derive(Clone, Debug)]
pub struct LocalOcrOptions {
    /// Requested device; [`Device::Cpu`] by default.
    pub device: Device,
    /// Overrides the recogniser batch size (tests); `None` = the engine's fixed size.
    pub batch_size: Option<usize>,
}

impl Default for LocalOcrOptions {
    fn default() -> Self {
        LocalOcrOptions { device: Device::Cpu, batch_size: None }
    }
}

/// A snapshot of the worker (serde: camelCase).
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OcrStatus {
    pub models_root: PathBuf,
    /// `cpu`, `directml:<adapter>` or `coreml`.
    pub requested_device: String,
    /// Device of the loaded engine; `None` while nothing is loaded.
    pub active_device: Option<String>,
    /// ONNX Runtime provider of the loaded engine.
    pub provider: Option<String>,
    /// The engine is created and warm (the next request does not load models).
    pub loaded: bool,
    /// A request or warm-up is running.
    pub busy: bool,
    /// Time of the last model load (hashing + sessions + GPU dummy runs).
    pub warmup_ms: Option<u64>,
    /// Why the GPU was given up for the CPU; `None` when running as requested.
    pub gpu_fallback_reason: Option<String>,
    /// The last failure (cleared by the next success).
    pub last_error: Option<ServiceError>,
    /// Finished recognitions since start.
    pub completed_requests: u64,
}

/// Label used in [`OcrStatus`].
pub fn device_label(device: Device) -> String {
    match device {
        Device::Cpu => "cpu".to_string(),
        Device::Gpu(Gpu::DirectMl(id)) => format!("directml:{id}"),
        Device::Gpu(Gpu::CoreMl) => "coreml".to_string(),
    }
}

type Reply<T> = Sender<ServiceResult<T>>;

enum Job {
    Recognize { id: u64, bytes: Vec<u8>, extension: String, keep_equation_numbers: bool, progress: Box<dyn Fn(Stage) + Send>, reply: Reply<OcrOutput> },
    Warmup { reply: Reply<OcrStatus> },
    SetDevice { device: Device },
    Unload { reply: Reply<()> },
    Release { reply: Reply<bool> },
}

struct Shared {
    status: Mutex<OcrStatus>,
    /// Id of the last submitted request.
    submitted: AtomicU64,
    /// Requests with an id up to this are cancelled.
    cancelled_upto: AtomicU64,
}

impl Shared {
    fn is_cancelled(&self, id: u64) -> bool {
        id <= self.cancelled_upto.load(Ordering::SeqCst)
    }

    fn update(&self, f: impl FnOnce(&mut OcrStatus)) {
        let mut status = self.status.lock().unwrap_or_else(|e| e.into_inner());
        f(&mut status);
    }
}

/// The local OCR engine on a worker thread (see the module doc). `Send + Sync`: keep one in the
/// app state.
pub struct LocalOcr {
    shared: Arc<Shared>,
    tx: Mutex<Option<Sender<Job>>>,
    thread: Mutex<Option<JoinHandle<()>>>,
}

impl LocalOcr {
    /// Starts the worker thread. Nothing is loaded or checked yet.
    pub fn new(models_root: impl Into<PathBuf>, options: LocalOcrOptions) -> Self {
        let root = models_root.into();
        let shared = Arc::new(Shared {
            status: Mutex::new(OcrStatus {
                models_root: root.clone(),
                requested_device: device_label(options.device),
                active_device: None,
                provider: None,
                loaded: false,
                busy: false,
                warmup_ms: None,
                gpu_fallback_reason: None,
                last_error: None,
                completed_requests: 0,
            }),
            submitted: AtomicU64::new(0),
            cancelled_upto: AtomicU64::new(0),
        });
        let (tx, rx) = channel::<Job>();
        let mut worker = Worker { shared: shared.clone(), root, options, engine: None, fallback: false };
        let thread = std::thread::Builder::new()
            .name("visualtex-ocr".into())
            .spawn(move || {
                while let Ok(job) = rx.recv() {
                    worker.run(job);
                }
            })
            .expect("spawn the OCR worker thread");
        LocalOcr { shared, tx: Mutex::new(Some(tx)), thread: Mutex::new(Some(thread)) }
    }

    fn send(&self, job: Job) -> ServiceResult<()> {
        let tx = self.tx.lock().unwrap_or_else(|e| e.into_inner());
        tx.as_ref().and_then(|tx| tx.send(job).ok()).ok_or_else(stopped)
    }

    /// Recognises one image (encoded bytes; `extension` like `png`/`.jpg`, may be empty):
    /// the mixed reading, equation numbers written as `\tag` when `keep_equation_numbers`.
    /// `progress` is called on the worker thread before each [`Stage`]. Blocks until done.
    pub fn recognize(
        &self,
        bytes: Vec<u8>,
        extension: &str,
        keep_equation_numbers: bool,
        progress: impl Fn(Stage) + Send + 'static,
    ) -> ServiceResult<OcrOutput> {
        let id = self.shared.submitted.fetch_add(1, Ordering::SeqCst) + 1;
        let (reply, rx) = channel();
        self.send(Job::Recognize { id, bytes, extension: extension.to_string(), keep_equation_numbers, progress: Box::new(progress), reply })?;
        rx.recv().unwrap_or_else(|_| Err(stopped()))
    }

    /// Cancels the running request and every queued one (they return `OCR_CANCELLED`).
    pub fn cancel(&self) {
        let upto = self.shared.submitted.load(Ordering::SeqCst);
        self.shared.cancelled_upto.fetch_max(upto, Ordering::SeqCst);
    }

    /// Checks the models and creates the sessions (with GPU dummy runs on a GPU) unless already
    /// done. Blocks; returns the status afterwards.
    pub fn warmup(&self) -> ServiceResult<OcrStatus> {
        let (reply, rx) = channel();
        self.send(Job::Warmup { reply })?;
        rx.recv().unwrap_or_else(|_| Err(stopped()))
    }

    /// Requests a device; applied before the next request (the engine is rebuilt, the fallback
    /// state is reset). Does not wait.
    pub fn set_device(&self, device: Device) -> ServiceResult<()> {
        self.shared.update(|s| s.requested_device = device_label(device));
        self.send(Job::SetDevice { device })
    }

    /// Drops the engine and its sessions (waits for the running request). The next request
    /// loads the models again.
    pub fn unload(&self) -> ServiceResult<()> {
        let (reply, rx) = channel();
        self.send(Job::Unload { reply })?;
        rx.recv().unwrap_or_else(|_| Err(stopped()))
    }

    /// Frees the engine's memory while nobody needs it (waits for the running request); the next
    /// request loads the models again. Unlike [`LocalOcr::unload`] a GPU that failed stays given up,
    /// so the reload does not try it again. Returns whether an engine was loaded.
    pub fn release(&self) -> ServiceResult<bool> {
        let (reply, rx) = channel();
        self.send(Job::Release { reply })?;
        rx.recv().unwrap_or_else(|_| Err(stopped()))
    }

    pub fn status(&self) -> OcrStatus {
        self.shared.status.lock().unwrap_or_else(|e| e.into_inner()).clone()
    }

    pub fn models_root(&self) -> PathBuf {
        self.status().models_root
    }
}

impl Drop for LocalOcr {
    fn drop(&mut self) {
        self.cancel();
        drop(self.tx.lock().unwrap_or_else(|e| e.into_inner()).take());
        if let Some(thread) = self.thread.lock().unwrap_or_else(|e| e.into_inner()).take() {
            let _ = thread.join();
        }
    }
}

fn stopped() -> ServiceError {
    ServiceError::new(ErrorCode::WorkerStopped, "the OCR worker has stopped")
}

struct Worker {
    shared: Arc<Shared>,
    root: PathBuf,
    options: LocalOcrOptions,
    engine: Option<Engine>,
    /// Running on the CPU although a GPU was requested.
    fallback: bool,
}

impl Worker {
    fn run(&mut self, job: Job) {
        match job {
            Job::Recognize { id, bytes, extension, keep_equation_numbers, progress, reply } => {
                let result = self.guarded(|w| w.recognize(id, &bytes, &extension, keep_equation_numbers, &*progress));
                self.shared.update(|s| match &result {
                    Ok(_) => {
                        s.completed_requests += 1;
                        s.last_error = None;
                    }
                    Err(e) if e.is_cancelled() => {}
                    Err(e) => s.last_error = Some(e.clone()),
                });
                let _ = reply.send(result);
            }
            Job::Warmup { reply } => {
                let result = self.guarded(|w| w.ensure_engine());
                if let Err(e) = &result {
                    self.shared.update(|s| s.last_error = Some(e.clone()));
                }
                let status = self.shared.status.lock().unwrap_or_else(|e| e.into_inner()).clone();
                let _ = reply.send(result.map(|_| status));
            }
            Job::SetDevice { device } => {
                if device != self.options.device || self.fallback {
                    self.options.device = device;
                    self.drop_engine();
                }
            }
            Job::Unload { reply } => {
                self.drop_engine();
                let _ = reply.send(Ok(()));
            }
            Job::Release { reply } => {
                let was_loaded = self.engine.take().is_some();
                self.shared.update(|s| {
                    s.loaded = false;
                    s.active_device = None;
                    s.provider = None;
                });
                let _ = reply.send(Ok(was_loaded));
            }
        }
    }

    /// Runs a job with `busy` set; a panic drops the engine and becomes an error.
    fn guarded<T>(&mut self, f: impl FnOnce(&mut Self) -> ServiceResult<T>) -> ServiceResult<T> {
        self.shared.update(|s| s.busy = true);
        let result = match catch_unwind(AssertUnwindSafe(|| f(self))) {
            Ok(r) => r,
            Err(panic) => {
                self.drop_engine();
                let what = panic.downcast_ref::<&str>().map(|s| s.to_string()).or_else(|| panic.downcast_ref::<String>().cloned());
                Err(ServiceError::new(ErrorCode::Engine, format!("internal OCR error: {}", what.unwrap_or_else(|| "panic".into()))))
            }
        };
        self.shared.update(|s| s.busy = false);
        result
    }

    fn drop_engine(&mut self) {
        self.engine = None;
        self.fallback = false;
        let requested = device_label(self.options.device);
        self.shared.update(|s| {
            s.loaded = false;
            s.active_device = None;
            s.provider = None;
            s.gpu_fallback_reason = None;
            s.requested_device = requested;
        });
    }

    fn new_engine(&self, device: Device) -> ServiceResult<(Engine, u64)> {
        let t = Instant::now();
        let mut engine = Engine::new(
            &self.root,
            EngineOptions { device, batch_size: self.options.batch_size, ..EngineOptions::default() },
        );
        match engine.warmup() {
            Ok(_) => Ok((engine, t.elapsed().as_millis() as u64)),
            Err(e) => Err(classify_load_error(&self.root, e)),
        }
    }

    /// Creates and warms the engine if needed, falling back to the CPU when the GPU fails.
    fn ensure_engine(&mut self) -> ServiceResult<()> {
        if self.engine.is_some() {
            return Ok(());
        }
        let requested = self.options.device;
        let device = if self.fallback { Device::Cpu } else { requested };
        let (engine, ms, reason) = match self.new_engine(device) {
            Ok((engine, ms)) => (engine, ms, None),
            Err(e) if device != Device::Cpu && e.code == ErrorCode::Engine => {
                let (engine, ms) = self.new_engine(Device::Cpu)?;
                (engine, ms, Some(format!("GPU ({}) could not be used: {}", device_label(device), e.message)))
            }
            Err(e) => return Err(e),
        };
        let active = engine.options().device;
        if let Some(reason) = &reason {
            self.fallback = true;
            self.shared.update(|s| s.gpu_fallback_reason = Some(reason.clone()));
        }
        self.engine = Some(engine);
        self.shared.update(|s| {
            s.loaded = true;
            s.active_device = Some(device_label(active));
            s.provider = Some(active.provider_name().to_string());
            s.warmup_ms = Some(ms);
        });
        Ok(())
    }

    fn recognize(&mut self, id: u64, bytes: &[u8], extension: &str, keep_equation_numbers: bool, progress: &dyn Fn(Stage)) -> ServiceResult<OcrOutput> {
        let shared = self.shared.clone();
        let check = |s: Stage| {
            progress(s);
            !shared.is_cancelled(id)
        };
        if shared.is_cancelled(id) {
            return Err(ServiceError::cancelled());
        }
        check_extension(extension)?;
        let started = Instant::now();
        if self.engine.is_none() && !check(Stage::LoadModels) {
            return Err(ServiceError::cancelled());
        }
        self.ensure_engine()?;
        let mut retried = false;
        loop {
            let engine = self.engine.as_mut().expect("engine loaded");
            let on_gpu = engine.options().device != Device::Cpu;
            // one algorithm for every capture (user 2026-11-30, 2026-12-02): the formula entry inserts the
            // rows, the document entry the Markdown
            let output = engine
                .recognize_mixed_with(ImageInput::Bytes(bytes), &check)
                .map(|r| OcrOutput::from_mixed(&r, keep_equation_numbers, started.elapsed().as_millis() as u64));
            match output {
                Ok(output) => return Ok(output),
                Err(crate::Error::Ort(e)) if on_gpu && !retried && !shared.is_cancelled(id) => {
                    // The GPU failed at run time: continue on the CPU and run this request again.
                    let reason = format!("GPU ({}) failed while recognising: {e}", device_label(self.options.device));
                    self.engine = None;
                    self.fallback = true;
                    self.ensure_engine()?;
                    self.shared.update(|s| s.gpu_fallback_reason = Some(reason));
                    retried = true;
                }
                Err(e) => return Err(e.into()),
            }
        }
    }
}

fn check_extension(extension: &str) -> ServiceResult<()> {
    let ext = extension.trim().trim_start_matches('.').to_ascii_lowercase();
    if ext.is_empty() || IMAGE_EXTENSIONS.contains(&ext.as_str()) {
        Ok(())
    } else {
        Err(ServiceError::new(ErrorCode::InvalidImage, format!("unsupported image type .{ext} (supported: {})", IMAGE_EXTENSIONS.join(", "))))
    }
}

/// A failed warm-up is "models missing" when the files are not all there and valid, an engine
/// error otherwise (only those trigger the GPU fallback).
fn classify_load_error(root: &Path, e: crate::Error) -> ServiceError {
    let report = models::verify_model_dir(root);
    if report.ready() {
        return ServiceError::new(ErrorCode::Engine, e.to_string());
    }
    let detail: Vec<String> = report
        .models
        .iter()
        .filter(|m| !m.complete())
        .map(|m| {
            if !m.exists {
                format!("{} not installed", m.id)
            } else {
                format!("{}: missing [{}], damaged [{}]", m.id, m.missing.join(", "), m.corrupt.join(", "))
            }
        })
        .collect();
    ServiceError::new(ErrorCode::ModelsMissing, format!("the OCR model pack is not installed or damaged under {}: {}", root.display(), detail.join("; ")))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn missing_models_and_bad_extension() {
        let root = std::env::temp_dir().join(format!("vtx-ocr-local-{}", std::process::id()));
        let ocr = LocalOcr::new(&root, LocalOcrOptions::default());
        let e = ocr.recognize(vec![1, 2, 3], "pdf", true, |_| {}).unwrap_err();
        assert_eq!(e.code, ErrorCode::InvalidImage);
        let stages = Arc::new(Mutex::new(Vec::new()));
        let seen = stages.clone();
        let e = ocr.recognize(vec![1, 2, 3], "png", true, move |s| seen.lock().unwrap().push(s)).unwrap_err();
        assert_eq!(e.code, ErrorCode::ModelsMissing, "{e:?}");
        assert!(e.message.contains("mathcraft-formula-det-cpu-int8 not installed"), "{}", e.message);
        assert_eq!(*stages.lock().unwrap(), vec![Stage::LoadModels]);
        let status = ocr.status();
        assert!(!status.loaded && !status.busy);
        assert_eq!(status.last_error.as_ref().map(|e| e.code), Some(ErrorCode::ModelsMissing));
        assert_eq!(ocr.warmup().unwrap_err().code, ErrorCode::ModelsMissing);
        assert!(!ocr.release().unwrap(), "nothing was loaded");
        ocr.cancel();
        assert_eq!(ocr.recognize(vec![], "png", true, |_| {}).unwrap_err().code, ErrorCode::ModelsMissing, "cancel only covers earlier requests");
        assert_eq!(ServiceError::cancelled().to_string(), "OCR_CANCELLED");
    }
}
