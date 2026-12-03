//! The engine: the two recognition profiles of upstream's `MathCraftRuntime` (spec 8.1, 8.2 and
//! 9.2) on top of the stage modules, with lazily created, cached models.
//!
//! - [`Engine::recognize_formula`]: `load_image_rgb`, then section 7.5's
//!   `_recognize_formula_rgb` (polarity, line splitting, batched recognition, repair and the
//!   whole-image fallback). No layout step, no `$` wrapping.
//! - [`Engine::recognize_mixed`]: polarity-normalised page, formula detection + informative
//!   filter, the formula-dominant shortcut, per-box formula recognition in one batch, text OCR on
//!   the formula-masked page (detection on the unmasked page, segments split around formulas),
//!   whole-page fallback, conflict resolution, `annotate_blocks`, `merge_blocks_text`.
//! - [`Engine::recognize_mixed_with`]: the same with a [`Stage`] callback before each pipeline
//!   stage (progress and cancellation; it never changes the result).
//! - [`Engine::warmup`]: upstream's warm-up (verify the model files, create the sessions, no
//!   inference), plus one VisualTeX addition: on a GPU device every GPU session gets one small
//!   dummy run, so the first real request does not pay DirectML/CoreML shader compilation and
//!   graph partitioning. CPU sessions never get a dummy run (upstream behaviour, and dummy runs
//!   cannot change CPU results anyway: every run is stateless).
//!
//! Devices (VisualTeX's plan, measured on an RTX 5090 with DirectML, `~/claude/vtx-ocr/gpu-bench.md`):
//! [`Device::Cpu`] runs everything on the CPU like upstream's int8 path; `Gpu` puts the formula
//! detector, text detector, text recogniser, formula encoder and cross-K/V projection on the GPU
//! and keeps the formula decoder step graph on the CPU (its int8 `MultiHeadAttention` fails on
//! DirectML). Upstream itself switches to FP32 models on any GPU; VisualTeX keeps the int8 set, so
//! GPU results can differ slightly from the CPU. Parity is defined on the CPU only.
//!
//! Batch size: [`crate::formula_rec::BATCH_SIZE`] (8) for both recognisers on every device, unless
//! [`EngineOptions::batch_size`] sets another.
//!
//! The engine is synchronous and needs `&mut self` (ONNX Runtime sessions run through `&mut`);
//! wrap it in a `Mutex` to share it. One engine per process is enough: ort keeps one environment.

use std::collections::HashSet;
use std::path::{Path, PathBuf};
use std::time::{Duration, Instant};

use ndarray::{Array3, ArrayView3};
use serde_json::{json, Value};

use crate::formula_det::FormulaDetector;
use crate::formula_rec::{FormulaDevices, FormulaRecognizer, FORMULA_MAX_NEW_TOKENS};
use crate::image_io;
use crate::layout::{Block, Region};
use crate::models::{self, Profile, FORMULA_DET_ID, FORMULA_REC_ID, TEXT_DET_ID, TEXT_REC_ID};
use crate::pipeline::{Models, Ocr};
use crate::runtime::Device as SessionDevice;
use crate::text_det::TextDetector;
use crate::text_rec::TextRecognizer;
use crate::{Error, Result};

/// A GPU execution provider.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum Gpu {
    /// DirectML adapter index (0 = default adapter). Needs the `directml` feature.
    DirectMl(i32),
    /// Needs the `coreml` feature.
    CoreMl,
}

/// Where the engine runs its models.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum Device {
    Cpu,
    Gpu(Gpu),
}

impl Device {
    /// Upstream's provider name, reported in results.
    pub fn provider_name(self) -> &'static str {
        match self {
            Device::Cpu => "CPUExecutionProvider",
            Device::Gpu(Gpu::DirectMl(_)) => "DmlExecutionProvider",
            Device::Gpu(Gpu::CoreMl) => "CoreMLExecutionProvider",
        }
    }

    /// The session device for the GPU-capable models.
    fn accelerated(self) -> SessionDevice {
        match self {
            Device::Cpu => SessionDevice::Cpu,
            Device::Gpu(Gpu::DirectMl(id)) => SessionDevice::DirectMl(id),
            Device::Gpu(Gpu::CoreMl) => SessionDevice::CoreMl,
        }
    }

    fn formula_devices(self) -> FormulaDevices {
        let d = self.accelerated();
        FormulaDevices { encoder: d, cross_kv: d, step: SessionDevice::Cpu }
    }
}

#[derive(Clone, Debug)]
pub struct EngineOptions {
    pub device: Device,
    /// Overrides the recogniser batch size (formula and text); `None` = [`crate::formula_rec::BATCH_SIZE`].
    pub batch_size: Option<usize>,
    /// Upstream's `min_text_score` (0.45).
    pub min_text_score: f64,
    /// Upstream's `max_new_tokens` / `max_formula_new_tokens` (512, the cap).
    pub max_new_tokens: usize,
}

impl Default for EngineOptions {
    fn default() -> Self {
        EngineOptions {
            device: Device::Cpu,
            batch_size: None,
            min_text_score: 0.45,
            max_new_tokens: FORMULA_MAX_NEW_TOKENS,
        }
    }
}

/// Image input: a file, encoded bytes (PNG, JPEG, BMP, TIFF, WebP, GIF; see [`crate::image_io`]),
/// or an RGB `H x W x 3` array (`H x W` gray and `H x W x 1` are accepted too).
#[derive(Clone, Copy, Debug)]
pub enum ImageInput<'a> {
    Path(&'a Path),
    Bytes(&'a [u8]),
    Rgb(ArrayView3<'a, u8>),
}

impl ImageInput<'_> {
    /// Upstream `load_image_rgb(image)`.
    pub fn load_rgb(&self) -> Result<Array3<u8>> {
        match self {
            ImageInput::Path(p) => image_io::load_image_rgb_path(p),
            ImageInput::Bytes(b) => image_io::load_image_rgb_bytes(b),
            ImageInput::Rgb(a) => image_io::load_image_rgb_array(a.view().into_dyn()),
        }
    }
}

/// Upstream `FormulaRecognitionResult`.
#[derive(Clone, Debug, PartialEq)]
pub struct FormulaResult {
    pub text: String,
    pub score: f64,
    pub provider: String,
    /// Width and height of the decoded image (not in upstream's JSON).
    pub image_size: (u32, u32),
}

impl FormulaResult {
    pub fn to_json(&self) -> Value {
        json!({"text": self.text, "score": self.score, "provider": self.provider})
    }
}

/// Upstream `MixedRecognitionResult`: the merged text, the recognised text segments (before
/// conflict resolution), the annotated blocks in reading order.
#[derive(Clone, Debug, PartialEq)]
pub struct MixedResult {
    pub text: String,
    pub regions: Vec<Region>,
    pub blocks: Vec<Block>,
    pub provider: String,
}

impl MixedResult {
    pub fn to_json(&self) -> Value {
        json!({
            "text": self.text,
            "regions": self.regions.iter().map(Region::to_json).collect::<Vec<_>>(),
            "blocks": self.blocks.iter().map(Block::to_json).collect::<Vec<_>>(),
            "provider": self.provider,
        })
    }
}

/// The steps of [`Engine::recognize_mixed_with`], in the order they run. `RecognizeFormulas` comes
/// before `RecognizeText` (upstream's order); the formula-dominant shortcut skips `RecognizeText`.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "kebab-case")]
pub enum Stage {
    /// Hash-checking the model files and creating the sessions (first request only).
    LoadModels,
    /// Decoding the image and the polarity normalisation.
    Preprocess,
    /// Formula detection.
    Detect,
    /// Formula recognition (all formula boxes in one batched call).
    RecognizeFormulas,
    /// Text detection and recognition on the formula-masked page.
    RecognizeText,
    /// Conflict resolution, reading order, merged text.
    Layout,
}

impl Stage {
    pub fn as_str(self) -> &'static str {
        match self {
            Stage::LoadModels => "load-models",
            Stage::Preprocess => "preprocess",
            Stage::Detect => "detect",
            Stage::RecognizeFormulas => "recognize-formulas",
            Stage::RecognizeText => "recognize-text",
            Stage::Layout => "layout",
        }
    }
}

/// What [`Engine::warmup`] did.
#[derive(Clone, Debug)]
pub struct WarmupReport {
    pub profile: Profile,
    /// The profile was already warm; nothing was checked or loaded.
    pub cached: bool,
    /// Time spent hashing the model files.
    pub verify: Duration,
    /// Models whose sessions were created by this call.
    pub loaded: Vec<&'static str>,
    pub load: Duration,
    /// Time spent in GPU dummy runs (zero on the CPU).
    pub gpu_dummy: Duration,
}

/// The OCR engine. Create it with the models folder (`<root>/<model-id>/...`, upstream's cache
/// layout) and call the `recognize_*` methods; each warms up its profile on first use.
pub struct Engine {
    root: PathBuf,
    options: EngineOptions,
    models: Models,
    warm: HashSet<Profile>,
}

impl Engine {
    /// Nothing is loaded or checked here.
    pub fn new(models_root: impl Into<PathBuf>, options: EngineOptions) -> Self {
        Engine {
            root: models_root.into(),
            options,
            models: Models::default(),
            warm: HashSet::new(),
        }
    }

    pub fn models_root(&self) -> &Path {
        &self.root
    }

    pub fn options(&self) -> &EngineOptions {
        &self.options
    }

    /// The recogniser batch size.
    pub fn rec_batch_size(&self) -> usize {
        self.options.batch_size.unwrap_or(crate::formula_rec::BATCH_SIZE).max(1)
    }

    /// Upstream `warmup(profile)`: on the first call per profile, hash-check the profile's model
    /// files (an error lists missing and corrupt files), then create the sessions that do not
    /// exist yet. Later calls return at once. GPU sessions get one dummy run each (see the module
    /// doc).
    pub fn warmup(&mut self, profile: Profile) -> Result<WarmupReport> {
        let mut report = WarmupReport { profile, cached: true, verify: Duration::ZERO, loaded: Vec::new(), load: Duration::ZERO, gpu_dummy: Duration::ZERO };
        if self.warm.contains(&profile) {
            return Ok(report);
        }
        report.cached = false;
        let t = Instant::now();
        let check = models::verify_profile(&self.root, profile);
        report.verify = t.elapsed();
        if !check.ready(profile) {
            let detail: Vec<String> = check
                .models
                .iter()
                .filter(|m| !m.complete())
                .map(|m| {
                    if !m.exists {
                        format!("{} not installed", m.id)
                    } else {
                        format!("{}: missing [{}], corrupt [{}]", m.id, m.missing.join(", "), m.corrupt.join(", "))
                    }
                })
                .collect();
            return Err(Error::Model(format!("{} models are not ready under {}: {}", profile.name(), self.root.display(), detail.join("; "))));
        }

        let t = Instant::now();
        let device = self.options.device;
        let batch = self.rec_batch_size();
        for &id in profile.model_ids() {
            let dir = self.root.join(id);
            match id {
                FORMULA_DET_ID if self.models.formula_det.is_none() => {
                    self.models.formula_det = Some(FormulaDetector::new(&dir, device.accelerated())?);
                }
                FORMULA_REC_ID if self.models.formula_rec.is_none() => {
                    let mut rec = FormulaRecognizer::new(&dir, device.formula_devices())?;
                    rec.set_max_new_tokens(self.options.max_new_tokens);
                    rec.set_batch_size(batch);
                    self.models.formula_rec = Some(rec);
                }
                TEXT_DET_ID if self.models.text_det.is_none() => {
                    self.models.text_det = Some(TextDetector::new(&dir, device.accelerated())?);
                }
                TEXT_REC_ID if self.models.text_rec.is_none() => {
                    let mut rec = TextRecognizer::new(&dir, device.accelerated())?;
                    rec.max_batch = batch;
                    self.models.text_rec = Some(rec);
                }
                _ => continue,
            }
            report.loaded.push(id);
        }
        report.load = t.elapsed();

        if device != Device::Cpu && !report.loaded.is_empty() {
            let t = Instant::now();
            self.gpu_dummy_runs(&report.loaded)?;
            report.gpu_dummy = t.elapsed();
        }
        self.warm.insert(profile);
        Ok(report)
    }

    /// VisualTeX addition: one small run per newly created GPU session. The detector input is
    /// always 768x768, so its run compiles the real shape; the text models see the common 960
    /// detection size and one 48x320 line; the formula encoder and projection run once with a
    /// one-token decode (the decoder step itself is on the CPU).
    fn gpu_dummy_runs(&mut self, loaded: &[&'static str]) -> Result<()> {
        let white = |h: usize, w: usize| Array3::<u8>::from_elem((h, w, 3), 255);
        for &id in loaded {
            match id {
                FORMULA_DET_ID => {
                    self.models.formula_det.as_mut().unwrap().detect(&white(64, 64))?;
                }
                TEXT_DET_ID => {
                    self.models.text_det.as_mut().unwrap().detect(&white(960, 960))?;
                }
                TEXT_REC_ID => {
                    self.models.text_rec.as_mut().unwrap().recognize(&[white(48, 320)])?;
                }
                FORMULA_REC_ID => {
                    let rec = self.models.formula_rec.as_mut().unwrap();
                    rec.set_max_new_tokens(1);
                    let r = rec.recognize_one(white(64, 256).view());
                    rec.set_max_new_tokens(self.options.max_new_tokens);
                    r?;
                }
                _ => {}
            }
        }
        Ok(())
    }

    /// Upstream `recognize_formula(image)` (spec 8.1).
    pub fn recognize_formula(&mut self, image: ImageInput) -> Result<FormulaResult> {
        self.recognize_formula_with(image, &|_| true)
    }

    /// [`Engine::recognize_formula`] with `stage` called before each step (`LoadModels` when the
    /// models are not loaded yet, `Preprocess`, `RecognizeFormulas`); `false` stops the request
    /// with [`Error::Cancelled`].
    pub fn recognize_formula_with(&mut self, image: ImageInput, stage: &dyn Fn(Stage) -> bool) -> Result<FormulaResult> {
        // one algorithm and one output for every capture (user 2026-11-30, 2026-12-02): formula mode
        // returns the document reading as it is
        let rgb = image.load_rgb()?;
        let (h, w, _) = rgb.dim();
        let mixed = self.recognize_mixed_with(ImageInput::Rgb(rgb.view()), stage)?;
        let score = mixed.blocks.iter().map(|b| b.score).sum::<f64>() / mixed.blocks.len().max(1) as f64;
        Ok(FormulaResult { text: mixed.text, score, provider: mixed.provider, image_size: (w as u32, h as u32) })
    }

    /// Whether the profile's models are checked and loaded (the next request skips `LoadModels`).
    pub fn is_warm(&self, profile: Profile) -> bool {
        self.warm.contains(&profile)
    }

    /// Upstream `recognize_mixed(image)` (spec 8.2, without PDF text lines).
    pub fn recognize_mixed(&mut self, image: ImageInput) -> Result<MixedResult> {
        self.recognize_mixed_with(image, &|_| true)
    }

    /// [`Engine::recognize_mixed`] with `stage` called before each step (see [`Stage`]). When it
    /// returns `false` the request stops there with [`Error::Cancelled`]. The callback only
    /// observes: the result is the same as `recognize_mixed`'s.
    pub fn recognize_mixed_with(&mut self, image: ImageInput, stage: &dyn Fn(Stage) -> bool) -> Result<MixedResult> {
        let enter = |s: Stage| if stage(s) { Ok(()) } else { Err(Error::Cancelled) };
        if !self.warm.contains(&Profile::Mixed) {
            enter(Stage::LoadModels)?;
        }
        self.warmup(Profile::Mixed)?;
        let provider = self.options.device.provider_name().to_string();
        enter(Stage::Preprocess)?;
        let rgb = image.load_rgb()?;
        Ocr { m: &mut self.models, min_text_score: self.options.min_text_score }.read(rgb, &enter, provider)
    }

}
