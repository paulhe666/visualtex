//! Formula recognition with the int8 CPU model set (spec sections 6.1-6.4).
//!
//! Upstream: `adapters/formula_recognizer.py` (`recognize_formula_images`,
//! `_generate_formula_tokens`, `_repeated_token_suffix_start`) and the `CpuDecoder` of
//! `adapters/formula_inference.py`.
//!
//! Per chunk of images:
//! 1. `prepare_formula_image`: `load_image_rgb` (1-channel arrays become 3 equal channels), then
//!    `normalize_formula_polarity`.
//! 2. transformers `ViTImageProcessor` (use_fast=False): Pillow BICUBIC stretch to 384x384 (no
//!    aspect preservation), `uint8 -> float64 * rescale_factor -> float32`, then
//!    `(x - mean) / std` in float32, CHW, stacked to `pixel_values [B, 3, 384, 384]`.
//! 3. Encoder, then the cross-attention K/V projection, once per chunk.
//! 4. Greedy decoding with the decoder-with-past graph, starting from token 2 with empty
//!    `[B, 8, 0, 32]` self-attention caches. Rows that finish (EOS, or the repetition stop) are
//!    removed from every cache tensor on the next step.
//! 5. `tokenizer.decode(ids, skip_special_tokens=True).strip()`, score = mean token confidence
//!    (capped at 0.5 after a repetition stop, 0.0 with no tokens).
//!
//! The int8 graphs quantise activations with `DynamicQuantizeLinear`, whose scale covers the whole
//! batch, so a row's tokens depend on which images share its chunk and on when other rows are
//! compacted out. The chunking (fixed input-order chunks of 8, 6 or 4 on the CPU, 1 for a single
//! image) and the compaction therefore follow upstream exactly.

use std::borrow::Cow;
use std::path::Path;

use ndarray::{Array4, ArrayView3, Axis};
use ort::session::{Session, SessionInputValue};
use ort::value::{DynValue, Tensor, TensorRef};
use serde_json::Value;

use crate::runtime::{self, Device};
use crate::tokenizer::{parse_json, FormulaTokenizer};
use crate::{Error, Result};

/// Upstream's cap on generated tokens (`FORMULA_MAX_NEW_TOKENS`, and `min(max_new_tokens, 512)`).
pub const FORMULA_MAX_NEW_TOKENS: usize = 512;

/// Images per recogniser batch (formula and text), unless [`crate::EngineOptions::batch_size`] says
/// otherwise. int8 results depend on the batch, so it is fixed rather than picked per machine.
pub const BATCH_SIZE: usize = 8;

/// One recognised formula: upstream's `(text, score)` plus whether decoding was cut by the
/// repetition stop (upstream only shows that through the 0.5 score cap).
#[derive(Clone, Debug, PartialEq)]
pub struct FormulaText {
    pub text: String,
    pub score: f64,
    pub repeated: bool,
}

/// Where each of the three formula graphs runs. Upstream runs all three on the CPU for the int8
/// set; VisualTeX may move the encoder and the projection to a GPU (the int8 decoder step graph
/// fails on DirectML, see `runtime`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct FormulaDevices {
    pub encoder: Device,
    pub cross_kv: Device,
    pub step: Device,
}

impl FormulaDevices {
    pub const CPU: FormulaDevices = FormulaDevices { encoder: Device::Cpu, cross_kv: Device::Cpu, step: Device::Cpu };
}

/// `preprocessor_config.json` values that `ViTImageProcessor` uses.
#[derive(Clone, Debug, PartialEq)]
pub struct ImageProcessorConfig {
    pub height: usize,
    pub width: usize,
    pub rescale_factor: f64,
    pub mean: [f32; 3],
    pub std: [f32; 3],
}

impl Default for ImageProcessorConfig {
    /// The values in the MathCraft model's `preprocessor_config.json`.
    fn default() -> Self {
        Self { height: 384, width: 384, rescale_factor: 0.00392156862745098, mean: [0.5; 3], std: [0.5; 3] }
    }
}

impl ImageProcessorConfig {
    /// Read `preprocessor_config.json`. Only the options this model uses are supported: resize
    /// on, BICUBIC (3), rescale on, normalise on; anything else is rejected rather than ignored.
    pub fn from_dir(dir: &Path) -> Result<Self> {
        let path = dir.join("preprocessor_config.json");
        let bytes = std::fs::read(&path).map_err(|e| Error::Model(format!("{}: {e}", path.display())))?;
        let v = parse_json(&bytes, "preprocessor_config.json")?;
        let bad = |m: &str| Error::Model(format!("preprocessor_config.json: {m}"));
        let flag = |k: &str| v.get(k).and_then(Value::as_bool).unwrap_or(true);
        if !flag("do_resize") || !flag("do_rescale") || !flag("do_normalize") {
            return Err(bad("resize, rescale and normalize must be enabled"));
        }
        if v.get("resample").and_then(Value::as_u64).unwrap_or(2) != 3 {
            return Err(bad("only BICUBIC resampling is implemented"));
        }
        let size = |k: &str| v.pointer(&format!("/size/{k}")).and_then(Value::as_u64).map(|x| x as usize);
        let triple = |k: &str| -> Result<[f32; 3]> {
            let a = v.get(k).and_then(Value::as_array).ok_or_else(|| bad(k))?;
            if a.len() != 3 {
                return Err(bad(k));
            }
            let mut out = [0f32; 3];
            for (o, x) in out.iter_mut().zip(a) {
                // numpy builds the mean/std arrays with the image dtype, float32.
                *o = x.as_f64().ok_or_else(|| bad(k))? as f32;
            }
            Ok(out)
        };
        Ok(Self {
            height: size("height").ok_or_else(|| bad("size.height"))?,
            width: size("width").ok_or_else(|| bad("size.width"))?,
            rescale_factor: v.get("rescale_factor").and_then(Value::as_f64).ok_or_else(|| bad("rescale_factor"))?,
            mean: triple("image_mean")?,
            std: triple("image_std")?,
        })
    }
}

/// The int8 formula recogniser: encoder, cross-K/V projection and decoder step sessions, the
/// tokenizer and the image-processor settings.
pub struct FormulaRecognizer {
    encoder: Session,
    cross_kv: Session,
    step: Session,
    tokenizer: FormulaTokenizer,
    processor: ImageProcessorConfig,
    decoder_start_id: i64,
    eos_id: Option<i64>,
    max_new_tokens: usize,
    batch_size: usize,
    encoder_input: String,
    encoder_output: String,
    cross_input: String,
    cross_outputs: Vec<String>,
    past_names: Vec<String>,
    present_names: Vec<String>,
}

impl FormulaRecognizer {
    /// Open `encoder_model.onnx`, `decoder_cross_kv_model.onnx` and `decoder_with_past_model.onnx`
    /// plus the JSON files in `model_dir` (the `mathcraft-formula-rec-cpu-int8` directory).
    pub fn new(model_dir: &Path, devices: FormulaDevices) -> Result<Self> {
        let encoder = runtime::session(&model_dir.join("encoder_model.onnx"), devices.encoder)?;
        let cross_kv = runtime::session(&model_dir.join("decoder_cross_kv_model.onnx"), devices.cross_kv)?;
        let step = runtime::session(&model_dir.join("decoder_with_past_model.onnx"), devices.step)?;
        let tokenizer = FormulaTokenizer::from_dir(model_dir)?;
        let processor = ImageProcessorConfig::from_dir(model_dir)?;
        let (decoder_start_id, eos_id) = load_generation_ids(model_dir)?;

        let first_name = |s: &[ort::value::Outlet], what: &str| {
            s.first().map(|o| o.name().to_string()).ok_or_else(|| Error::Model(format!("{what} graph has no inputs or outputs")))
        };
        let encoder_input = first_name(encoder.inputs(), "encoder")?;
        let encoder_output = first_name(encoder.outputs(), "encoder")?;
        let cross_input = first_name(cross_kv.inputs(), "cross-KV projection")?;
        let cross_outputs: Vec<String> = cross_kv.outputs().iter().map(|o| o.name().to_string()).collect();
        let step_inputs: Vec<String> = step.inputs().iter().map(|o| o.name().to_string()).collect();
        let past_names: Vec<String> = step_inputs.iter().filter(|n| n.starts_with("past_self_")).cloned().collect();
        let present_names = past_names.iter().map(|n| n.replacen("past_", "present_", 1)).collect();
        for name in &step_inputs {
            if name != "input_ids" && !name.starts_with("past_self_") && !cross_outputs.contains(name) {
                return Err(Error::Model(format!("decoder step input {name} has no source")));
            }
        }
        Ok(Self {
            encoder,
            cross_kv,
            step,
            tokenizer,
            processor,
            decoder_start_id,
            eos_id,
            max_new_tokens: FORMULA_MAX_NEW_TOKENS,
            batch_size: BATCH_SIZE,
            encoder_input,
            encoder_output,
            cross_input,
            cross_outputs,
            past_names,
            present_names,
        })
    }

    /// Upstream `recognize_formula_images` with `max_new_tokens=512`: chunks of the batch size
    /// (1 for a single image), consecutive in input order.
    pub fn recognize_views(&mut self, images: &[ArrayView3<u8>]) -> Result<Vec<FormulaText>> {
        let batch = if images.len() > 1 { self.batch_size } else { 1 };
        self.run_chunks(images, batch)
    }

    /// Upstream `recognize_formula_image`: one image, batch 1.
    pub fn recognize_one(&mut self, image: ArrayView3<u8>) -> Result<FormulaText> {
        let mut out = self.run_chunks(&[image], 1)?;
        Ok(out.remove(0))
    }

    /// The chunk size for multi-image calls.
    pub fn set_batch_size(&mut self, batch_size: usize) {
        self.batch_size = batch_size.max(1);
    }

    /// Upstream lets the worker lower the token limit; it is capped at 512.
    pub fn set_max_new_tokens(&mut self, max_new_tokens: usize) {
        self.max_new_tokens = max_new_tokens.min(FORMULA_MAX_NEW_TOKENS);
    }

    fn run_chunks(&mut self, images: &[ArrayView3<u8>], batch_size: usize) -> Result<Vec<FormulaText>> {
        let mut results = Vec::with_capacity(images.len());
        for chunk in images.chunks(batch_size.max(1)) {
            let pixels = pixel_values(chunk, &self.processor)?;
            let generated = self.generate(&pixels)?;
            for row in 0..chunk.len() {
                let ids = &generated.ids[row];
                let scores = &generated.scores[row];
                let text = self.tokenizer.decode_text(ids);
                let mut score = if scores.is_empty() { 0.0 } else { scores.iter().map(|&v| f64::from(v)).sum::<f64>() / scores.len() as f64 };
                if generated.repeated[row] {
                    score = score.min(0.5);
                }
                results.push(FormulaText { text, score, repeated: generated.repeated[row] });
            }
        }
        Ok(results)
    }

    /// `CpuDecoder` + `_generate_formula_tokens`.
    fn generate(&mut self, pixels: &Array4<f32>) -> Result<Generated> {
        let batch = pixels.shape()[0];
        let hidden = {
            let input = TensorRef::from_array_view(pixels)?;
            let mut out = self.encoder.run(vec![(self.encoder_input.as_str(), SessionInputValue::from(input))])?;
            out.remove(self.encoder_output.as_str()).ok_or_else(|| Error::Model("encoder produced no output".into()))?
        };
        // Cache entries in upstream's dict order: the 12 cross tensors, then the self caches.
        let mut cache: Vec<(String, DynValue)> = Vec::with_capacity(self.cross_outputs.len() + self.past_names.len());
        {
            let mut out = self.cross_kv.run(vec![(self.cross_input.as_str(), SessionInputValue::from(&hidden))])?;
            for name in &self.cross_outputs {
                let v = out.remove(name.as_str()).ok_or_else(|| Error::Model(format!("projection output {name} missing")))?;
                cache.push((name.clone(), v));
            }
        }
        drop(hidden);
        let past_start = cache.len();
        for name in &self.past_names {
            cache.push((name.clone(), Tensor::from_array(([batch, 8usize, 0, 32], Vec::<f32>::new()))?.into_dyn()));
        }

        let mut active: Vec<usize> = (0..batch).collect();
        let mut input_ids: Vec<i64> = vec![self.decoder_start_id; batch];
        let mut finished = vec![false; batch];
        let mut g = Generated {
            ids: vec![Vec::new(); batch],
            scores: vec![Vec::new(); batch],
            repeated: vec![false; batch],
        };
        for _position in 0..self.max_new_tokens {
            let (next, confidence) = {
                let ids_tensor = Tensor::from_array(([input_ids.len(), 1usize], input_ids.clone()))?;
                let mut inputs: Vec<(Cow<'_, str>, SessionInputValue<'_>)> = Vec::with_capacity(cache.len() + 1);
                inputs.push((Cow::Borrowed("input_ids"), ids_tensor.into()));
                for (name, value) in &cache {
                    inputs.push((Cow::Borrowed(name.as_str()), value.into()));
                }
                let mut out = self.step.run(inputs)?;
                let logits = out.remove("logits").ok_or_else(|| Error::Model("decoder step produced no logits".into()))?;
                let (shape, data) = logits.try_extract_tensor::<f32>()?;
                if shape.len() != 2 || shape[0] as usize != input_ids.len() {
                    return Err(Error::Model(format!("unexpected logits shape {shape:?}")));
                }
                let greedy = greedy_tokens(data, shape[1] as usize);
                for (k, name) in self.present_names.iter().enumerate() {
                    cache[past_start + k].1 =
                        out.remove(name.as_str()).ok_or_else(|| Error::Model(format!("decoder step output {name} missing")))?;
                }
                greedy
            };
            for (row, &token) in next.iter().enumerate() {
                let r = active[row];
                if finished[r] {
                    continue;
                }
                if self.eos_id == Some(token) {
                    finished[r] = true;
                    continue;
                }
                g.ids[r].push(token);
                g.scores[r].push(confidence[row]);
                if let Some(start) = repeated_token_suffix_start(&g.ids[r]) {
                    g.ids[r].truncate(start);
                    g.scores[r].truncate(start);
                    g.repeated[r] = true;
                    finished[r] = true;
                }
            }
            if finished.iter().all(|&f| f) {
                break;
            }
            let keep: Vec<usize> = (0..active.len()).filter(|&row| !finished[active[row]]).collect();
            if keep.len() < active.len() {
                for entry in cache.iter_mut() {
                    entry.1 = select_rows(&entry.1, &keep)?;
                }
                active = keep.iter().map(|&row| active[row]).collect();
                input_ids = keep.iter().map(|&row| next[row]).collect();
                continue;
            }
            input_ids = next;
        }
        Ok(g)
    }
}

/// Lets the line-splitting code (spec 7.5) drive this recogniser.
impl crate::formula_lines::FormulaRecognizer for FormulaRecognizer {
    fn recognize_image(&mut self, image: ArrayView3<u8>) -> Result<crate::formula_lines::RecResult> {
        let r = self.recognize_one(image)?;
        Ok((r.text, r.score))
    }

    fn recognize_images(&mut self, images: &[ArrayView3<u8>]) -> Result<Vec<crate::formula_lines::RecResult>> {
        Ok(self.recognize_views(images)?.into_iter().map(|r| (r.text, r.score)).collect())
    }
}

struct Generated {
    ids: Vec<Vec<i64>>,
    scores: Vec<Vec<f32>>,
    repeated: Vec<bool>,
}

/// `value[rows]` along the batch axis of a float32 tensor.
fn select_rows(value: &DynValue, rows: &[usize]) -> Result<DynValue> {
    let (shape, data) = value.try_extract_tensor::<f32>()?;
    let mut dims: Vec<usize> = shape.iter().map(|&d| d as usize).collect();
    let row_len: usize = dims[1..].iter().product();
    let mut out = Vec::with_capacity(rows.len() * row_len);
    for &r in rows {
        out.extend_from_slice(&data[r * row_len..(r + 1) * row_len]);
    }
    dims[0] = rows.len();
    Ok(Tensor::from_array((dims, out))?.into_dyn())
}

/// `_load_generation_ids`: `generation_config.json`, then `config.json` (top level, with
/// `decoder.*` overriding), stopping once both ids are known. The tokenizer fallback upstream has
/// (`bos_token_id`/`eos_token_id`) is the `<s>`/`</s>` ids 1/2 for this tokenizer.
pub fn load_generation_ids(model_dir: &Path) -> Result<(i64, Option<i64>)> {
    let mut start: Option<i64> = None;
    let mut eos: Option<i64> = None;
    for file in ["generation_config.json", "config.json"] {
        let Ok(bytes) = std::fs::read(model_dir.join(file)) else { continue };
        let Ok(v) = parse_json(&bytes, file) else { continue };
        // `data.get(key, previous)`: a JSON null overrides with None, as in Python.
        let take = |v: &Value, key: &str, prev: Option<i64>| match v.get(key) {
            Some(x) => x.as_i64(),
            None => prev,
        };
        start = take(&v, "decoder_start_token_id", start);
        eos = take(&v, "eos_token_id", eos);
        if let Some(dec) = v.get("decoder").filter(|d| d.is_object()) {
            start = take(dec, "decoder_start_token_id", start);
            eos = take(dec, "eos_token_id", eos);
        }
        if start.is_some() && eos.is_some() {
            break;
        }
    }
    Ok((start.unwrap_or(1), Some(eos.unwrap_or(2))))
}

/// `pixel_values` for one chunk: `prepare_formula_image` on each image, then
/// `ViTImageProcessor.preprocess`. Images are H x W x C uint8 with C = 1 or 3 (upstream's
/// `load_image_rgb` array forms).
///
/// transformers infers the channel layout once, from the first image: a first image whose
/// height is 1 or 3 is taken as channels-first. Upstream then reads every image of the chunk as
/// C x H x W. With height 3 that transposes the pixels (row i becomes channel i); any other height
/// makes upstream raise, and so does this function.
pub fn pixel_values(images: &[ArrayView3<u8>], cfg: &ImageProcessorConfig) -> Result<Array4<f32>> {
    let (out_h, out_w) = (cfg.height, cfg.width);
    let mut pixels = Array4::<f32>::zeros((images.len(), 3, out_h, out_w));
    let mut channels_first = false;
    for (i, image) in images.iter().enumerate() {
        let mut rgb = crate::image_io::load_image_rgb_array(image.view().into_dyn())?;
        crate::polarity::normalize_formula_polarity_inplace(&mut rgb);
        if i == 0 {
            channels_first = matches!(rgb.shape()[0], 1 | 3);
        }
        let hwc = if channels_first {
            if rgb.shape()[0] != 3 {
                return Err(Error::InvalidInput(format!(
                    "formula image {}x{} is read as channels-first by the image processor and cannot be normalised",
                    rgb.shape()[1],
                    rgb.shape()[0]
                )));
            }
            // C x H x W -> H x W x C: pixel (y, x) channel c = input row c, column y, channel x.
            rgb.permuted_axes([1, 2, 0]).as_standard_layout().into_owned()
        } else {
            rgb
        };
        let resized = crate::resize::pil_resize_bicubic(hwc.view(), out_w, out_h)?;
        let mut dst = pixels.index_axis_mut(Axis(0), i);
        for c in 0..3 {
            let (mean, std) = (cfg.mean[c], cfg.std[c]);
            for y in 0..out_h {
                for x in 0..out_w {
                    // `rescale`: float64 multiply, cast to float32; `normalize`: float32.
                    let v = (f64::from(resized[[y, x, c]]) * cfg.rescale_factor) as f32;
                    dst[[c, y, x]] = (v - mean) / std;
                }
            }
        }
    }
    Ok(pixels)
}

/// `_greedy_tokens(logits)`: per row the first maximal logit and its softmax probability
/// `1 / sum(exp(logits - logits[tok]))`, in float32 with numpy's pairwise summation.
///
/// The `exp` is [`numpy_exp_f32`], numpy's x86 SIMD routine, which is not correctly rounded;
/// libm or float64 `exp` differ from it in about a third of all terms.
pub fn greedy_tokens(logits: &[f32], vocab: usize) -> (Vec<i64>, Vec<f32>) {
    let rows = if vocab == 0 { 0 } else { logits.len() / vocab };
    let mut tokens = Vec::with_capacity(rows);
    let mut conf = Vec::with_capacity(rows);
    let mut terms = vec![0f32; vocab];
    for row in logits.chunks_exact(vocab) {
        let tok = argmax_first(row);
        let m = row[tok];
        for (t, &l) in terms.iter_mut().zip(row) {
            *t = numpy_exp_f32(l - m);
        }
        conf.push(1.0 / pairwise_sum_f32(&terms));
        tokens.push(tok as i64);
    }
    (tokens, conf)
}

/// `np.argmax` on float32: the first maximum; a NaN counts as the maximum.
fn argmax_first(row: &[f32]) -> usize {
    let mut best = 0;
    for (i, &v) in row.iter().enumerate() {
        if v.is_nan() {
            return i;
        }
        if v > row[best] {
            best = i;
        }
    }
    best
}

/// numpy's `pairwise_sum` for float32 (`loops_utils.h.src`): eight accumulators over blocks of
/// up to 128 elements, halves split at multiples of 8 above that.
pub fn pairwise_sum_f32(a: &[f32]) -> f32 {
    let n = a.len();
    if n < 8 {
        let mut res = -0.0f32;
        for &v in a {
            res += v;
        }
        res
    } else if n <= 128 {
        let mut r = [0f32; 8];
        r.copy_from_slice(&a[..8]);
        let mut i = 8;
        while i < n - (n % 8) {
            for j in 0..8 {
                r[j] += a[i + j];
            }
            i += 8;
        }
        let mut res = ((r[0] + r[1]) + (r[2] + r[3])) + ((r[4] + r[5]) + (r[6] + r[7]));
        while i < n {
            res += a[i];
            i += 1;
        }
        res
    } else {
        let mut n2 = n / 2;
        n2 -= n2 % 8;
        pairwise_sum_f32(&a[..n2]) + pairwise_sum_f32(&a[n2..])
    }
}

/// numpy 2.x float32 `exp` on x86 with AVX2/FMA3 or AVX512F (`simd_exp_f32` in
/// `loops_exponent_log.dispatch.c.src`): Cody-Waite range reduction with fused multiply-adds, a
/// 5th/2nd-order rational approximation, and the exponent added to the result's bits (with a
/// division for subnormal results). Verified bit for bit against numpy 2.5 on 4M inputs.
/// numpy builds without those instruction sets (and ARM builds) use libm `expf` instead, so on
/// such machines upstream's confidences differ from this in the last bit.
pub fn numpy_exp_f32(x: f32) -> f32 {
    const XMAX: f32 = 88.72283935546875;
    const XMIN: f32 = -103.97208404541015625;
    const LN2_HIGH: f32 = -6.93145752e-1;
    const LN2_LOW: f32 = -1.42860677e-6;
    const P: [f32; 6] = [
        9.999999999980870924916e-01,
        7.257664613233124478488e-01,
        2.473615434895520810817e-01,
        5.114512081637298353406e-02,
        6.757896990527504603057e-03,
        5.082762527590693718096e-04,
    ];
    const Q: [f32; 3] = [1.0, -2.742335390411667452936e-01, 2.159509375685829852307e-02];
    // 0x1.8p23: adding and subtracting it rounds to the nearest integer.
    const RINT_MAGIC: f32 = 12582912.0;
    if x.is_nan() {
        return x;
    }
    if x >= XMAX {
        return f32::INFINITY;
    }
    if x <= XMIN {
        return 0.0;
    }
    let quadrant = (x * std::f32::consts::LOG2_E + RINT_MAGIC) - RINT_MAGIC;
    let r = quadrant.mul_add(LN2_LOW, quadrant.mul_add(LN2_HIGH, x));
    let num = P[5].mul_add(r, P[4]).mul_add(r, P[3]).mul_add(r, P[2]).mul_add(r, P[1]).mul_add(r, P[0]);
    let den = Q[2].mul_add(r, Q[1]).mul_add(r, Q[0]);
    let poly = num / den;
    let add_exponent = |p: f32, e: i32| f32::from_bits((p.to_bits() as i32).wrapping_add(e << 23) as u32);
    if quadrant <= -125.0 {
        // Scale to 2^-125 through the exponent bits, then divide by the remaining power of two
        // so the subnormal result is rounded once.
        let rest = -(quadrant + 125.0) as i32;
        return add_exponent(poly, -125) / ((1i32 << rest) as f32);
    }
    add_exponent(poly, quadrant as i32)
}

/// `_repeated_token_suffix_start(ids)`: once 64 tokens exist, a suffix made of one pattern of
/// period 1-4 repeated at least 8 times and covering at least 32 tokens is cut back to one copy
/// of the pattern; returns the cut position.
pub fn repeated_token_suffix_start(ids: &[i64]) -> Option<usize> {
    const MIN_GENERATED: usize = 64;
    const MIN_REPEATED: usize = 32;
    const MAX_PERIOD: usize = 4;
    const MIN_REPETITIONS: usize = 8;
    let n = ids.len();
    if n < MIN_GENERATED {
        return None;
    }
    for period in 1..=MAX_PERIOD {
        let pattern = &ids[n - period..];
        let mut start = n - period;
        let mut reps = 1;
        while start >= period && &ids[start - period..start] == pattern {
            start -= period;
            reps += 1;
        }
        if reps < MIN_REPETITIONS || reps * period < MIN_REPEATED {
            continue;
        }
        return Some(start + period);
    }
    None
}
