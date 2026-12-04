//! Text recognition (spec section 5): MathCraft's `recognize_pp_text_lines`, i.e. a rapidocr 3.5.0
//! `TextRecognizer` (PP-OCRv5 mobile CTC model, `rec_img_shape [3, 48, 320]`, keys from
//! `ppocrv5_keys.txt`) around MathCraft's own session.
//!
//! Steps, all as rapidocr runs them:
//! - crops come from `get_rotate_crop_image` (stage A's bit-exact port), rotated 90 degrees
//!   counter-clockwise when at least 1.5x taller than wide ([`crop_text_box`]);
//! - the crops sorted by width/height ratio (stable),
//!   then consecutive chunks of the batch size in that order;
//! - per chunk `max_wh_ratio = max(320/48, ratios)`, width `int(48 * max_wh_ratio)`; each crop is
//!   resized to height 48 and `min(width, ceil(48 * ratio))` with OpenCV INTER_LINEAR,
//!   normalised in float32 to `(x/255 - 0.5)/0.5` and zero-padded on the right;
//! - greedy CTC decoding with rapidocr's rounding of the confidence.

use std::path::{Path, PathBuf};

use ndarray::{Array3, ArrayView3};
use ort::session::Session;
use ort::value::Tensor;

use crate::resize::{cv_resize_linear, get_rotate_crop_image};
use crate::runtime::{self, Device};
use crate::text_det::{argsort, find_onnx, numpy_pairwise_sum};
use crate::{Error, Result};

pub const REC_IMG_H: usize = 48;
pub const REC_IMG_W: usize = 320;
pub const KEYS_FILE: &str = "ppocrv5_keys.txt";

// ---------------------------------------------------------------------------------------------
// Keys
// ---------------------------------------------------------------------------------------------

/// The CTC character list: `["blank"] + keys + [" "]`. rapidocr reads the file in binary mode,
/// splits it with `readlines()` (on `\n`) and strips only CR/LF from each line, so a key that is a
/// literal space stays a space.
pub fn parse_keys(bytes: &[u8]) -> Result<Vec<String>> {
    let text = std::str::from_utf8(bytes).map_err(|e| Error::Model(format!("keys file is not UTF-8: {e}")))?;
    let mut chars = vec!["blank".to_string()];
    let mut rest = text;
    while !rest.is_empty() {
        let (line, tail) = match rest.find('\n') {
            Some(i) => (&rest[..=i], &rest[i + 1..]),
            None => (rest, ""),
        };
        chars.push(line.trim_matches('\n').trim_matches(['\r', '\n']).to_string());
        rest = tail;
    }
    chars.push(" ".to_string());
    Ok(chars)
}

pub fn load_keys(path: &Path) -> Result<Vec<String>> {
    parse_keys(&std::fs::read(path)?)
}

// ---------------------------------------------------------------------------------------------
// Crops and batches
// ---------------------------------------------------------------------------------------------

/// `get_rotate_crop_image(page_bgr, box_to_points(box))`: `box_to_points` is
/// `np.asarray(box, dtype=float32)`, so the float coordinates are rounded to float32 first.
pub fn crop_text_box(page_bgr: ArrayView3<u8>, bx: &[[f64; 2]; 4]) -> Result<Array3<u8>> {
    get_rotate_crop_image(page_bgr, bx.map(|p| [p[0] as f32, p[1] as f32]))
}

/// One model call: crop indices in batch order, the padded width and the `[n, 3, 48, width]`
/// input tensor.
#[derive(Clone, Debug)]
pub struct RecBatch {
    pub indices: Vec<usize>,
    pub max_wh_ratio: f64,
    pub width: usize,
    pub data: Vec<f32>,
}

/// `resize_norm_img(img, max_wh_ratio)`: `[3, 48, int(48 * max_wh_ratio)]` float32.
pub fn resize_norm_img(crop: ArrayView3<u8>, max_wh_ratio: f64) -> Result<(Vec<f32>, usize)> {
    let (h, w, c) = crop.dim();
    if c != 3 {
        return Err(Error::InvalidInput(format!("text recognition needs 3-channel crops, got {c}")));
    }
    let img_h = REC_IMG_H;
    let img_w = (img_h as f64 * max_wh_ratio) as usize;
    let ratio = w as f64 / h as f64;
    let target = (img_h as f64 * ratio).ceil();
    let resized_w = if target > img_w as f64 { img_w } else { target as usize };
    let resized = cv_resize_linear(crop, resized_w, img_h)?;
    let mut out = vec![0f32; 3 * img_h * img_w];
    for y in 0..img_h {
        for x in 0..resized_w {
            for k in 0..3 {
                // float32 throughout: astype(float32) / 255, -= 0.5, /= 0.5.
                let v = resized[[y, x, k]] as f32 / 255.0f32;
                out[k * img_h * img_w + y * img_w + x] = (v - 0.5f32) / 0.5f32;
            }
        }
    }
    Ok((out, img_w))
}

/// rapidocr's batching: argsort of the width ratios, chunks of `batch_num`, one padded width per
/// chunk.
pub fn plan_batches(crops: &[Array3<u8>], batch_num: usize) -> Result<Vec<RecBatch>> {
    let batch_num = batch_num.max(1);
    let ratios: Vec<f64> = crops.iter().map(|c| c.dim().1 as f64 / c.dim().0 as f64).collect();
    let order = argsort(&ratios);
    let mut batches = Vec::new();
    for chunk in order.chunks(batch_num) {
        let mut max_wh_ratio = REC_IMG_W as f64 / REC_IMG_H as f64;
        for &i in chunk {
            max_wh_ratio = max_wh_ratio.max(ratios[i]);
        }
        let mut data = Vec::new();
        let mut width = 0;
        for &i in chunk {
            let (img, w) = resize_norm_img(crops[i].view(), max_wh_ratio)?;
            width = w;
            data.extend_from_slice(&img);
        }
        batches.push(RecBatch { indices: chunk.to_vec(), max_wh_ratio, width, data });
    }
    Ok(batches)
}

// ---------------------------------------------------------------------------------------------
// CTC decoding
// ---------------------------------------------------------------------------------------------

/// Python's `round(x, ndigits)` for a float: the correctly rounded decimal (ties to even on the
/// exact binary value), read back as the nearest double. Rust's fixed-precision formatting is
/// exact and rounds ties to even, so it gives the same digits.
pub fn python_round(x: f64, ndigits: usize) -> f64 {
    format!("{x:.ndigits$}").parse().unwrap_or(x)
}

/// `CTCLabelDecode.decode` for one row of `preds` (`t` steps x `c` classes): argmax (first index
/// on ties) and max per step, drop repeats, drop blank (0). The score is
/// `np.mean([round(p, 5) for p in probs]).round(5)` (0 when nothing is left), where numpy's
/// round is `rint(x * 1e5) / 1e5`.
pub fn ctc_decode_row(preds: &[f32], t: usize, c: usize, characters: &[String]) -> (String, f64) {
    let mut idx = Vec::with_capacity(t);
    let mut prob = Vec::with_capacity(t);
    for s in 0..t {
        let row = &preds[s * c..(s + 1) * c];
        let (mut best, mut best_v) = (0usize, row[0]);
        for (k, &v) in row.iter().enumerate().skip(1) {
            if v > best_v {
                best = k;
                best_v = v;
            }
        }
        idx.push(best);
        prob.push(best_v);
    }
    ctc_decode_argmax(&idx, &prob, characters)
}

/// The decode step on precomputed argmax indices and max probabilities.
pub fn ctc_decode_argmax(idx: &[usize], prob: &[f32], characters: &[String]) -> (String, f64) {
    let mut text = String::new();
    let mut conf = Vec::new();
    for s in 0..idx.len() {
        let keep = (s == 0 || idx[s] != idx[s - 1]) && idx[s] != 0;
        if keep {
            text.push_str(characters.get(idx[s]).map(String::as_str).unwrap_or(""));
            conf.push(prob[s] as f64);
        }
    }
    (text, ctc_score(&conf))
}

/// The score of a decoded text from its kept steps' probabilities: each rounded to 5 digits, their mean (0 for
/// none) rounded to 5 digits.
pub fn ctc_score(probabilities: &[f64]) -> f64 {
    let mut conf: Vec<f64> = probabilities.iter().map(|&p| python_round(p, 5)).collect();
    if conf.is_empty() {
        conf.push(0.0);
    }
    let mean = numpy_pairwise_sum(&conf) / conf.len() as f64;
    (mean * 100000.0).round_ties_even() / 100000.0
}

// ---------------------------------------------------------------------------------------------
// Model
// ---------------------------------------------------------------------------------------------

/// The PP-OCRv5 text recogniser.
pub struct TextRecognizer {
    session: Session,
    input_name: String,
    characters: Vec<String>,
    /// Upper bound for the batch size; the batch used is `min(len(crops), max(1, max_batch))`.
    pub max_batch: usize,
}

impl TextRecognizer {
    /// Loads the first `**/*rec*.onnx` and `ppocrv5_keys.txt` from `model_dir` (the
    /// `mathcraft-text-rec` directory). `max_batch` starts as [`crate::formula_rec::BATCH_SIZE`].
    pub fn new(model_dir: &Path, device: Device) -> Result<Self> {
        let keys = model_dir.join(KEYS_FILE);
        if !keys.is_file() {
            return Err(Error::Model(format!("missing PP-OCR vocabulary under {}", model_dir.display())));
        }
        Self::from_files(&find_onnx(model_dir, "rec")?, &keys, device)
    }

    pub fn from_files(model: &Path, keys: &Path, device: Device) -> Result<Self> {
        let session = runtime::session(model, device)?;
        let input_name = session
            .inputs()
            .first()
            .map(|i| i.name().to_string())
            .ok_or_else(|| Error::Model(format!("{} has no inputs", model.display())))?;
        Ok(TextRecognizer { session, input_name, characters: load_keys(keys)?, max_batch: crate::formula_rec::BATCH_SIZE })
    }

    pub fn characters(&self) -> &[String] {
        &self.characters
    }

    /// Runs one batch; returns `(steps, classes, probabilities)` for `[n, steps, classes]`.
    pub fn run_batch(&mut self, batch: &RecBatch) -> Result<(usize, usize, Vec<f32>)> {
        let n = batch.indices.len();
        let tensor = Tensor::from_array(([n, 3, REC_IMG_H, batch.width], batch.data.clone()))?;
        let outputs = self.session.run(ort::inputs![self.input_name.as_str() => tensor])?;
        let (shape, data) = outputs[0].try_extract_tensor::<f32>()?;
        if shape.len() != 3 || shape[0] as usize != n {
            return Err(Error::Model(format!("text recogniser output has shape {shape:?}")));
        }
        Ok((shape[1] as usize, shape[2] as usize, data.to_vec()))
    }

    /// `recognize_pp_text_lines(crops, ..., rec_batch_num=self.max_batch)`: `(text, score)` per
    /// crop in input order. Texts are not stripped and nothing is filtered here; the runtime
    /// strips them and drops empty texts and scores below 0.45.
    pub fn recognize(&mut self, crops: &[Array3<u8>]) -> Result<Vec<(String, f64)>> {
        if crops.is_empty() {
            return Ok(Vec::new());
        }
        let batch_num = crops.len().min(self.max_batch.max(1));
        let mut results = vec![(String::new(), 0.0); crops.len()];
        for batch in plan_batches(crops, batch_num)? {
            let (t, c, data) = self.run_batch(&batch)?;
            for (row, &i) in batch.indices.iter().enumerate() {
                results[i] = ctc_decode_row(&data[row * t * c..(row + 1) * t * c], t, c, &self.characters);
            }
        }
        Ok(results)
    }

    /// VisualTeX: like [`TextRecognizer::recognize`], but every kept CTC step as a character with
    /// its centre x in crop pixels (the step's column mapped back through the resize, as rapidocr's
    /// word boxes do) and its probability.
    pub fn recognize_chars(&mut self, crops: &[Array3<u8>]) -> Result<Vec<Vec<RecChar>>> {
        if crops.is_empty() {
            return Ok(Vec::new());
        }
        let batch_num = crops.len().min(self.max_batch.max(1));
        let mut results = vec![Vec::new(); crops.len()];
        for batch in plan_batches(crops, batch_num)? {
            let (t, c, data) = self.run_batch(&batch)?;
            for (row, &i) in batch.indices.iter().enumerate() {
                let (h, w, _) = crops[i].dim();
                let resized_w = ((REC_IMG_H as f64 * w as f64 / h as f64).ceil() as usize).clamp(1, batch.width);
                let step_w = batch.width as f64 / t as f64 * (w as f64 / resized_w as f64);
                let preds = &data[row * t * c..(row + 1) * t * c];
                let mut prev = usize::MAX;
                for s in 0..t {
                    let r = &preds[s * c..(s + 1) * c];
                    let (mut best, mut best_v) = (0usize, r[0]);
                    for (k, &v) in r.iter().enumerate().skip(1) {
                        if v > best_v {
                            best = k;
                            best_v = v;
                        }
                    }
                    if best != 0 && best != prev {
                        if let Some(ch) = self.characters.get(best) {
                            results[i].push(RecChar { text: ch.clone(), x: (s as f64 + 0.5) * step_w, conf: best_v as f64 });
                        }
                    }
                    prev = best;
                }
            }
        }
        Ok(results)
    }
}

/// One recognised character with its centre x in the crop and its probability.
#[derive(Clone, Debug)]
pub struct RecChar {
    pub text: String,
    pub x: f64,
    pub conf: f64,
}

/// The recogniser model path upstream would load from `model_dir`.
pub fn find_model(model_dir: &Path) -> Result<PathBuf> {
    find_onnx(model_dir, "rec")
}
