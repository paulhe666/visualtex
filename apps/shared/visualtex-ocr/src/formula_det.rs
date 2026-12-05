//! Formula detection (spec section 3, upstream `adapters/formula_detector.py`): the YOLO11
//! `mathcraft-mfd.onnx` detector with upstream's letterbox, decoding and NMS.
//!
//! What upstream does, and what this module reproduces bit for bit on the CPU:
//! - letterbox to 768x768 on grey 114: `scale = min(768/W, 768/H)` in double, sizes and padding
//!   with Python's half-to-even `round` (the padding as `round(pad - 0.1)`), OpenCV INTER_LINEAR
//!   (`resize::cv_resize_linear`);
//! - input `canvas.astype(float32) / 255.0` in RGB, NCHW, no mean/std;
//! - decoding in float32 numpy arithmetic: argmax class (first on ties), score >= 0.25, xywh to
//!   xyxy, `(x - pad) / scale` with both scalars cast to float32 (NEP 50 weak scalars), clip to
//!   `[0, W]` / `[0, H]`;
//! - class-agnostic NMS that keeps `IoU <= 0.45`, visiting boxes in `scores.argsort()[::-1]` order.
//!   Equal scores keep their detection order (a stable sort).
//!
//! Upstream applies no other post-processing in the detector (no merging, padding or minimum
//! size). In the mixed profile the caller first normalises the page with
//! `polarity::normalize_formula_polarity(load_image_rgb(..))` and afterwards drops boxes that fail
//! `is_informative_ocr_box(rgb, box, 4, 4, 24, 252, 3)` (spec 4.4, `layout` module).

use std::path::{Path, PathBuf};

use ndarray::{Array3, ArrayView3, Axis};
use ort::session::Session;
use ort::value::Tensor;

use crate::resize::cv_resize_linear;
use crate::runtime::{self, Device};
use crate::{Error, Result};

/// Letterbox side length (`input_size=768`).
pub const INPUT_SIZE: usize = 768;
/// Grey used for the letterbox padding.
pub const PAD_VALUE: u8 = 114;
/// `confidence_threshold` default.
pub const CONFIDENCE_THRESHOLD: f64 = 0.25;
/// `iou_threshold` default.
pub const IOU_THRESHOLD: f64 = 0.45;

/// Detector class. Upstream labels are the strings `"embedding"` (inline) and `"isolated"`
/// (display); a class id outside the label table becomes its decimal string upstream, kept here
/// as `Other` although the shipped model has exactly two classes.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum FormulaKind {
    Embedding,
    Isolated,
    Other(usize),
}

impl FormulaKind {
    fn from_class(id: usize) -> Self {
        match id {
            0 => FormulaKind::Embedding,
            1 => FormulaKind::Isolated,
            n => FormulaKind::Other(n),
        }
    }

    /// The upstream label string.
    pub fn label(&self) -> String {
        match self {
            FormulaKind::Embedding => "embedding".to_string(),
            FormulaKind::Isolated => "isolated".to_string(),
            FormulaKind::Other(n) => n.to_string(),
        }
    }
}

/// One detection, as upstream's `FormulaBox`.
///
/// `box_` is `((x1,y1),(x2,y1),(x2,y2),(x1,y2))` in original-image pixels. Upstream computes the
/// corners in float32 and hands them on as Python floats (`tolist()`), so every value here is a
/// float32 widened to f64, and `score` likewise (`float(scores[i])`).
#[derive(Clone, Debug, PartialEq)]
pub struct FormulaBox {
    pub box_: [[f64; 2]; 4],
    pub score: f64,
    pub kind: FormulaKind,
}

impl FormulaBox {
    /// `(x1, y1, x2, y2)`.
    pub fn xyxy(&self) -> [f64; 4] {
        [self.box_[0][0], self.box_[0][1], self.box_[2][0], self.box_[2][1]]
    }
}

/// `_letterbox` output: the 768x768x3 canvas, the scale and the integer padding offsets.
#[derive(Clone, Debug)]
pub struct Letterbox {
    pub canvas: Array3<u8>,
    pub scale: f64,
    pub left: usize,
    pub top: usize,
    pub new_w: usize,
    pub new_h: usize,
}

/// Python 3 `round(x)` on a float: half to even.
fn py_round(x: f64) -> f64 {
    x.round_ties_even()
}

/// `_letterbox(image, target_size)`.
pub fn letterbox(rgb: ArrayView3<u8>, target: usize) -> Result<Letterbox> {
    let (height, width, channels) = rgb.dim();
    if width == 0 || height == 0 {
        // `target / width` raises ZeroDivisionError upstream.
        return Err(Error::InvalidInput(format!("formula detection on an empty {width}x{height} image")));
    }
    if channels != 3 {
        return Err(Error::InvalidInput(format!("formula detection needs 3 channels, got {channels}")));
    }
    let t = target as f64;
    let scale = (t / width as f64).min(t / height as f64);
    let new_w = py_round(width as f64 * scale);
    let new_h = py_round(height as f64 * scale);
    // A side that rounds to 0 (e.g. 1x2000) makes cv2.resize raise; cv_resize_linear errors too.
    let (new_w, new_h) = (new_w as usize, new_h as usize);
    let resized = cv_resize_linear(rgb, new_w, new_h)?;
    let pad_x = (t - new_w as f64) / 2.0;
    let pad_y = (t - new_h as f64) / 2.0;
    // `round(pad - 0.1)`: a .5 padding goes to the top/left side's smaller value.
    let left = py_round(pad_x - 0.1) as usize;
    let top = py_round(pad_y - 0.1) as usize;
    let mut canvas = Array3::<u8>::from_elem((target, target, 3), PAD_VALUE);
    canvas.slice_mut(ndarray::s![top..top + new_h, left..left + new_w, ..]).assign(&resized);
    Ok(Letterbox { canvas, scale, left, top, new_w, new_h })
}

/// `canvas.astype(float32).transpose(2, 0, 1)[None] / 255.0`, flattened NCHW. The division is a
/// float32 division (NEP 50).
pub fn input_tensor(canvas: ArrayView3<u8>) -> Vec<f32> {
    let (h, w, c) = canvas.dim();
    let mut data = Vec::with_capacity(c * h * w);
    for ch in 0..c {
        for v in canvas.index_axis(Axis(2), ch).iter() {
            data.push(*v as f32 / 255.0f32);
        }
    }
    data
}

/// numpy `argmax` over a row: the first maximum, and the first NaN if there is one.
fn argmax(values: impl Iterator<Item = f32>) -> (usize, f32) {
    let mut best = (0usize, f32::NAN);
    for (i, v) in values.enumerate() {
        if v.is_nan() {
            return (i, v);
        }
        if i == 0 || v > best.1 {
            best = (i, v);
        }
    }
    best
}

/// `np.clip(x, lo, hi)` for float32: NaN propagates and an in-range value (including -0.0) is
/// returned as is.
fn np_clip(x: f32, lo: f32, hi: f32) -> f32 {
    if x.is_nan() {
        x
    } else if x < lo {
        lo
    } else if x > hi {
        hi
    } else {
        x
    }
}

/// `np.maximum(0.0, x)`: NaN propagates.
fn np_max0(x: f32) -> f32 {
    if x.is_nan() || x > 0.0 {
        x
    } else {
        0.0
    }
}

/// `np.maximum(a, b)` / `np.minimum(a, b)` for float32 with NaN propagation.
fn np_maximum(a: f32, b: f32) -> f32 {
    if a.is_nan() || a >= b {
        a
    } else {
        b
    }
}
fn np_minimum(a: f32, b: f32) -> f32 {
    if a.is_nan() || a <= b {
        a
    } else {
        b
    }
}

/// `_nms_xyxy(boxes, scores, iou_threshold)`: indices kept, in visiting order.
pub fn nms_xyxy(boxes: &[[f32; 4]], scores: &[f32], iou_threshold: f64) -> Vec<usize> {
    if boxes.is_empty() {
        return Vec::new();
    }
    // The Python float threshold meets float32 IoUs, so numpy compares against float32(thr).
    let thr = iou_threshold as f32;
    let areas: Vec<f32> = boxes.iter().map(|b| np_max0(b[2] - b[0]) * np_max0(b[3] - b[1])).collect();
    let mut order: Vec<usize> = crate::text_det::argsort(scores);
    order.reverse();
    let mut keep = Vec::new();
    while !order.is_empty() {
        let current = order[0];
        keep.push(current);
        if order.len() == 1 {
            break;
        }
        let c = boxes[current];
        order = order[1..]
            .iter()
            .copied()
            .filter(|&r| {
                let b = boxes[r];
                let xx1 = np_maximum(c[0], b[0]);
                let yy1 = np_maximum(c[1], b[1]);
                let xx2 = np_minimum(c[2], b[2]);
                let yy2 = np_minimum(c[3], b[3]);
                let inter = np_max0(xx2 - xx1) * np_max0(yy2 - yy1);
                let union = areas[current] + areas[r] - inter;
                // np.divide(..., out=zeros, where=union > 0)
                let iou = if union > 0.0 { inter / union } else { 0.0 };
                iou <= thr
            })
            .collect();
    }
    keep
}

/// Decoding of the raw `output0` (`[1, C, N]`, row-major) after the session run: everything in
/// `detect_formula_boxes` from `preds = output[0].T` to the returned tuple. `width`/`height` are the
/// original image size; `scale`, `left`, `top` come from the letterbox.
#[allow(clippy::too_many_arguments)]
pub fn decode_output(
    output: &[f32],
    channels: usize,
    anchors: usize,
    width: usize,
    height: usize,
    scale: f64,
    left: usize,
    top: usize,
    confidence_threshold: f64,
    iou_threshold: f64,
) -> Vec<FormulaBox> {
    if channels * anchors == 0 || channels < 6 {
        return Vec::new();
    }
    let at = |row: usize, i: usize| output[row * anchors + i];
    let conf = confidence_threshold as f32;
    let (pad_x, pad_y, scale32) = (left as f32, top as f32, scale as f32);
    let (w_lim, h_lim) = (width as f32, height as f32);
    let mut boxes = Vec::new();
    let mut scores = Vec::new();
    let mut classes = Vec::new();
    for i in 0..anchors {
        let (class_id, score) = argmax((4..channels).map(|r| at(r, i)));
        // NaN >= thr is false, as in numpy.
        if !(score >= conf) {
            continue;
        }
        let (x, y, w, h) = (at(0, i), at(1, i), at(2, i), at(3, i));
        let xyxy = [x - w / 2.0, y - h / 2.0, x + w / 2.0, y + h / 2.0];
        let bx = [
            np_clip((xyxy[0] - pad_x) / scale32, 0.0, w_lim),
            np_clip((xyxy[1] - pad_y) / scale32, 0.0, h_lim),
            np_clip((xyxy[2] - pad_x) / scale32, 0.0, w_lim),
            np_clip((xyxy[3] - pad_y) / scale32, 0.0, h_lim),
        ];
        boxes.push(bx);
        scores.push(score);
        classes.push(class_id);
    }
    nms_xyxy(&boxes, &scores, iou_threshold)
        .into_iter()
        .map(|k| {
            let [x1, y1, x2, y2] = boxes[k].map(f64::from);
            FormulaBox {
                box_: [[x1, y1], [x2, y1], [x2, y2], [x1, y2]],
                score: scores[k] as f64,
                kind: FormulaKind::from_class(classes[k]),
            }
        })
        .collect()
}

/// Share of a box's area inside a larger box above which it is a piece of that box.
const CONTAINED: f64 = 0.8;

/// VisualTeX: a box lying mostly inside a larger box is a piece of the same formula (NMS keeps it,
/// its IoU with the larger box being small); the piece goes and the larger box grows to cover it.
pub fn merge_contained(boxes: Vec<FormulaBox>) -> Vec<FormulaBox> {
    let rects: Vec<[f64; 4]> = boxes.iter().map(|f| f.xyxy()).collect();
    let area = |r: &[f64; 4]| (r[2] - r[0]).max(0.0) * (r[3] - r[1]).max(0.0);
    let inside = |a: &[f64; 4], b: &[f64; 4]| {
        let inter = (a[2].min(b[2]) - a[0].max(b[0])).max(0.0) * (a[3].min(b[3]) - a[1].max(b[1])).max(0.0);
        area(b) > area(a) && inter >= CONTAINED * area(a)
    };
    let pieces: Vec<bool> = rects.iter().map(|a| rects.iter().any(|b| inside(a, b))).collect();
    let mut kept = Vec::new();
    for (i, mut f) in boxes.into_iter().enumerate() {
        if pieces[i] {
            continue;
        }
        let mut r = rects[i];
        for p in rects.iter().filter(|p| inside(p, &rects[i])) {
            r = [r[0].min(p[0]), r[1].min(p[1]), r[2].max(p[2]), r[3].max(p[3])];
        }
        f.box_ = [[r[0], r[1]], [r[2], r[1]], [r[2], r[3]], [r[0], r[3]]];
        kept.push(f);
    }
    kept
}

/// `sorted(root.glob("*mfd*.onnx"))[0]`. pathlib's glob also matches dot files, and on Windows it
/// matches case-insensitively.
pub fn find_model(model_dir: &Path) -> Result<PathBuf> {
    let mut candidates: Vec<PathBuf> = std::fs::read_dir(model_dir)
        .map_err(|e| Error::Model(format!("no mfd onnx file found under {}: {e}", model_dir.display())))?
        .filter_map(|entry| entry.ok())
        .filter(|entry| {
            let name = entry.file_name().to_string_lossy().into_owned();
            let name = if cfg!(windows) { name.to_lowercase() } else { name };
            name.strip_suffix(".onnx").is_some_and(|stem| stem.contains("mfd"))
        })
        .map(|entry| entry.path())
        .collect();
    candidates.sort_by(|a, b| a.as_os_str().cmp(b.as_os_str()));
    candidates
        .into_iter()
        .next()
        .ok_or_else(|| Error::Model(format!("no mfd onnx file found under {}", model_dir.display())))
}

/// The formula detector: one ONNX Runtime session plus upstream's thresholds.
pub struct FormulaDetector {
    session: Session,
    input_name: String,
    pub confidence_threshold: f64,
    pub iou_threshold: f64,
    pub input_size: usize,
}

impl FormulaDetector {
    /// Loads the first `*mfd*.onnx` under `model_dir` (the `mathcraft-formula-det-*` directory).
    pub fn new(model_dir: &Path, device: Device) -> Result<Self> {
        Self::from_file(&find_model(model_dir)?, device)
    }

    pub fn from_file(path: &Path, device: Device) -> Result<Self> {
        let session = runtime::session(path, device)?;
        let input_name = session
            .inputs()
            .first()
            .map(|i| i.name().to_string())
            .ok_or_else(|| Error::Model(format!("{} has no inputs", path.display())))?;
        Ok(FormulaDetector {
            session,
            input_name,
            confidence_threshold: CONFIDENCE_THRESHOLD,
            iou_threshold: IOU_THRESHOLD,
            input_size: INPUT_SIZE,
        })
    }

    /// Runs the model on a letterboxed canvas and returns the raw first output with its shape.
    pub fn run_raw(&mut self, canvas: ArrayView3<u8>) -> Result<(Vec<i64>, Vec<f32>)> {
        let (h, w, _) = canvas.dim();
        let input = Tensor::from_array(([1usize, 3, h, w], input_tensor(canvas)))?;
        let outputs = self.session.run(ort::inputs![self.input_name.as_str() => input])?;
        let (shape, data) = outputs[0].try_extract_tensor::<f32>()?;
        Ok((shape.iter().copied().collect(), data.to_vec()))
    }

    /// `detect_formula_boxes(image_rgb, ...)`: boxes in NMS keep order (descending score).
    /// `rgb` is the page as upstream passes it (in the mixed profile: polarity-normalised RGB).
    pub fn detect(&mut self, rgb: &Array3<u8>) -> Result<Vec<FormulaBox>> {
        let lb = letterbox(rgb.view(), self.input_size)?;
        let (shape, data) = self.run_raw(lb.canvas.view())?;
        // `output[0].T` assumes [batch, C, N]; anything else is a broken model.
        if shape.len() != 3 || shape[0] < 1 {
            return Err(Error::Model(format!("formula detector output has shape {shape:?}")));
        }
        let (channels, anchors) = (shape[1] as usize, shape[2] as usize);
        let (height, width, _) = rgb.dim();
        Ok(decode_output(
            &data[..channels * anchors],
            channels,
            anchors,
            width,
            height,
            lb.scale,
            lb.left,
            lb.top,
            self.confidence_threshold,
            self.iou_threshold,
        ))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn fbox(x1: f64, y1: f64, x2: f64, y2: f64, score: f64) -> FormulaBox {
        FormulaBox { box_: [[x1, y1], [x2, y1], [x2, y2], [x1, y2]], score, kind: FormulaKind::Embedding }
    }

    #[test]
    fn a_piece_inside_a_larger_box_merges_into_it() {
        // "T = T_c, h = 0" and the "h = 0" box NMS kept inside it, slightly wider, beside a separate box
        let kept = merge_contained(vec![fbox(571.0, 11.0, 675.0, 57.0, 0.90), fbox(1151.0, 10.0, 1414.0, 57.0, 0.77), fbox(1312.9, 12.9, 1414.6, 55.0, 0.38)]);
        assert_eq!(kept.iter().map(|f| f.score).collect::<Vec<_>>(), vec![0.90, 0.77]);
        assert_eq!(kept[1].xyxy(), [1151.0, 10.0, 1414.6, 57.0]);
    }
}
