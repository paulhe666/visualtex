//! Text detection (spec section 4.1, plus 4.4 `is_informative_ocr_box`): MathCraft's
//! `detect_text_boxes`, i.e. rapidocr 3.5.0 `DetPreProcess` + the PP-OCRv5 DB model +
//! `DBPostProcess(thresh=0.3, box_thresh=0.5, max_candidates=1000, unclip_ratio=1.6,
//! use_dilation=True)` with the default `score_mode="fast"`.
//!
//! The library calls under the post-processing are ported in submodules: `contours`
//! (`cv2.findContours`), `geometry` (`convexHull`, `minAreaRect`, `boxPoints`, `fillPoly`,
//! `cv2.mean`, shapely area/length, pyclipper offsetting).
//!
//! Boxes come out in OpenCV's contour order (reverse raster order of the contour starts);
//! MathCraft does not call rapidocr's `sorted_boxes`, so neither does this module.

mod contours;
mod geometry;

use std::path::{Path, PathBuf};

use ndarray::{Array2, ArrayView2, ArrayView3};
use ort::session::Session;
use ort::value::Tensor;

use crate::imgops::dilate_2x2;
use crate::resize::cv_resize_linear;
use crate::runtime::{self, Device};
use crate::{Error, Result};

pub use contours::find_contours_list_simple;
pub use geometry::{box_points, clipper_offset_round, convex_hull, fill_poly, masked_mean, min_area_rect, unclip_distance, Mask, RotatedRect};

/// The indices that sort `values` ascending; equal values keep their order.
pub fn argsort<T: PartialOrd>(values: &[T]) -> Vec<usize> {
    let mut order: Vec<usize> = (0..values.len()).collect();
    order.sort_by(|&a, &b| values[a].partial_cmp(&values[b]).unwrap_or(std::cmp::Ordering::Equal));
    order
}

/// `_limit_side_len`: images are only ever scaled down, to at most 960 on the long side.
pub const MAX_LIMIT_SIDE: usize = 960;
pub const THRESH: f32 = 0.3;
pub const BOX_THRESH: f64 = 0.5;
pub const MAX_CANDIDATES: usize = 1000;
pub const UNCLIP_RATIO: f64 = 1.6;
pub const MIN_SIZE: f64 = 3.0;

/// One detected text line: the quadrilateral as rapidocr returns it (float32 TL, TR, BR, BL with
/// integer values, clipped to the image) and the DB box score (`cv2.mean` of the probability map
/// inside the pre-unclip box).
#[derive(Clone, Debug, PartialEq)]
pub struct TextBox {
    pub points: [[f32; 2]; 4],
    pub score: f64,
}

// ---------------------------------------------------------------------------------------------
// Pre-processing
// ---------------------------------------------------------------------------------------------

/// The DB model input: `[1, 3, height, width]` float32, BGR, CHW.
#[derive(Clone, Debug)]
pub struct DbInput {
    pub data: Vec<f32>,
    pub height: usize,
    pub width: usize,
}

/// `DetPreProcess.resize` target size (height, width) for an `h` x `w` image with
/// `limit_type="max"` and `limit_side_len = min(max(h, w), 960)`. Either may be 0, in which case
/// upstream returns no boxes.
pub fn db_target_size(h: usize, w: usize) -> (usize, usize) {
    let limit = h.max(w).min(MAX_LIMIT_SIDE) as f64;
    let ratio = if h.max(w) as f64 > limit {
        if h > w {
            limit / h as f64
        } else {
            limit / w as f64
        }
    } else {
        1.0
    };
    // int(h * ratio) truncates, then int(round(v / 32) * 32) with Python's half-to-even round.
    let rh = (h as f64 * ratio) as i64;
    let rw = (w as f64 * ratio) as i64;
    let to32 = |v: i64| ((v as f64 / 32.0).round_ties_even() * 32.0) as i64;
    (to32(rh).max(0) as usize, to32(rw).max(0) as usize)
}

/// `DetPreProcess.__call__`: OpenCV INTER_LINEAR resize, then
/// `(img.astype(float32) * (1/255.0) - mean) / std` with mean = std = 0.5. The multiply is float32
/// (NEP 50 keeps the Python float weak); the mean/std arrays are float64, so the rest runs in
/// float64 and the final `astype(float32)` rounds once. `None` when a side rounds to 0.
pub fn preprocess(bgr: ArrayView3<u8>) -> Result<Option<DbInput>> {
    let (h, w, c) = bgr.dim();
    if c != 3 {
        return Err(Error::InvalidInput(format!("text detection needs a 3-channel image, got {c}")));
    }
    let (rh, rw) = db_target_size(h, w);
    if rh == 0 || rw == 0 {
        return Ok(None);
    }
    let resized = cv_resize_linear(bgr, rw, rh)?;
    let scale = (1.0f64 / 255.0) as f32;
    let mut data = vec![0f32; 3 * rh * rw];
    for y in 0..rh {
        for x in 0..rw {
            for k in 0..3 {
                let v = resized[[y, x, k]] as f32 * scale;
                data[k * rh * rw + y * rw + x] = ((v as f64 - 0.5) / 0.5) as f32;
            }
        }
    }
    Ok(Some(DbInput { data, height: rh, width: rw }))
}

// ---------------------------------------------------------------------------------------------
// Post-processing
// ---------------------------------------------------------------------------------------------

/// `cv2.dilate((pred > 0.3).astype(uint8), [[1,1],[1,1]])`. The comparison is float32 against
/// float32(0.3): NEP 50 casts the Python float to the array's dtype.
pub fn binarize(pred: ArrayView2<f32>) -> Array2<u8> {
    let seg = pred.mapv(|v| (v > THRESH) as u8);
    dilate_2x2(seg.view())
}

/// `get_mini_boxes(contour)`: the minimum-area rectangle's corners (`cv2.boxPoints`, stably sorted
/// by x, then picked into TL, TR, BR, BL) and its shorter side.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct MiniBox {
    pub points: [[f32; 2]; 4],
    pub sside: f64,
    pub rect: RotatedRect,
}

pub fn get_mini_boxes(contour: &[[i32; 2]]) -> MiniBox {
    let rect = min_area_rect(contour);
    let mut pts = box_points(&rect).to_vec();
    // Python's sorted() is stable; f32 keys are never NaN here.
    pts.sort_by(|a, b| a[0].partial_cmp(&b[0]).unwrap());
    let (i1, i4) = if pts[1][1] > pts[0][1] { (0, 1) } else { (1, 0) };
    let (i2, i3) = if pts[3][1] > pts[2][1] { (2, 3) } else { (3, 2) };
    MiniBox {
        points: [pts[i1], pts[i2], pts[i3], pts[i4]],
        sside: rect.size[0].min(rect.size[1]) as f64,
        rect,
    }
}

/// `box_score_fast(bitmap, box)`: mean of the probability map over the box rasterised with
/// `cv2.fillPoly`, inside the box's clipped bounding rectangle.
pub fn box_score_fast(pred: ArrayView2<f32>, quad: &[[f32; 2]; 4]) -> f64 {
    let (h, w) = pred.dim();
    let clip = |v: f32, hi: usize| -> i64 { (v as i32 as i64).clamp(0, hi as i64 - 1) };
    let min_x = quad.iter().map(|p| p[0]).fold(f32::INFINITY, f32::min);
    let max_x = quad.iter().map(|p| p[0]).fold(f32::NEG_INFINITY, f32::max);
    let min_y = quad.iter().map(|p| p[1]).fold(f32::INFINITY, f32::min);
    let max_y = quad.iter().map(|p| p[1]).fold(f32::NEG_INFINITY, f32::max);
    let xmin = clip(min_x.floor(), w);
    let xmax = clip(max_x.ceil(), w);
    let ymin = clip(min_y.floor(), h);
    let ymax = clip(max_y.ceil(), h);
    let mut mask = Mask::new((xmax - xmin + 1) as usize, (ymax - ymin + 1) as usize);
    // `box[:, 0] - xmin` goes through float64 (float32 array minus an int32 numpy scalar) and is
    // stored back as float32; `astype(int32)` then truncates toward zero.
    let pts: Vec<[i64; 2]> = quad
        .iter()
        .map(|p| [((p[0] as f64 - xmin as f64) as f32) as i32 as i64, ((p[1] as f64 - ymin as f64) as f32) as i32 as i64])
        .collect();
    fill_poly(&mut mask, &pts);
    masked_mean(pred, xmin as usize, ymin as usize, &mask)
}

/// `unclip(box)`: pyclipper's round offset by `area * 1.6 / perimeter`, flattened like
/// `np.array(result).reshape(-1, 1, 2)`. pyclipper turns the float32 corners into integers with
/// a C conversion, i.e. truncation toward zero.
pub fn unclip(quad: &[[f32; 2]; 4]) -> Result<Vec<[i64; 2]>> {
    let distance = unclip_distance(quad, UNCLIP_RATIO);
    let path: Vec<[i64; 2]> = quad.iter().map(|p| [p[0] as i64, p[1] as i64]).collect();
    let polys = clipper_offset_round(&path, distance);
    if polys.is_empty() {
        return Err(Error::InvalidInput("unclip produced no polygon".into()));
    }
    // Several polygons concatenate only when they have the same length; numpy raises otherwise.
    if polys.iter().any(|p| p.len() != polys[0].len()) {
        return Err(Error::InvalidInput("unclip produced polygons of different lengths".into()));
    }
    Ok(polys.concat())
}

/// What `boxes_from_bitmap` did with one contour (for the parity tests and debugging).
#[derive(Clone, Debug, PartialEq)]
pub struct ContourTrace {
    pub mini: MiniBox,
    /// `None` when the contour was dropped before scoring (`sside < 3`).
    pub score: Option<f64>,
    pub unclipped: Option<Vec<[i64; 2]>>,
    pub mini2: Option<MiniBox>,
    /// The scaled integer box, when the contour produced one.
    pub out: Option<[[i32; 2]; 4]>,
}

/// `boxes_from_bitmap(pred, bitmap, dest_width, dest_height)`, returning integer boxes, scores
/// and a per-contour trace.
pub fn boxes_from_bitmap_traced(pred: ArrayView2<f32>, bitmap: ArrayView2<u8>, dest_w: usize, dest_h: usize) -> Result<(Vec<[[i32; 2]; 4]>, Vec<f64>, Vec<ContourTrace>)> {
    let (height, width) = bitmap.dim();
    let contours = find_contours_list_simple(bitmap);
    let mut boxes = Vec::new();
    let mut scores = Vec::new();
    let mut traces = Vec::new();
    for contour in contours.iter().take(MAX_CANDIDATES) {
        let mini = get_mini_boxes(contour);
        let mut trace = ContourTrace { mini, score: None, unclipped: None, mini2: None, out: None };
        if mini.sside < MIN_SIZE {
            traces.push(trace);
            continue;
        }
        let score = box_score_fast(pred, &mini.points);
        trace.score = Some(score);
        if BOX_THRESH > score {
            traces.push(trace);
            continue;
        }
        let expanded = unclip(&mini.points)?;
        let as_i32: Vec<[i32; 2]> = expanded.iter().map(|p| [p[0] as i32, p[1] as i32]).collect();
        let mini2 = get_mini_boxes(&as_i32);
        trace.unclipped = Some(expanded);
        trace.mini2 = Some(mini2);
        if mini2.sside < MIN_SIZE + 2.0 {
            traces.push(trace);
            continue;
        }
        // float32 throughout: `box / width * dest_width`, np.round (half to even), np.clip.
        let (wf, hf) = (width as f32, height as f32);
        let mut out = [[0i32; 2]; 4];
        for (o, p) in out.iter_mut().zip(mini2.points.iter()) {
            o[0] = (p[0] / wf * dest_w as f32).round_ties_even().clamp(0.0, dest_w as f32) as i32;
            o[1] = (p[1] / hf * dest_h as f32).round_ties_even().clamp(0.0, dest_h as f32) as i32;
        }
        trace.out = Some(out);
        traces.push(trace);
        boxes.push(out);
        scores.push(score);
    }
    Ok((boxes, scores, traces))
}

/// `order_points_clockwise`: x-argsort, then the two leftmost by y give TL/BL and the two
/// rightmost give TR/BR (ties keep their order).
pub fn order_points_clockwise(pts: &[[i32; 2]; 4]) -> [[f32; 2]; 4] {
    let xs: Vec<i32> = pts.iter().map(|p| p[0]).collect();
    let xo = argsort(&xs);
    let left = [pts[xo[0]], pts[xo[1]]];
    let right = [pts[xo[2]], pts[xo[3]]];
    let lo = argsort(&[left[0][1], left[1][1]]);
    let ro = argsort(&[right[0][1], right[1][1]]);
    let (tl, bl) = (left[lo[0]], left[lo[1]]);
    let (tr, br) = (right[ro[0]], right[ro[1]]);
    [tl, tr, br, bl].map(|p| [p[0] as f32, p[1] as f32])
}

/// `filter_det_res`: order the corners, clip them with `int(min(max(v, 0), size - 1))`, and drop
/// boxes whose top or left side is at most 3 pixels long.
pub fn filter_det_res(boxes: &[[[i32; 2]; 4]], scores: &[f64], img_h: usize, img_w: usize) -> Vec<TextBox> {
    let mut out = Vec::new();
    for (b, &score) in boxes.iter().zip(scores) {
        let mut q = order_points_clockwise(b);
        for p in q.iter_mut() {
            p[0] = p[0].max(0.0).min((img_w as f32) - 1.0).trunc();
            p[1] = p[1].max(0.0).min((img_h as f32) - 1.0).trunc();
        }
        let norm = |a: [f32; 2], b: [f32; 2]| {
            let (dx, dy) = (a[0] - b[0], a[1] - b[1]);
            (dx * dx + dy * dy).sqrt() as i64
        };
        if norm(q[0], q[1]) <= 3 || norm(q[0], q[3]) <= 3 {
            continue;
        }
        out.push(TextBox { points: q, score });
    }
    out
}

/// `DBPostProcess.__call__(pred, (src_h, src_w))` for the map `pred[0, 0]`.
pub fn postprocess(pred: ArrayView2<f32>, src_h: usize, src_w: usize) -> Result<Vec<TextBox>> {
    let mask = binarize(pred);
    let (boxes, scores, _) = boxes_from_bitmap_traced(pred, mask.view(), src_w, src_h)?;
    Ok(filter_det_res(&boxes, &scores, src_h, src_w))
}

// ---------------------------------------------------------------------------------------------
// Layout helpers that take detector output (spec 4.3 / 4.4)
// ---------------------------------------------------------------------------------------------

/// `points_to_box`: the axis-aligned rectangle of the four corners, as `((x1,y1),(x2,y1),
/// (x2,y2),(x1,y2))` floats.
pub fn points_to_box(points: &[[f32; 2]; 4]) -> [[f64; 2]; 4] {
    let x1 = points.iter().map(|p| p[0]).fold(f32::INFINITY, f32::min) as f64;
    let y1 = points.iter().map(|p| p[1]).fold(f32::INFINITY, f32::min) as f64;
    let x2 = points.iter().map(|p| p[0]).fold(f32::NEG_INFINITY, f32::max) as f64;
    let y2 = points.iter().map(|p| p[1]).fold(f32::NEG_INFINITY, f32::max) as f64;
    [[x1, y1], [x2, y1], [x2, y2], [x1, y2]]
}

/// numpy's pairwise summation (`pairwise_sum_DOUBLE`) over a contiguous array, which is what
/// `np.sum`/`np.mean`/`np.std` use for a whole-array reduction.
pub(crate) fn numpy_pairwise_sum(a: &[f64]) -> f64 {
    let n = a.len();
    if n < 8 {
        let mut r = 0.0;
        for &v in a {
            r += v;
        }
        r
    } else if n <= 128 {
        let mut r = [a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7]];
        let mut i = 8;
        while i < n - n % 8 {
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
        numpy_pairwise_sum(&a[..n2]) + numpy_pairwise_sum(&a[n2..])
    }
}

// ---------------------------------------------------------------------------------------------
// Model
// ---------------------------------------------------------------------------------------------

/// Every file under `dir` (recursively) whose name matches `*<needle>*.onnx`, sorted by path like
/// `sorted(root.glob("**/*det*.onnx"))`.
pub(crate) fn find_onnx(dir: &Path, needle: &str) -> Result<PathBuf> {
    fn walk(dir: &Path, needle: &str, out: &mut Vec<PathBuf>) {
        let Ok(entries) = std::fs::read_dir(dir) else { return };
        for entry in entries.flatten() {
            let path = entry.path();
            if path.is_dir() {
                walk(&path, needle, out);
            } else if let Some(name) = path.file_name().and_then(|n| n.to_str()) {
                let name = if cfg!(windows) { name.to_lowercase() } else { name.to_string() };
                if name.ends_with(".onnx") && name.contains(needle) {
                    out.push(path);
                }
            }
        }
    }
    let mut found = Vec::new();
    walk(dir, needle, &mut found);
    found.sort_by(|a, b| a.as_os_str().cmp(b.as_os_str()));
    found
        .into_iter()
        .next()
        .ok_or_else(|| Error::Model(format!("no *{needle}*.onnx file found under {}", dir.display())))
}

/// The PP-OCRv5 DB text detector session.
pub struct TextDetector {
    session: Session,
    input_name: String,
}

impl TextDetector {
    /// Loads the first `**/*det*.onnx` under `model_dir` (the `mathcraft-text-det` directory).
    pub fn new(model_dir: &Path, device: Device) -> Result<Self> {
        Self::from_file(&find_onnx(model_dir, "det")?, device)
    }

    pub fn from_file(path: &Path, device: Device) -> Result<Self> {
        let session = runtime::session(path, device)?;
        let input_name = session
            .inputs()
            .first()
            .map(|i| i.name().to_string())
            .ok_or_else(|| Error::Model(format!("{} has no inputs", path.display())))?;
        Ok(TextDetector { session, input_name })
    }

    /// Runs the model; returns the probability map `out[0, 0]`.
    pub fn run_raw(&mut self, input: &DbInput) -> Result<Array2<f32>> {
        let tensor = Tensor::from_array(([1usize, 3, input.height, input.width], input.data.clone()))?;
        let outputs = self.session.run(ort::inputs![self.input_name.as_str() => tensor])?;
        let (shape, data) = outputs[0].try_extract_tensor::<f32>()?;
        if shape.len() != 4 || shape[0] < 1 || shape[1] < 1 {
            return Err(Error::Model(format!("text detector output has shape {shape:?}")));
        }
        let (h, w) = (shape[2] as usize, shape[3] as usize);
        Array2::from_shape_vec((h, w), data[..h * w].to_vec()).map_err(|e| Error::Model(e.to_string()))
    }

    /// `detect_text_boxes(image_bgr, ...)`: boxes in OpenCV contour order with their scores.
    pub fn detect(&mut self, bgr: &ndarray::Array3<u8>) -> Result<Vec<TextBox>> {
        let Some(input) = preprocess(bgr.view())? else {
            return Ok(Vec::new());
        };
        let pred = self.run_raw(&input)?;
        let (h, w, _) = bgr.dim();
        postprocess(pred.view(), h, w)
    }
}
