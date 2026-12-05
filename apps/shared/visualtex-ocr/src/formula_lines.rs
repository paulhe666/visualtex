//! Formula line splitting and composition: upstream `formula_lines.py`, `latex_alignment.py` and
//! the line-result helpers of `runtime.py` (spec sections 7.1-7.5).
//!
//! Splitting is pure image logic. [`split_formula_line_groups`] returns the same rows, segments,
//! boxes and pixel crops as upstream; it re-applies the dark-background polarity normalisation to
//! its input exactly like upstream's `_as_rgb_array`. Composition ([`compose_formula_line`],
//! [`compose_aligned_formula`]) turns recognised strings back into one LaTeX string. The section 7.5
//! orchestration ([`read_formulas`]) is written against the
//! [`FormulaRecognizer`] trait and a severe-flag function, so it does not depend on the recogniser
//! or on the LaTeX quality module.
//!
//! Numeric details that matter for exactness:
//! - The ink mask gray value is `0.299*R + 0.587*G + 0.114*B` in float32 (NEP 50 makes the Python
//!   constants float32), summed left to right.
//! - `np.percentile(gray, 95)` is numpy's linear method on float32 data: the interpolation runs in
//!   float32 with the weight rounded to float32, and `b - diff*(1-t)` is used when `t >= 0.5`.
//! - `gray < threshold` compares in float32: the Python float threshold is rounded to float32 first.
//! - Every `round()` is Python's round-half-to-even on a float64 product.
//! - String handling works on Unicode code points, with Python's `str.isspace`/`str.isalpha`
//!   (Rust's `char::is_whitespace`/`is_alphabetic` differ for some code points).

use std::collections::{BTreeSet, VecDeque};

use ndarray::{s, Array3, ArrayView, ArrayView3, Dimension, IxDyn};

use crate::error::{Error, Result};
use crate::polarity::normalize_formula_polarity;

/// Box of a crop in the coordinates of the image passed to [`split_formula_line_groups`]:
/// `(left, top, right, bottom)` with exclusive right and bottom.
pub type LineBox = [usize; 4];

/// One crop to recognise (upstream `FormulaLineCrop`). `image` is always a copy of
/// `normalised_input[top..bottom, left..right]`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FormulaLineCrop {
    pub image: Array3<u8>,
    pub bbox: LineBox,
}

/// One formula row, split into one or more horizontal segments (upstream `FormulaLineGroup`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FormulaLineGroup {
    pub crops: Vec<FormulaLineCrop>,
}

/// A recogniser result: text and score (upstream returns Python floats).
pub type RecResult = (String, f64);

const WIDE_LINE_ASPECT_RATIO: f64 = 7.0;
/// VisualTeX: rows wider than this many times their height are cut into segments.
const VISUALTEX_SEGMENT_ASPECT: usize = 20;
/// `runtime._LOW_SEGMENT_CONFIDENCE`
const LOW_SEGMENT_CONFIDENCE: f64 = 0.95;
/// `runtime._WHOLE_LINE_CONFIDENCE_MARGIN`
const WHOLE_LINE_CONFIDENCE_MARGIN: f64 = 0.02;

/// Python `int(round(x))` for the float64 products used in the thresholds.
fn pyround(x: f64) -> i64 {
    x.round_ties_even() as i64
}

// ---------------------------------------------------------------------------------------------
// Ink mask
// ---------------------------------------------------------------------------------------------

/// Boolean ink mask (upstream `_ink_mask`), row-major `h x w`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct InkMask {
    pub h: usize,
    pub w: usize,
    pub data: Vec<bool>,
}

impl InkMask {
    #[inline]
    fn at(&self, y: usize, x: usize) -> bool {
        self.data[y * self.w + x]
    }

    fn row(&self, y: usize) -> &[bool] {
        &self.data[y * self.w..(y + 1) * self.w]
    }

    pub fn count(&self) -> usize {
        self.data.iter().filter(|&&v| v).count()
    }

    /// Ink pixels in row `y`.
    fn row_count(&self, y: usize) -> usize {
        self.row(y).iter().filter(|&&v| v).count()
    }

    /// Ink pixels per column over rows `top..=bottom`.
    fn column_counts(&self, top: usize, bottom: usize) -> Vec<usize> {
        let mut out = vec![0usize; self.w];
        for y in top..=bottom {
            for (c, &v) in out.iter_mut().zip(self.row(y)) {
                *c += v as usize;
            }
        }
        out
    }

    /// `np.argwhere(mask[top:bottom+1, :])` reduced to `(min_y, max_y, min_x, max_x)` in mask
    /// coordinates, or None when the band is empty.
    fn bounds(&self, top: usize, bottom: usize) -> Option<(usize, usize, usize, usize)> {
        let mut b: Option<(usize, usize, usize, usize)> = None;
        for y in top..=bottom {
            let row = self.row(y);
            let Some(first) = row.iter().position(|&v| v) else { continue };
            let last = row.iter().rposition(|&v| v).unwrap();
            b = Some(match b {
                None => (y, y, first, last),
                Some((y1, _, x1, x2)) => (y1, y, x1.min(first), x2.max(last)),
            });
        }
        b
    }
}

/// numpy `percentile(values, 95)` (method "linear") on float32 data, returned as Python float.
fn percentile95_f32(values: &[f32]) -> f64 {
    let n = values.len();
    assert!(n > 0, "percentile of an empty array");
    // numpy: q = 95 / 100 in float64, virtual index (n - 1) * q, neighbours floor and floor + 1;
    // at or past the last index both neighbours are the last element.
    let virtual_index = (n - 1) as f64 * (95.0f64 / 100.0);
    let (prev, next, gamma) = if virtual_index >= (n - 1) as f64 {
        (n - 1, n - 1, 1.0)
    } else {
        let p = virtual_index.floor();
        (p as usize, p as usize + 1, virtual_index - p)
    };
    let mut v = values.to_vec();
    let cmp = |a: &f32, b: &f32| a.partial_cmp(b).expect("no NaN");
    let (_, &mut b, _) = v.select_nth_unstable_by(next, cmp);
    let a = if prev == next { b } else { v[..next].iter().copied().fold(f32::NEG_INFINITY, f32::max) };
    // numpy `_lerp` with a weak Python-float weight: the arithmetic stays in float32.
    let diff = b - a;
    let r = if gamma >= 0.5 { b - diff * ((1.0 - gamma) as f32) } else { a + diff * (gamma as f32) };
    r as f64
}

/// Python index normalisation: negative indices count from the end; out of range is IndexError.
fn py_index(i: isize, n: usize) -> Option<usize> {
    let j = if i < 0 { i + n as isize } else { i };
    (0..n as isize).contains(&j).then_some(j as usize)
}

/// Python slice bounds `[start:stop]` for a sequence of length `n` (step 1).
fn py_slice(start: isize, stop: isize, n: usize) -> (usize, usize) {
    let n = n as isize;
    let norm = |i: isize| if i < 0 { (i + n).max(0) } else { i.min(n) };
    let (a, b) = (norm(start), norm(stop));
    (a as usize, b.max(a) as usize)
}

/// Upstream `_ink_mask` on a 3-channel uint8 image.
///
/// Errors only where upstream raises: a 1-pixel-high or 1-pixel-wide image whose corner windows
/// trigger the dark-frame flood fill makes upstream index out of range (IndexError).
pub fn ink_mask(rgb: ArrayView3<u8>) -> Result<InkMask> {
    let (h, w, c) = rgb.dim();
    if c < 3 || h == 0 || w == 0 {
        return Err(Error::InvalidInput(format!("ink mask needs a non-empty RGB image, got {h}x{w}x{c}")));
    }
    let mut gray = Vec::with_capacity(h * w);
    for y in 0..h {
        for x in 0..w {
            let r = rgb[[y, x, 0]] as f32;
            let g = rgb[[y, x, 1]] as f32;
            let b = rgb[[y, x, 2]] as f32;
            gray.push(0.299f32 * r + 0.587f32 * g + 0.114f32 * b);
        }
    }
    let background = percentile95_f32(&gray);
    let threshold = (background - 28.0).max(80.0).min(245.0) as f32;
    let mut mask = InkMask { h, w, data: gray.iter().map(|&g| g < threshold).collect() };
    remove_dark_outer_frame(&mut mask)?;
    let border = (h.min(w) / 80).max(1);
    // mask[:b] / mask[-b:] / mask[:, :b] / mask[:, -b:]: Python slices clamp, so a border larger
    // than the image clears everything.
    for y in 0..h {
        for x in 0..w {
            if y < border || y + border >= h || x < border || x + border >= w {
                mask.data[y * w + x] = false;
            }
        }
    }
    Ok(mask)
}

/// Upstream `_remove_dark_outer_frame`. The corner windows use Python slicing, and the seeds use the
/// unnormalised (possibly negative) coordinates upstream computes, which matters only for images
/// narrower or shorter than the 4-pixel minimum window.
fn remove_dark_outer_frame(mask: &mut InkMask) -> Result<()> {
    let (h, w) = (mask.h, mask.w);
    let cs = (h.min(w) / 30).max(4) as isize;
    let (hi, wi) = (h as isize, w as isize);
    let window_mean = |ys: (usize, usize), xs: (usize, usize)| -> f64 {
        let mut n = 0usize;
        for y in ys.0..ys.1 {
            for x in xs.0..xs.1 {
                n += mask.at(y, x) as usize;
            }
        }
        n as f64 / ((ys.1 - ys.0) * (xs.1 - xs.0)) as f64
    };
    let top = py_slice(0, cs, h);
    let bottom = py_slice(-cs, hi, h);
    let left = py_slice(0, cs, w);
    let right = py_slice(-cs, wi, w);
    let dark = [(top, left), (top, right), (bottom, left), (bottom, right)]
        .iter()
        .filter(|(ys, xs)| window_mean(*ys, *xs) >= 0.25)
        .count();
    if dark < 3 {
        return Ok(());
    }

    let mut connected = vec![false; h * w];
    let mut pending: VecDeque<(isize, isize)> = VecDeque::new();
    for (y_start, x_start) in [(0, 0), (0, wi - cs), (hi - cs, 0), (hi - cs, wi - cs)] {
        let ys = py_slice(y_start, y_start + cs, h);
        let xs = py_slice(x_start, x_start + cs, w);
        // np.argwhere order is row-major.
        for yo in 0..ys.1 - ys.0 {
            for xo in 0..xs.1 - xs.0 {
                if !mask.at(ys.0 + yo, xs.0 + xo) {
                    continue;
                }
                let y = y_start + yo as isize;
                let x = x_start + xo as isize;
                let (Some(yy), Some(xx)) = (py_index(y, h), py_index(x, w)) else {
                    return Err(Error::InvalidInput(format!(
                        "upstream _remove_dark_outer_frame raises IndexError on a {h}x{w} mask"
                    )));
                };
                if connected[yy * w + xx] {
                    continue;
                }
                connected[yy * w + xx] = true;
                pending.push_back((y, x));
            }
        }
    }
    while let Some((y, x)) = pending.pop_front() {
        for ny in (y - 1).max(0)..(y + 2).min(hi) {
            for nx in (x - 1).max(0)..(x + 2).min(wi) {
                let i = ny as usize * w + nx as usize;
                if connected[i] || !mask.data[i] {
                    continue;
                }
                connected[i] = true;
                pending.push_back((ny, nx));
            }
        }
    }
    let filled = connected.iter().filter(|&&v| v).count() as i64;
    if filled < 32.max(pyround((h * w) as f64 * 0.0005)) {
        return Ok(());
    }
    for (m, c) in mask.data.iter_mut().zip(connected) {
        *m = *m && !c;
    }
    Ok(())
}

// ---------------------------------------------------------------------------------------------
// Splitting (7.1-7.3)
// ---------------------------------------------------------------------------------------------

/// Upstream `_as_rgb_array`: 2-D input is stacked to RGB, 3-D input with at least 3 channels keeps
/// the first 3, anything else is rejected; then polarity is normalised.
fn as_rgb_array(image: ArrayView<u8, IxDyn>) -> Result<Array3<u8>> {
    let rgb: Array3<u8> = match image.ndim() {
        2 => {
            let (h, w) = (image.shape()[0], image.shape()[1]);
            Array3::from_shape_fn((h, w, 3), |(y, x, _)| image[[y, x]])
        }
        3 if image.shape()[2] >= 3 => {
            let v = image.into_dimensionality::<ndarray::Ix3>().expect("3-D");
            v.slice(s![.., .., ..3]).to_owned()
        }
        _ => {
            return Err(Error::UnsupportedImage(format!("unsupported formula image shape: {:?}", image.shape())));
        }
    };
    Ok(normalize_formula_polarity(rgb.view()))
}

/// A formula image split into rows ([`crate::rows`]), each row a group of one or more segment crops
/// in reading order; a row is cut into segments only when it is very wide (the recogniser reads rows
/// up to ~12:1 as well as shorter ones, and a segment loses its context). An empty result means
/// "recognise the whole (polarity-normalised) image as is". Boxes are in the coordinates of `image`;
/// crops come from the polarity-normalised image.
pub fn split_formula_line_groups<D: Dimension>(image: ArrayView<u8, D>) -> Result<Vec<FormulaLineGroup>> {
    let rgb = as_rgb_array(image.into_dyn())?;
    let rows = crate::rows::split_rows(rgb.view());
    if rows.is_empty() {
        let (h, w, _) = rgb.dim();
        if w >= VISUALTEX_SEGMENT_ASPECT * h {
            let segments = split_wide_line_segments(FormulaLineCrop { image: rgb, bbox: [0, 0, w, h] })?;
            return Ok(if segments.len() > 1 { vec![FormulaLineGroup { crops: segments }] } else { vec![] });
        }
        return Ok(vec![]);
    }
    rows.into_iter()
        .map(|row| {
            let (h, w, _) = row.image.dim();
            Ok(FormulaLineGroup { crops: if w >= VISUALTEX_SEGMENT_ASPECT * h { split_wide_line_segments(row)? } else { vec![row] } })
        })
        .collect()
}

/// Upstream `formula_boxes_ink_coverage`: the fraction of ink pixels inside any of the boxes
/// (each box a list of points, as the detector returns them).
pub fn formula_boxes_ink_coverage<D: Dimension>(image: ArrayView<u8, D>, boxes: &[Vec<[f64; 2]>]) -> Result<f64> {
    let rgb = as_rgb_array(image.into_dyn())?;
    let mask = ink_mask(rgb.view())?;
    let ink = mask.count();
    if ink == 0 || boxes.is_empty() {
        return Ok(0.0);
    }
    let (h, w) = (mask.h as i64, mask.w as i64);
    let mut covered = vec![false; mask.h * mask.w];
    for points in boxes {
        let xs = points.iter().map(|p| p[0]);
        let ys = points.iter().map(|p| p[1]);
        let left = 0.max(xs.clone().fold(f64::INFINITY, f64::min).floor() as i64);
        let top = 0.max(ys.clone().fold(f64::INFINITY, f64::min).floor() as i64);
        let right = w.min(xs.fold(f64::NEG_INFINITY, f64::max).ceil() as i64);
        let bottom = h.min(ys.fold(f64::NEG_INFINITY, f64::max).ceil() as i64);
        if right > left && bottom > top {
            for y in top..bottom {
                for x in left..right {
                    covered[y as usize * mask.w + x as usize] = true;
                }
            }
        }
    }
    let hit = mask.data.iter().zip(&covered).filter(|(m, c)| **m && **c).count();
    Ok(hit as f64 / ink as f64)
}

/// Upstream `_row_bands`: maximal runs of True as inclusive `(start, end)` pairs.
fn row_bands(has_ink: &[bool]) -> Vec<(usize, usize)> {
    let mut bands = Vec::new();
    let mut start = None;
    for (i, &v) in has_ink.iter().enumerate() {
        match (v, start) {
            (true, None) => start = Some(i),
            (false, Some(s0)) => {
                bands.push((s0, i - 1));
                start = None;
            }
            _ => {}
        }
    }
    if let Some(s0) = start {
        bands.push((s0, has_ink.len() - 1));
    }
    bands
}

/// Upstream `_split_wide_line_segments` (spec 7.3): cuts a very wide line at large whitespace gaps.
fn split_wide_line_segments(line: FormulaLineCrop) -> Result<Vec<FormulaLineCrop>> {
    let (height, width, _) = line.image.dim();
    if width < 220 || (width as f64 / height.max(1) as f64) < WIDE_LINE_ASPECT_RATIO {
        return Ok(vec![line]);
    }
    let mask = ink_mask(line.image.view())?;
    if has_large_vertical_delimiter(&mask) {
        return Ok(vec![line]);
    }
    let column_has_ink: Vec<bool> = mask.column_counts(0, height - 1).iter().map(|&c| c > 0).collect();
    let ink_bands = row_bands(&column_has_ink);
    if ink_bands.len() < 2 {
        return Ok(vec![line]);
    }
    let ink_rows: Vec<usize> = (0..height).filter(|&y| mask.row_count(y) > 0).collect();
    let ink_height = (ink_rows[ink_rows.len() - 1] - ink_rows[0] + 1) as i64;
    let min_gap = 6.max(pyround(ink_height as f64 * 0.45));
    let min_segment_width = 48.max(ink_height * 4);
    let min_remainder_width = 48.max(ink_height * 3);
    let first_left = ink_bands[0].0 as i64;
    let last_right = ink_bands[ink_bands.len() - 1].1 as i64;
    let mut split_points: Vec<i64> = Vec::new();
    for pair in ink_bands.windows(2) {
        let (right_a, left_b) = (pair[0].1 as i64, pair[1].0 as i64);
        let gap = left_b - right_a - 1;
        if gap < min_gap {
            continue;
        }
        let split_at = right_a + 1 + gap / 2;
        if split_at - first_left < min_segment_width || last_right - split_at < min_remainder_width {
            continue;
        }
        if split_points.last().is_some_and(|&p| split_at - p < min_segment_width) {
            continue;
        }
        split_points.push(split_at);
    }
    if split_points.is_empty() {
        return Ok(vec![line]);
    }
    let [base_left, base_top, _, _] = line.bbox;
    let mut segments = Vec::new();
    let mut left = 0usize;
    for right in split_points.into_iter().map(|p| p as usize).chain([width]) {
        let part = line.image.slice(s![.., left..right, ..]);
        if let Some(seg) = crop_segment(part, left, base_left, base_top)? {
            segments.push(seg);
        }
        left = right;
    }
    Ok(if segments.len() > 1 { segments } else { vec![line] })
}

/// Upstream `_has_large_vertical_delimiter`: tall brackets or bars mean the line must stay whole.
fn has_large_vertical_delimiter(mask: &InkMask) -> bool {
    let (height, width) = (mask.h, mask.w);
    if height < 48 || width < 80 {
        return false;
    }
    let Some((y1, y2, _, _)) = mask.bounds(0, height - 1) else {
        return false;
    };
    let content_height = (y2 - y1 + 1) as i64;
    if (content_height as f64) < height as f64 * 0.42 {
        return false;
    }
    let window = 6.max(pyround(width as f64 * 0.035)) as usize;
    let counts = mask.column_counts(0, height - 1);
    let tall = 12.max(pyround(content_height as f64 * 0.42)) as usize;
    let (l0, l1) = py_slice(0, window as isize, width);
    let (r0, r1) = py_slice(-(window as isize), width as isize, width);
    let left_has_tall = counts[l0..l1].iter().any(|&c| c >= tall);
    let right_has_tall = counts[r0..r1].iter().any(|&c| c >= tall);
    let interior: &[usize] = if width > window * 2 { &counts[window..width - window] } else { &counts };
    let interior_tall = interior.iter().filter(|&&c| c >= tall).count();
    left_has_tall || right_has_tall || interior_tall >= 2
}

/// Upstream `_crop_segment`: trims a cut piece to its ink with a small margin.
fn crop_segment(segment: ArrayView3<u8>, offset_x: usize, base_left: usize, base_top: usize) -> Result<Option<FormulaLineCrop>> {
    let mask = ink_mask(segment)?;
    let Some((min_y, max_y, min_x, max_x)) = mask.bounds(0, mask.h - 1) else {
        return Ok(None);
    };
    let (height, width, _) = segment.dim();
    let y1 = (min_y as i64 - 4).max(0) as usize;
    let y2 = (height as i64).min(max_y as i64 + 5) as usize;
    let x1 = (min_x as i64 - 6).max(0) as usize;
    let x2 = (width as i64).min(max_x as i64 + 7) as usize;
    if y2 - y1 < 8 || x2 - x1 < 16 {
        return Ok(None);
    }
    Ok(Some(FormulaLineCrop {
        image: segment.slice(s![y1..y2, x1..x2, ..]).to_owned(),
        bbox: [base_left + offset_x + x1, base_top + y1, base_left + offset_x + x2, base_top + y2],
    }))
}

// ---------------------------------------------------------------------------------------------
// Composition (7.4)
// ---------------------------------------------------------------------------------------------

fn py_strip(t: &[char]) -> &[char] {
    py_rstrip(py_lstrip(t))
}

fn py_lstrip(t: &[char]) -> &[char] {
    let start = t.iter().position(|&c| !char::is_whitespace(c)).unwrap_or(t.len());
    &t[start..]
}

fn py_rstrip(t: &[char]) -> &[char] {
    let end = t.iter().rposition(|&c| !char::is_whitespace(c)).map_or(0, |i| i + 1);
    &t[..end]
}

fn chars(s: &str) -> Vec<char> {
    s.chars().collect()
}

fn string(t: &[char]) -> String {
    t.iter().collect()
}

fn starts_with_at(t: &[char], i: usize, pat: &str) -> bool {
    let mut k = i;
    for p in pat.chars() {
        if k >= t.len() || t[k] != p {
            return false;
        }
        k += 1;
    }
    true
}

/// Odd number of backslashes right before `index` (upstream `_is_escaped`).
fn is_escaped(t: &[char], index: usize) -> bool {
    let mut n = 0;
    let mut pos = index;
    while pos > 0 && t[pos - 1] == '\\' {
        n += 1;
        pos -= 1;
    }
    n % 2 == 1
}

/// Python `re.sub(pattern, "", text)` for patterns whose matches always start with `\` and are
/// never empty: replace the leftmost matches, scanning on from the end of each match.
fn sub_empty(t: &[char], matcher: impl Fn(&[char], usize) -> Option<usize>) -> Vec<char> {
    let mut out = Vec::with_capacity(t.len());
    let mut i = 0;
    while i < t.len() {
        if let Some(end) = matcher(t, i) {
            i = end;
        } else {
            out.push(t[i]);
            i += 1;
        }
    }
    out
}

fn skip_space(t: &[char], mut i: usize) -> usize {
    while i < t.len() && char::is_whitespace(t[i]) {
        i += 1;
    }
    i
}

/// `\\(left|right)(?![A-Za-z])` anchored at `i`: returns (is_left, end).
fn match_left_right_token(t: &[char], i: usize) -> Option<(bool, usize)> {
    if t.get(i) != Some(&'\\') {
        return None;
    }
    let (is_left, end) = if starts_with_at(t, i + 1, "left") {
        (true, i + 5)
    } else if starts_with_at(t, i + 1, "right") {
        (false, i + 6)
    } else {
        return None;
    };
    if t.get(end).is_some_and(|c| c.is_ascii_alphabetic()) {
        return None;
    }
    Some((is_left, end))
}

/// `\\(?:left|right)(?![A-Za-z])\s*\.`
fn match_invisible_left_right(t: &[char], i: usize) -> Option<usize> {
    let (_, end) = match_left_right_token(t, i)?;
    let k = skip_space(t, end);
    (t.get(k) == Some(&'.')).then_some(k + 1)
}

/// `\\(?:left|right)(?![A-Za-z])\s*`
fn match_left_right_prefix(t: &[char], i: usize) -> Option<usize> {
    let (_, end) = match_left_right_token(t, i)?;
    Some(skip_space(t, end))
}

/// `_ROW_BREAK_RE.search`: `(?<!\\)(?:\\\\)+` matches wherever a run of two or more backslashes
/// starts.
fn contains_row_break(t: &[char]) -> bool {
    (0..t.len().saturating_sub(1)).any(|i| t[i] == '\\' && t[i + 1] == '\\' && (i == 0 || t[i - 1] != '\\'))
}

/// Upstream 0.3.5 `_strip_outer_group`: one outer brace pair, only when it is one group.
fn strip_outer_group(t: &[char]) -> Vec<char> {
    let s0 = py_strip(t);
    let n = s0.len();
    if n >= 2 && tex_group_range(s0, 0) == Some((1, n - 1)) {
        return py_strip(&s0[1..n - 1]).to_vec();
    }
    s0.to_vec()
}

/// Upstream 0.3.5 `_tex_group_range`: (inside start, closing brace) of the group opening at the first
/// non-space character from `start`.
fn tex_group_range(t: &[char], mut start: usize) -> Option<(usize, usize)> {
    while start < t.len() && t[start].is_whitespace() {
        start += 1;
    }
    if start >= t.len() || t[start] != '{' {
        return None;
    }
    let (mut depth, mut i) = (1i32, start + 1);
    while i < t.len() {
        match t[i] {
            '\\' => {
                i += 2;
                continue;
            }
            '{' => depth += 1,
            '}' => {
                depth -= 1;
                if depth == 0 {
                    return Some((start + 1, i));
                }
            }
            _ => {}
        }
        i += 1;
    }
    None
}

/// Upstream 0.3.5 `_BEGIN_END_RE` (`\\(begin|end)\s*\{\s*([\w*]+)\s*\}`) matches: (start, end, is_begin, name).
fn begin_end_matches(t: &[char]) -> Vec<(usize, usize, bool, String)> {
    let mut out = Vec::new();
    let mut i = 0;
    while i < t.len() {
        if t[i] == '\\' {
            let word = |w: &str| t[i + 1..].iter().take(w.len()).copied().eq(w.chars());
            let kind = if word("begin") { Some((true, 6)) } else if word("end") { Some((false, 4)) } else { None };
            if let Some((is_begin, len)) = kind {
                let mut k = skip_space(t, i + len);
                if t.get(k) == Some(&'{') {
                    k = skip_space(t, k + 1);
                    let n0 = k;
                    while k < t.len() && (t[k].is_alphanumeric() || t[k] == '_' || t[k] == '*') {
                        k += 1;
                    }
                    let name: String = t[n0..k].iter().collect();
                    let k2 = skip_space(t, k);
                    if !name.is_empty() && t.get(k2) == Some(&'}') {
                        out.push((i, k2 + 1, is_begin, name));
                        i = k2 + 1;
                        continue;
                    }
                }
            }
        }
        i += 1;
    }
    out
}

/// Upstream 0.3.5 `_environment_spans`: the complete environments of `t` (an `aligned` only when it has
/// a row break: a one-row `aligned` is a wrapper).
fn environment_spans(t: &[char]) -> Vec<(usize, usize)> {
    let mut stack: Vec<(usize, usize, String)> = Vec::new();
    let mut spans = Vec::new();
    for (start, end, is_begin, name) in begin_end_matches(t) {
        if is_begin {
            stack.push((start, end, name));
        } else if stack.last().is_some_and(|o| o.2 == name) {
            let (o_start, o_end, _) = stack.pop().unwrap();
            if name != "aligned" || contains_row_break(&t[o_end..start]) {
                spans.push((o_start, end));
            }
        }
    }
    spans
}

fn in_spans(spans: &[(usize, usize)], i: usize) -> bool {
    spans.iter().any(|&(l, r)| l <= i && i < r)
}

/// Upstream 0.3.5 `_strip_formula_wrappers`: drops `\begin{..}`/`\end{..}` that do not belong to a
/// complete environment of the line (and an `array`'s column spec), then one outer brace group.
fn strip_formula_wrappers(line: &str) -> Vec<char> {
    let t = chars(line);
    let t = py_strip(&t).to_vec();
    let spans = environment_spans(&t);
    let mut out: Vec<char> = Vec::with_capacity(t.len());
    let mut start = 0;
    for (m_start, m_end, is_begin, name) in begin_end_matches(&t) {
        if in_spans(&spans, m_start) || m_start < start {
            continue;
        }
        out.extend_from_slice(&t[start..m_start]);
        start = m_end;
        if is_begin && name == "array" {
            if let Some((_, close)) = tex_group_range(&t, start) {
                start = close + 1;
            }
        }
    }
    out.extend_from_slice(&t[start.min(t.len())..]);
    strip_outer_group(&out)
}

/// Upstream 0.3.5 `_contains_outer_row_break`: a row break outside the complete environments.
fn contains_outer_row_break(t: &[char]) -> bool {
    let spans = environment_spans(t);
    (0..t.len().saturating_sub(1)).any(|i| t[i] == '\\' && t[i + 1] == '\\' && (i == 0 || t[i - 1] != '\\') && !in_spans(&spans, i))
}

fn left_right_tokens_are_balanced(t: &[char]) -> bool {
    let mut depth = 0i64;
    let mut i = 0;
    while i < t.len() {
        if let Some((is_left, end)) = match_left_right_token(t, i) {
            if is_left {
                depth += 1;
            } else {
                depth -= 1;
                if depth < 0 {
                    return false;
                }
            }
            i = end;
        } else {
            i += 1;
        }
    }
    depth == 0
}

fn remove_left_right(t: &[char]) -> Vec<char> {
    let t = sub_empty(t, match_invisible_left_right);
    let t = sub_empty(&t, match_left_right_prefix);
    py_strip(&t).to_vec()
}

/// Upstream 0.3.5 `_make_left_right_render_safe`.
fn make_left_right_render_safe(t: Vec<char>) -> Vec<char> {
    let has_token = (0..t.len()).any(|i| match_left_right_token(&t, i).is_some());
    if contains_outer_row_break(&t) && has_token {
        return remove_left_right(&t);
    }
    if left_right_tokens_are_balanced(&t) {
        return t;
    }
    remove_left_right(&t)
}

/// Upstream `_make_tex_groups_render_safe`: drops unmatched `}` and closes unclosed `{`.
fn make_tex_groups_render_safe(t: Vec<char>) -> Vec<char> {
    let mut depth = 0usize;
    let mut out = Vec::with_capacity(t.len());
    for (i, &c) in t.iter().enumerate() {
        if (c != '{' && c != '}') || is_escaped(&t, i) {
            out.push(c);
            continue;
        }
        if c == '{' {
            depth += 1;
            out.push(c);
        } else if depth > 0 {
            depth -= 1;
            out.push(c);
        }
    }
    let mut out = py_strip(&out).to_vec();
    out.extend(std::iter::repeat_n('}', depth));
    out
}

/// Upstream 0.3.5 `_make_alignment_tabs_render_safe`: an unescaped `&` outside the line's complete
/// environments becomes `\quad `.
fn make_alignment_tabs_render_safe(t: Vec<char>) -> Vec<char> {
    if !t.contains(&'&') {
        return t;
    }
    let spans = environment_spans(&t);
    let mut out = Vec::with_capacity(t.len() + 8);
    for (i, &c) in t.iter().enumerate() {
        if c == '&' && !is_escaped(&t, i) && !in_spans(&spans, i) {
            out.extend("\\quad ".chars());
        } else {
            out.push(c);
        }
    }
    py_strip(&out).to_vec()
}

// Positions below are signed because upstream walks left past index 0 and tests `pos < 0`.

fn skip_space_left(t: &[char], mut pos: isize) -> isize {
    while pos >= 0 && char::is_whitespace(t[pos as usize]) {
        pos -= 1;
    }
    pos
}

fn find_matching_open_brace(t: &[char], close_index: usize) -> Option<usize> {
    let mut depth = 0i64;
    for i in (0..=close_index).rev() {
        let c = t[i];
        if (c != '{' && c != '}') || is_escaped(t, i) {
            continue;
        }
        if c == '}' {
            depth += 1;
        } else {
            depth -= 1;
            if depth == 0 {
                return Some(i);
            }
        }
    }
    None
}

fn skip_script_argument_left(t: &[char], pos: isize) -> isize {
    let mut pos = skip_space_left(t, pos);
    if pos < 0 {
        return pos;
    }
    let c = t[pos as usize];
    if c == '}' && !is_escaped(t, pos as usize) {
        return match find_matching_open_brace(t, pos as usize) {
            Some(start) => start as isize - 1,
            None => pos - 1,
        };
    }
    if char::is_alphabetic(c) {
        while pos >= 0 && char::is_alphabetic(t[pos as usize]) {
            pos -= 1;
        }
        if pos >= 0 && t[pos as usize] == '\\' {
            pos -= 1;
        }
        return pos;
    }
    pos - 1
}

fn find_base_start_left(t: &[char], pos: isize) -> Option<usize> {
    let mut pos = skip_space_left(t, pos);
    if pos < 0 {
        return None;
    }
    let c = t[pos as usize];
    if c == '}' && !is_escaped(t, pos as usize) {
        return Some(find_matching_open_brace(t, pos as usize).unwrap_or(pos as usize));
    }
    if char::is_alphabetic(c) {
        while pos >= 0 && char::is_alphabetic(t[pos as usize]) {
            pos -= 1;
        }
        if pos >= 0 && t[pos as usize] == '\\' {
            return Some(pos as usize);
        }
        return Some((pos + 1) as usize);
    }
    Some(pos as usize)
}

fn find_scripted_atom_start(t: &[char], script_index: usize) -> Option<usize> {
    let mut pos = skip_space_left(t, script_index as isize - 1);
    if pos < 0 {
        return None;
    }
    loop {
        let before_arg = skip_space_left(t, skip_script_argument_left(t, pos));
        if before_arg >= 0 && matches!(t[before_arg as usize], '^' | '_') && !is_escaped(t, before_arg as usize) {
            pos = skip_space_left(t, before_arg - 1);
            if pos < 0 {
                return None;
            }
            continue;
        }
        break;
    }
    find_base_start_left(t, pos)
}

fn atom_has_top_level_script(atom: &[char], script: char) -> bool {
    let mut depth = 0i64;
    for (i, &c) in atom.iter().enumerate() {
        if (c == '{' || c == '}') && !is_escaped(atom, i) {
            depth += if c == '{' { 1 } else { -1 };
            depth = depth.max(0);
            continue;
        }
        if depth == 0 && c == script && !is_escaped(atom, i) {
            return true;
        }
    }
    false
}

/// Upstream `_make_double_scripts_render_safe`: `x^a^b` becomes `{x^a}^b` so KaTeX accepts it.
fn make_double_scripts_render_safe(mut t: Vec<char>) -> Vec<char> {
    let mut index = 0usize;
    while index < t.len() {
        let c = t[index];
        if (c != '^' && c != '_') || is_escaped(&t, index) {
            index += 1;
            continue;
        }
        let Some(atom_start) = find_scripted_atom_start(&t, index) else {
            index += 1;
            continue;
        };
        let atom = &t[atom_start..index];
        if !atom_has_top_level_script(atom, c) {
            index += 1;
            continue;
        }
        let mut next = Vec::with_capacity(t.len() + 2);
        next.extend_from_slice(&t[..atom_start]);
        next.push('{');
        next.extend_from_slice(py_rstrip(atom));
        next.push('}');
        next.extend_from_slice(&t[index..]);
        t = next;
        // Upstream advances by 2 from the old index even when rstrip shortened the atom.
        index += 2;
    }
    t
}

/// VisualTeX: the reading made something LaTeX can typeset (every output goes through this once, at
/// the end). `\left`/`\right`/`\middle` that are not paired inside their group and alignment cell
/// lose the command (the delimiter stays, at its normal size; a `.` delimiter goes); surplus `&` in a
/// `cases`, matrix or `array` row become `\quad`; a unit written with spaces (`\hspace { 2 c m }`) is
/// closed up; then upstream's render-safe steps (scripts, tabs outside environments, braces).
pub fn make_compilable(text: &str) -> String {
    let t = pair_delimiters(&chars(text));
    let t = limit_alignment_tabs(&t);
    let t = string(&render_safe(t));
    close_up_units(&t)
}

/// `\left`, `\right` and `\middle` paired per brace group and alignment cell; the unpaired ones
/// lose the command word.
fn pair_delimiters(t: &[char]) -> Vec<char> {
    let ms = begin_end_matches(t);
    let word_at = |i: usize, w: &str| t[i..].iter().take(w.len()).copied().eq(w.chars()) && !t.get(i + w.len()).is_some_and(|c| c.is_ascii_alphabetic());
    // frames: open \left positions of a brace group or environment cell
    let mut frames: Vec<Vec<usize>> = vec![Vec::new()];
    let mut drop: Vec<usize> = Vec::new();
    let mut i = 0;
    while i < t.len() {
        if let Some(m) = ms.iter().find(|m| m.0 == i) {
            if m.2 {
                frames.push(Vec::new());
            } else if frames.len() > 1 {
                drop.extend(frames.pop().unwrap());
            }
            i = m.1;
            continue;
        }
        match t[i] {
            '\\' if word_at(i, "\\left") => {
                frames.last_mut().unwrap().push(i);
                i += 5;
                continue;
            }
            '\\' if word_at(i, "\\right") => {
                if frames.last_mut().unwrap().pop().is_none() {
                    drop.push(i);
                }
                i += 6;
                continue;
            }
            '\\' if word_at(i, "\\middle") => {
                if frames.last().unwrap().is_empty() {
                    drop.push(i);
                }
                i += 7;
                continue;
            }
            '\\' if t.get(i + 1) == Some(&'\\') => {
                drop.extend(std::mem::take(frames.last_mut().unwrap()));
                i += 2;
                continue;
            }
            '\\' => {
                i += 2;
                continue;
            }
            '{' => frames.push(Vec::new()),
            '}' if frames.len() > 1 => drop.extend(frames.pop().unwrap()),
            '&' => drop.extend(std::mem::take(frames.last_mut().unwrap())),
            _ => {}
        }
        i += 1;
    }
    for f in frames {
        drop.extend(f);
    }
    if drop.is_empty() {
        return t.to_vec();
    }
    drop.sort_unstable();
    let mut out = Vec::with_capacity(t.len());
    let mut i = 0;
    let mut d = drop.into_iter().peekable();
    while i < t.len() {
        if d.peek() == Some(&i) {
            d.next();
            let len = if word_at(i, "\\left") { 5 } else if word_at(i, "\\right") { 6 } else { 7 };
            let mut k = skip_space(t, i + len);
            if t.get(k) == Some(&'.') {
                k = skip_space(t, k + 1);
            } else if k > i + len {
                out.push(' ');
            }
            i = k;
            continue;
        }
        out.push(t[i]);
        i += 1;
    }
    out
}

/// The number of columns an `array` column spec declares (`*{3}{c}` counts three).
fn array_columns(spec: &str) -> usize {
    let re_rep = regex::Regex::new(r"\*\{(\d+)\}\{([^{}]*)\}").unwrap();
    let s = re_rep.replace_all(spec, |c: &regex::Captures| c[2].repeat(c[1].parse().unwrap_or(1))).into_owned();
    let s = regex::Regex::new(r"[@!><]\{[^{}]*\}").unwrap().replace_all(&s, "").into_owned();
    let s = regex::Regex::new(r"([pmbwX])\{[^{}]*\}").unwrap().replace_all(&s, "$1").into_owned();
    s.chars().filter(|c| "lcrpmbX".contains(*c)).count().max(1)
}

/// Surplus `&` in a row of an environment with a fixed number of columns become `\quad`.
fn limit_alignment_tabs(t: &[char]) -> Vec<char> {
    let ms = begin_end_matches(t);
    let mut out = t.to_vec();
    let mut stack: Vec<usize> = Vec::new();
    for (k, m) in ms.iter().enumerate() {
        if m.2 {
            stack.push(k);
            continue;
        }
        let Some(open) = stack.pop() else { continue };
        let (o, c) = (&ms[open], m);
        let mut body_start = o.1;
        let limit = match o.3.as_str() {
            "cases" | "dcases" | "rcases" | "split" => Some(1),
            "gathered" => Some(0),
            "matrix" | "pmatrix" | "bmatrix" | "Bmatrix" | "vmatrix" | "Vmatrix" | "smallmatrix" => Some(9),
            "array" | "subarray" => tex_group_range(t, body_start).map(|(s0, e0)| {
                body_start = e0 + 1;
                array_columns(&string(&t[s0..e0])) - 1
            }),
            _ => None,
        };
        let Some(limit) = limit else { continue };
        let (mut depth, mut nested, mut count, mut i) = (0i32, 0i32, 0usize, body_start);
        while i < c.0 {
            if let Some(n) = ms.iter().find(|n| n.0 == i) {
                nested += if n.2 { 1 } else { -1 };
                i = n.1;
                continue;
            }
            match t[i] {
                '\\' if t.get(i + 1) == Some(&'\\') && depth == 0 && nested == 0 => {
                    count = 0;
                    i += 2;
                    continue;
                }
                '\\' => {
                    i += 2;
                    continue;
                }
                '{' => depth += 1,
                '}' => depth -= 1,
                '&' if depth == 0 && nested == 0 => {
                    count += 1;
                    if count > limit {
                        out[i] = '\x01';
                    }
                }
                _ => {}
            }
            i += 1;
        }
    }
    let mut res = Vec::with_capacity(out.len());
    for ch in out {
        if ch == '\x01' {
            res.extend("\\quad ".chars());
        } else {
            res.push(ch);
        }
    }
    res
}

/// `\hspace { 2 c m }`, `\\ [ 4 p t ]`: the spaces inside a unit closed up.
fn close_up_units(text: &str) -> String {
    let re = regex::Regex::new(r"(\\[hv]space\*?\s*\{|\\\\\s*\[)([-+\d\s.]*)([a-z](?:\s*[a-z])+)(\s*[\]}])").unwrap();
    re.replace_all(text, |c: &regex::Captures| {
        let unit: String = c[3].chars().filter(|ch| !ch.is_whitespace()).collect();
        format!("{}{}{}{}", &c[1], c[2].trim(), unit, c[4].trim())
    })
    .into_owned()
}

fn render_safe(t: Vec<char>) -> Vec<char> {
    make_tex_groups_render_safe(make_alignment_tabs_render_safe(make_double_scripts_render_safe(
        make_left_right_render_safe(t),
    )))
}

/// Upstream `_clean_formula_line`.
fn clean_formula_line(line: &str) -> String {
    string(&render_safe(strip_formula_wrappers(line)))
}

/// Upstream `compose_formula_line`: joins the segment texts of one row into one LaTeX line.
pub fn compose_formula_line<S: AsRef<str>>(segments: &[S]) -> String {
    let cleaned: Vec<Vec<char>> = segments.iter().map(|s0| strip_formula_wrappers(s0.as_ref())).collect();
    let mut line: Vec<char> = Vec::new();
    for seg in cleaned.iter().filter(|s0| !s0.is_empty()) {
        if !line.is_empty() {
            line.push(' ');
        }
        line.extend_from_slice(seg);
    }
    // " ".join(...) of non-empty segments can still start with a space only if a segment did,
    // which strip_formula_wrappers rules out; strip anyway, as upstream does.
    string(&render_safe(py_strip(&line).to_vec()))
}

/// Upstream `compose_aligned_formula`: one row is returned as is, several rows become an
/// `aligned` environment aligned at their first relation.
pub fn compose_aligned_formula<S: AsRef<str>>(lines: &[S]) -> String {
    let cleaned: Vec<String> = lines.iter().map(|l| clean_formula_line(l.as_ref())).filter(|l| !l.is_empty()).collect();
    if cleaned.len() <= 1 {
        return cleaned.into_iter().next().unwrap_or_default();
    }
    let body = align_latex_relation_lines(&cleaned).join(" \\\\\n");
    format!("\\begin{{aligned}}\n{body}\n\\end{{aligned}}")
}

const RELATION_COMMANDS: [&str; 7] = ["\\leqslant", "\\geqslant", "\\leq", "\\geq", "\\approx", "\\equiv", "\\sim"];

/// Upstream `latex_alignment.align_latex_relation_lines`.
pub fn align_latex_relation_lines<S: AsRef<str>>(lines: &[S]) -> Vec<String> {
    let cleaned: Vec<String> = lines
        .iter()
        .map(|l| string(py_strip(&chars(l.as_ref()))))
        .filter(|l| !l.is_empty())
        .collect();
    if cleaned.len() <= 1 {
        return cleaned;
    }
    let mut aligned = Vec::with_capacity(cleaned.len());
    let mut saw_relation = false;
    for (index, line) in cleaned.into_iter().enumerate() {
        match find_alignment_relation(&line) {
            None => {
                if index > 0 && saw_relation {
                    aligned.push(format!("&\\quad {line}"));
                } else {
                    aligned.push(line);
                }
            }
            Some((left, op, right)) => {
                saw_relation = true;
                let s0 = if left.is_empty() { format!("&{op} {right}") } else { format!("{left} &{op} {right}") };
                aligned.push(string(py_rstrip(&chars(&s0))));
            }
        }
    }
    aligned
}

/// Upstream `latex_alignment.find_alignment_relation`: the first top-level `=`, `<`, `>` or
/// relation command, as `(left, operator, right)` with both sides stripped.
pub fn find_alignment_relation(text: &str) -> Option<(String, String, String)> {
    let t = chars(text);
    let split = |index: usize, op_len: usize| {
        (
            string(py_strip(&t[..index])),
            string(&t[index..index + op_len]),
            string(py_strip(&t[index + op_len..])),
        )
    };
    let mut depth = 0i64;
    let mut index = 0;
    while index < t.len() {
        let c = t[index];
        if c == '\\' {
            let mut end = index + 1;
            while end < t.len() && char::is_alphabetic(t[end]) {
                end += 1;
            }
            let command = string(&t[index..end]);
            if depth == 0 && RELATION_COMMANDS.contains(&command.as_str()) {
                return Some(split(index, end - index));
            }
            index = end;
            continue;
        }
        if c == '{' && !is_escaped(&t, index) {
            depth += 1;
            index += 1;
            continue;
        }
        if c == '}' && !is_escaped(&t, index) {
            depth = (depth - 1).max(0);
            index += 1;
            continue;
        }
        if depth == 0 && matches!(c, '=' | '<' | '>') && !is_escaped(&t, index) {
            let duplicate = c == '='
                && (py_rstrip(&t[..index]).last() == Some(&'=') || py_lstrip(&t[index + 1..]).first() == Some(&'='));
            if duplicate {
                index += 1;
                continue;
            }
            return Some(split(index, 1));
        }
        index += 1;
    }
    None
}

// ---------------------------------------------------------------------------------------------
// How line results are used (7.5)
// ---------------------------------------------------------------------------------------------

/// The formula recogniser as section 7.5 needs it (upstream `recognize_formula_image` and the
/// batched `recognize_formula_images`, which may give different results for int8; see spec 6.2).
pub trait FormulaRecognizer {
    fn recognize_image(&mut self, image: ArrayView3<u8>) -> Result<RecResult>;
    fn recognize_images(&mut self, images: &[ArrayView3<u8>]) -> Result<Vec<RecResult>>;
}

/// Python `sum(scores) / len(scores)`, 0.0 for no scores.
fn mean(scores: &[f64]) -> f64 {
    if scores.is_empty() {
        return 0.0;
    }
    scores.iter().sum::<f64>() / scores.len() as f64
}

/// Upstream `_crop_formula_line_group`: the union of a row's segment boxes, cut from `rgb`.
pub fn crop_formula_line_group(rgb: ArrayView3<u8>, group: &FormulaLineGroup) -> Array3<u8> {
    let left = group.crops.iter().map(|c| c.bbox[0]).min().unwrap_or(0);
    let top = group.crops.iter().map(|c| c.bbox[1]).min().unwrap_or(0);
    let right = group.crops.iter().map(|c| c.bbox[2]).max().unwrap_or(0);
    let bottom = group.crops.iter().map(|c| c.bbox[3]).max().unwrap_or(0);
    rgb.slice(s![top..bottom, left..right, ..]).to_owned()
}

/// Upstream `_prefer_formula_fallback`. `severe_flags(text)` must return
/// `set(latex_quality_flags(text)) & SEVERE_LATEX_QUALITY_FLAGS`.
pub fn prefer_formula_fallback<F>(candidate: &str, candidate_score: f64, fallback: &str, fallback_score: f64, severe_flags: &F) -> bool
where
    F: Fn(&str) -> BTreeSet<String> + ?Sized,
{
    let c = severe_flags(candidate);
    let f = severe_flags(fallback);
    if f.len() < c.len() {
        return fallback_score >= candidate_score * 0.78;
    }
    if f == c {
        return fallback_score > candidate_score + 0.04;
    }
    false
}

/// Upstream `_repair_uncertain_segmented_lines`: a row split into several segments is recognised
/// once more as a whole when a segment is uncertain or the joined row has a severe flag, and the
/// whole-row result replaces the segments when it is cleaner or clearly more confident.
pub fn repair_uncertain_segmented_lines<R, F>(
    rgb: ArrayView3<u8>,
    groups: &[FormulaLineGroup],
    grouped: Vec<Vec<RecResult>>,
    recognizer: &mut R,
    severe_flags: &F,
) -> Result<Vec<Vec<RecResult>>>
where
    R: FormulaRecognizer + ?Sized,
    F: Fn(&str) -> BTreeSet<String> + ?Sized,
{
    let mut repaired = grouped.clone();
    for (index, (group, line_results)) in groups.iter().zip(&grouped).enumerate() {
        if group.crops.len() <= 1 {
            continue;
        }
        let line_text = compose_formula_line(&line_results.iter().map(|(t, _)| t.as_str()).collect::<Vec<_>>());
        let has_low_confidence = line_results.iter().any(|(_, s0)| *s0 < LOW_SEGMENT_CONFIDENCE);
        if !has_low_confidence && severe_flags(&line_text).is_empty() {
            continue;
        }
        let crop = crop_formula_line_group(rgb, group);
        let (fallback_text, fallback_score) = recognizer.recognize_image(crop.view())?;
        let line_score = mean(&line_results.iter().map(|(_, s0)| *s0).collect::<Vec<_>>());
        let cleaner = prefer_formula_fallback(&line_text, line_score, &fallback_text, fallback_score, severe_flags);
        let more_confident = has_low_confidence
            && severe_flags(&fallback_text).is_empty()
            && fallback_score > line_score + WHOLE_LINE_CONFIDENCE_MARGIN;
        if cleaner || more_confident {
            repaired[index] = vec![(fallback_text, fallback_score)];
        }
    }
    Ok(repaired)
}

/// VisualTeX: a split reading scoring below this is checked against the whole image.
pub const SPLIT_RECHECK_BELOW: f64 = 0.97;
/// VisualTeX: the whole reading replaces the split one when it scores this much higher.
pub const WHOLE_READING_MARGIN: f64 = 0.01;

/// Formula images read with one procedure (a whole capture and the page's formula boxes alike):
/// each image polarity-normalised and split into rows and segments; all segments of all images
/// read in one batch, in image, row, segment order (int8 results depend on the batch); then per
/// split image: uncertain rows re-read whole, the rows merged, a reading with severe flags replaced
/// by the whole image when that is cleaner, a reading scoring below [`SPLIT_RECHECK_BELOW`] checked
/// against the whole image.
pub fn read_formulas<R, F>(images: &[ArrayView3<u8>], recognizer: &mut R, severe_flags: &F) -> Result<Vec<RecResult>>
where
    R: FormulaRecognizer + ?Sized,
    F: Fn(&str) -> BTreeSet<String> + ?Sized,
{
    let mut prepared = Vec::with_capacity(images.len());
    for image in images {
        let rgb = normalize_formula_polarity(*image);
        let groups = split_formula_line_groups(rgb.view())?;
        prepared.push((rgb, groups));
    }
    let jobs: Vec<ArrayView3<u8>> = prepared
        .iter()
        .flat_map(|(rgb, groups)| -> Vec<ArrayView3<u8>> {
            if groups.is_empty() {
                vec![rgb.view()]
            } else {
                groups.iter().flat_map(|g| g.crops.iter().map(|c| c.image.view())).collect()
            }
        })
        .collect();
    let results = if jobs.is_empty() { Vec::new() } else { recognizer.recognize_images(&jobs)? };
    if results.len() != jobs.len() {
        return Err(Error::InvalidInput(format!("recogniser returned {} results for {} jobs", results.len(), jobs.len())));
    }
    let mut out = Vec::with_capacity(prepared.len());
    let mut offset = 0;
    for (rgb, groups) in &prepared {
        if groups.is_empty() {
            out.push(results[offset].clone());
            offset += 1;
            continue;
        }
        let mut grouped = Vec::with_capacity(groups.len());
        for g in groups {
            grouped.push(results[offset..offset + g.crops.len()].to_vec());
            offset += g.crops.len();
        }
        out.push(finish_split_reading(rgb.view(), groups, grouped, recognizer, severe_flags)?);
    }
    Ok(out)
}

/// One image read as one formula ([`read_formulas`] of one image).
pub fn recognize_formula_rgb<R, F>(rgb: ArrayView3<u8>, recognizer: &mut R, severe_flags: &F) -> Result<RecResult>
where
    R: FormulaRecognizer + ?Sized,
    F: Fn(&str) -> BTreeSet<String> + ?Sized,
{
    Ok(read_formulas(&[rgb], recognizer, severe_flags)?.remove(0))
}

/// The reading of a split image from its rows' results (see [`read_formulas`]).
fn finish_split_reading<R, F>(rgb: ArrayView3<u8>, groups: &[FormulaLineGroup], grouped: Vec<Vec<RecResult>>, recognizer: &mut R, severe_flags: &F) -> Result<RecResult>
where
    R: FormulaRecognizer + ?Sized,
    F: Fn(&str) -> BTreeSet<String> + ?Sized,
{
    let grouped = repair_uncertain_segmented_lines(rgb, groups, grouped, recognizer, severe_flags)?;
    let (merged_text, merged_score) = merge_rows_visualtex(&grouped);
    let mut whole: Option<RecResult> = None;
    if !severe_flags(&merged_text).is_empty() {
        let (fallback_text, fallback_score) = recognizer.recognize_image(rgb)?;
        if prefer_formula_fallback(&merged_text, merged_score, &fallback_text, fallback_score, severe_flags) {
            return Ok((fallback_text, fallback_score));
        }
        whole = Some((fallback_text, fallback_score));
    }
    if merged_score < SPLIT_RECHECK_BELOW {
        let whole = match whole {
            Some(w) => w,
            None => recognizer.recognize_image(rgb)?,
        };
        if whole.1 > merged_score + WHOLE_READING_MARGIN {
            return Ok(whole);
        }
    }
    Ok((merged_text, merged_score))
}

/// The rows composed into one reading (each row's segments joined, the rows aligned at their first
/// relation); a row read as several lines (a joined pair comes back as `aligned`) gives its lines.
/// The score is the mean of all segment scores.
fn merge_rows_visualtex(results: &[Vec<RecResult>]) -> RecResult {
    let mut lines: Vec<String> = Vec::new();
    for line in results {
        let text = compose_formula_line(&line.iter().map(|(t, _)| t.as_str()).collect::<Vec<_>>());
        lines.extend(stack_rows(&text));
    }
    let text = compose_aligned_formula(&lines);
    let scores: Vec<f64> = results.iter().flatten().map(|(_, s0)| *s0).collect();
    (text, mean(&scores))
}

/// The rows of a reading that is one row stack (`aligned`, `gathered`, `array`, `split` around the
/// whole of it), or the reading itself.
fn stack_rows(text: &str) -> Vec<String> {
    let t = text.trim();
    let c = chars(t);
    // one complete row block, with nothing around it but braces and spaces
    let spans = environment_spans(&c);
    let outer: Vec<(usize, usize)> = spans.iter().copied().filter(|&(l, r)| !spans.iter().any(|&(l2, r2)| l2 < l && r <= r2)).collect();
    if let [(l, r)] = outer[..] {
        let around = c[..l].iter().chain(c[r..].iter()).all(|&ch| ch == '{' || ch == '}' || ch.is_whitespace());
        let opening = begin_end_matches(&c[l..r]).into_iter().next();
        if let (true, Some((_, open_end, true, name))) = (around, opening) {
            if ["aligned", "gathered", "split", "array"].contains(&name.as_str()) {
                let close = begin_end_matches(&c[l..r]).into_iter().last().map(|m| m.0).unwrap_or(r - l);
                let mut inner = &c[l + open_end..l + close];
                if name == "array" {
                    if let Some((_, end)) = tex_group_range(inner, 0) {
                        inner = &inner[end + 1..];
                    }
                }
                let rows = top_level_rows(&string(inner));
                if !rows.is_empty() {
                    return rows;
                }
            }
        }
    }
    // rows without an environment around them
    let rows = top_level_rows(t);
    if rows.len() > 1 {
        return rows;
    }
    vec![t.to_string()]
}

/// The parts of `t` between top-level `\\\\`: outside braces and outside any `\begin..\end` (a matrix or
/// cases block inside a row keeps its own rows).
fn top_level_rows(t: &str) -> Vec<String> {
    let b = t.as_bytes();
    let (mut depth, mut envs, mut start, mut i) = (0i32, 0i32, 0usize, 0usize);
    let mut rows = Vec::new();
    while i < b.len() {
        match b[i] {
            b'{' => depth += 1,
            b'}' => depth -= 1,
            b'\\' if t[i..].starts_with("\\begin") => {
                envs += 1;
                i += 6;
                continue;
            }
            b'\\' if t[i..].starts_with("\\end") && !t[i..].starts_with("\\endgroup") => {
                envs -= 1;
                i += 4;
                continue;
            }
            b'\\' if depth == 0 && envs <= 0 && i + 1 < b.len() && b[i + 1] == b'\\' => {
                rows.push(t[start..i].trim().to_string());
                i += 2;
                start = i;
                continue;
            }
            b'\\' => {
                i += 2;
                continue;
            }
            _ => {}
        }
        i += 1;
    }
    rows.push(t[start..].trim().to_string());
    rows.into_iter().filter(|r| !r.is_empty()).collect()
}



#[cfg(test)]
mod join_tests {
    use super::*;

    #[test]
    fn compilable() {
        assert_eq!(make_compilable(r"a = \left. \frac { 1 } { 2 } = \left. b \right| _ { 0 }"), r"a = \frac { 1 } { 2 } = \left. b \right| _ { 0 }");
        assert_eq!(make_compilable(r"\left( a \\ b \right)"), r"( a \\ b )");
        assert_eq!(make_compilable(r"\begin{cases} a & b & c \\ d & e \end{cases}"), r"\begin{cases} a & b \quad  c \\ d & e \end{cases}");
        assert_eq!(make_compilable(r"\begin{array} { r l } a & b & c \end{array}"), r"\begin{array} { r l } a & b \quad  c \end{array}");
        assert_eq!(make_compilable(r"x \hspace { 2 c m } y"), r"x \hspace {2cm} y");
        assert_eq!(make_compilable(r"\left( \begin{matrix} 0 & 1 \\ 1 & 0 \end{matrix} \right)"), r"\left( \begin{matrix} 0 & 1 \\ 1 & 0 \end{matrix} \right)");
    }

    #[test]
    fn rows_keep_inner_matrices() {
        let row = r"\sigma _ { x } = \left( \begin{matrix} { 0 } & { 1 } \\ { 1 } & { 0 } \\ \end{matrix} \right),";
        eprintln!("compose_formula_line: {}", compose_formula_line(&[row]));
        eprintln!("stack_rows: {:?}", stack_rows(&compose_formula_line(&[row])));
        let (t, _) = merge_rows_visualtex(&[vec![("H = 1,".to_string(), 1.0)], vec![(row.to_string(), 1.0)]]);
        eprintln!("merged: {t}");
        assert!(t.contains(r"\begin{matrix}"), "{t}");
    }
}

