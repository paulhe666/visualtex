//! Stage 4: a capture that is one display formula, read as one formula: its equation number cut
//! off and read alone (`\tag{..}`), Chinese runs as `\text{}`, a reading that runs away read again
//! before its widest gap, tidied and made compilable.

use ndarray::{Array3, ArrayView3};

use super::Ocr;
use crate::formula_lines;
use crate::latex::{self, pystr};
use crate::layout::{self, Box4};
use crate::{cjk, equation_numbers, Error, Result};

impl Ocr<'_> {
    /// VisualTeX: one display formula (a capture that is a formula, a display box of a page) with its
    /// equation number (see [`equation_numbers`]): a number beside the formula is cut off and read
    /// alone, the formula is read without it, and the number becomes `\tag{..}`; a reading that itself
    /// ends in `\tag`/`\eqno` is written the same way. The result always compiles.
    pub(super) fn read_numbered_formula(&mut self, rgb: &Array3<u8>) -> Result<(String, f64)> {
        let norm = crate::polarity::normalize_formula_polarity(rgb.view());
        if let Some((body_width, label)) = equation_numbers::separate_equation_number(norm.view()) {
            if let Some(number) = self.read_equation_numbers(&[label.view()])?.pop().flatten() {
                let body = norm.slice(ndarray::s![.., ..body_width, ..]).to_owned();
                let (text, score) = self.read_formula_body(&body)?;
                let text = formula_lines::make_compilable(&text);
                if !text.trim().is_empty() {
                    return Ok((equation_numbers::with_equation_number(&text, &number), score));
                }
            }
        }
        let (text, score) = self.read_formula_body(rgb)?;
        let text = formula_lines::make_compilable(&text);
        match equation_numbers::split_equation_number(&text).1 {
            Some(number) => Ok((equation_numbers::with_equation_number(&text, &number), score)),
            None => Ok((text, score)),
        }
    }

    /// One image read as one formula: with its Chinese runs as `\text{}` when it has any, a reading
    /// that runs away read again before its widest gap, tidied.
    pub(super) fn read_formula_body(&mut self, rgb: &Array3<u8>) -> Result<(String, f64)> {
        let (h, w, _) = rgb.dim();
        let rgb = rgb.clone();
        let chinese = self.formula_rgb_chinese(rgb.view())?;
        let found = chinese.is_some();
        let (mut text, mut score) = match chinese {
            Some(r) => r,
            None => self.formula_rgb(rgb.view())?,
        };
        if !found && is_runaway(&text) {
            // the reading ran away (an empty answer bracket): read the part before the widest gap
            if let Some(cut) = cut_before_widest_gap(rgb.view(), &full_image_box(w, h)) {
                let [x1, y1, x2, y2] = layout::box_to_xyxy(&cut).map(|v| v.max(0.0) as usize);
                let part = rgb.slice(ndarray::s![y1..y2.min(h), x1..x2.min(w), ..]).to_owned();
                let (again, again_score) = self.formula_rgb(part.view())?;
                if !pystr::strip(&again).is_empty() && !is_runaway(&again) {
                    (text, score) = (again, again_score);
                }
            }
        }
        text = crate::rules::tidy_latex(&text);
        Ok((text, score))
    }

    /// VisualTeX: the whole image read as one formula with its Chinese runs as `\text{}` (see
    /// [`cjk`]); `None` when it has none or no placeholder reading fits.
    pub(super) fn formula_rgb_chinese(&mut self, rgb: ArrayView3<u8>) -> Result<Option<(String, f64)>> {
        let regions = self.chinese_regions(rgb)?;
        if regions.is_empty() {
            return Ok(None);
        }
        for round in 0..cjk::ROUNDS {
            let glyphs = cjk::assign(regions.len(), round);
            let painted = cjk::paint_with(rgb, &regions, &glyphs);
            let (text, score) = self.formula_rgb(painted.view())?;
            if let Some(text) = cjk::substitute_with(&text, &regions, &glyphs) {
                return Ok(Some((text, score)));
            }
        }
        Ok(None)
    }

    /// `_recognize_formula_rgb`: section 7.5 with the int8 recogniser.
    pub(super) fn formula_rgb(&mut self, rgb: ArrayView3<u8>) -> Result<(String, f64)> {
        let rec = self.m.formula_rec.as_mut().ok_or_else(|| Error::Model("formula recogniser not loaded".into()))?;
        formula_lines::recognize_formula_rgb(rgb, rec, &latex::severe_latex_quality_flags)
    }
}

/// VisualTeX: a reading that ran away (upstream's repetition flags, or [`has_repeated_span`]).
pub(super) fn is_runaway(text: &str) -> bool {
    let flags = latex::latex_quality_flags(text);
    flags.contains(&"repeated_token_run") || flags.contains(&"excessive_repeated_token") || has_repeated_span(text)
}

/// A span of 12 to 80 characters repeated four times in a row (a reading that ran away, e.g.
/// `{ \mathrm { \boldmath ~ \nabla ~ } }` over and over).
pub(super) fn has_repeated_span(text: &str) -> bool {
    let c: Vec<char> = text.chars().filter(|c| !c.is_whitespace()).collect();
    let n = c.len();
    for p in 12..=80usize {
        if 4 * p > n {
            break;
        }
        let mut run = 0;
        for i in p..n {
            if c[i] == c[i - p] {
                run += 1;
                if run >= 3 * p {
                    return true;
                }
            } else {
                run = 0;
            }
        }
    }
    false
}

/// VisualTeX: the left part of a formula box up to its widest blank column run (at least 12 px and
/// 0.8 box heights, starting past a fifth of the width), cut before the ink run in front of the gap
/// when that run is narrow (<= 0.6 heights: an opening bracket). None when there is no such gap.
pub(super) fn cut_before_widest_gap(rgb: ArrayView3<u8>, b: &Box4) -> Option<Box4> {
    let (height, width, _) = rgb.dim();
    let [x1, y1, x2, y2] = layout::box_to_xyxy(b);
    let (cx1, cy1) = (x1.floor().max(0.0) as usize, y1.floor().max(0.0) as usize);
    let (cx2, cy2) = ((x2.ceil() as usize).min(width), (y2.ceil() as usize).min(height));
    if cx2 <= cx1 + 8 || cy2 <= cy1 + 4 {
        return None;
    }
    let h = (cy2 - cy1) as f64;
    let w = cx2 - cx1;
    let gray = |y: usize, x: usize| {
        let p = rgb.slice(ndarray::s![y, x, ..]);
        0.299 * p[0] as f32 + 0.587 * p[1] as f32 + 0.114 * p[2] as f32
    };
    let mut values: Vec<f32> = (cy1..cy2).flat_map(|y| (cx1..cx2).map(move |x| (y, x))).map(|(y, x)| gray(y, x)).collect();
    values.sort_by(|a, b| a.total_cmp(b));
    let background = values[(values.len() - 1) * 95 / 100];
    let ink: Vec<bool> = (cx1..cx2).map(|x| (cy1..cy2).any(|y| gray(y, x) < background - 40.0)).collect();
    // runs of (is_ink, start, end)
    let mut runs: Vec<(bool, usize, usize)> = Vec::new();
    for (i, &v) in ink.iter().enumerate() {
        match runs.last_mut() {
            Some(last) if last.0 == v => last.2 = i + 1,
            _ => runs.push((v, i, i + 1)),
        }
    }
    let min_gap = 12.0f64.max(0.8 * h);
    let gap = runs
        .iter()
        .enumerate()
        .filter(|(i, r)| !r.0 && *i > 0 && *i + 1 < runs.len() && (r.2 - r.1) as f64 >= min_gap && r.1 as f64 >= 0.2 * w as f64)
        .max_by_key(|(_, r)| r.2 - r.1)?;
    let (gi, g) = gap;
    let before = runs[gi - 1];
    let cut = if ((before.2 - before.1) as f64) <= 0.6 * h && before.1 as f64 >= 0.2 * w as f64 { before.1 } else { g.1 };
    Some(layout::xyxy_to_box(x1, y1, (cx1 + cut) as f64, y2))
}

/// `_full_image_box`.
pub(super) fn full_image_box(width: usize, height: usize) -> Box4 {
    let (w, h) = (width as f64, height as f64);
    [[0.0, 0.0], [w, 0.0], [w, h], [0.0, h]]
}

/// `\left` / `\right` in a reading of an equation number (upstream strips them before reading it).
impl Ocr<'_> {
    /// The equation numbers cut off displays (see [`equation_numbers::separate_equation_number`]), read in one batch:
    /// each crop's number, `None` when it does not read as one.
    pub(super) fn read_equation_numbers(&mut self, labels: &[ArrayView3<u8>]) -> Result<Vec<Option<String>>> {
        if labels.is_empty() {
            return Ok(Vec::new());
        }
        let rec = self.m.formula_rec.as_mut().ok_or_else(|| Error::Model("formula recogniser not loaded".into()))?;
        Ok(formula_lines::FormulaRecognizer::recognize_images(rec, labels)?
            .into_iter()
            .map(|(text, _)| equation_numbers::read_equation_number(&left_right_re().replace_all(&text, ""), false))
            .collect())
    }
}

pub(super) fn left_right_re() -> &'static regex::Regex {
    static R: std::sync::OnceLock<regex::Regex> = std::sync::OnceLock::new();
    R.get_or_init(|| regex::Regex::new(r"\\(?:left|right)\b").unwrap())
}
