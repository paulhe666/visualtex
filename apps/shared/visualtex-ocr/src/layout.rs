//! Layout (spec sections 4.2-4.4 and 8.3-8.8): upstream `layout.py` (all of it), the block and
//! result structures of `results.py` and their JSON form (`serialization.py`).
//!
//! - Text OCR around formulas: [`mask_boxes`] (4.2), [`split_text_box_around_formulas`] (4.3),
//!   [`is_informative_box`] with upstream's two threshold sets (4.4).
//! - Block post-processing: [`resolve_formula_text_conflicts`] (8.3),
//!   [`group_blocks_into_lines`] (8.4), [`annotate_blocks`] (8.5), [`is_two_column_layout`] (8.6),
//!   [`merge_blocks_text`] (8.7).
//!
//! Blocks keep upstream's string fields (`kind`, `role`, `source`) so the rules read like the
//! Python and the JSON is the same. Python semantics that matter here and are reproduced:
//! - `sorted` is stable and compares `(page, column, y1, x1)` tuples; ties keep input order (text
//!   blocks come before formula blocks).
//! - Regexes: `\s` is Python's `str.isspace` set (it includes U+001C-U+001F), `\b` uses Python's
//!   word characters (`str.isalnum` or `_`), and IGNORECASE lets `i`/`I` also match U+0130 and
//!   U+0131 (Python's special case; Rust's case folding already covers U+017F and U+212A).
//!   `$` is only ever applied to `str.strip()`ped text, where Python's "or before a final newline"
//!   cannot occur.
//! - `str.isupper`/`isalpha` follow Python, `len` counts code points, `np.median` averages the two
//!   middle values.

use std::sync::{LazyLock, OnceLock};

use ndarray::{s, Array3, ArrayView3};
use regex::Regex;
use serde_json::{json, Map, Value};

use crate::latex::pystr::strip;

/// Four corner points TL, TR, BR, BL (upstream `Box4P`), as Python floats.
pub type Box4 = [[f64; 2]; 4];
/// `(width, height)` (upstream `image_size`).
pub type Size = (i64, i64);

/// Upstream `MathCraftBlock`. Empty strings stand for upstream's `""` defaults.
#[derive(Clone, Debug, PartialEq)]
pub struct Block {
    /// `text`, `embedding`, `isolated` or `formula`.
    pub kind: String,
    pub bbox: Box4,
    pub text: String,
    pub score: f64,
    /// `text_rec`, `formula_rec` or `formula_fallback`.
    pub source: String,
    pub page_index: Option<i64>,
    pub image_size: Option<Size>,
    pub line_id: Option<i64>,
    pub reading_order: Option<i64>,
    pub is_display: Option<bool>,
    /// `paragraph`, `formula`, `formula_label` or `formula_anchor` after [`annotate_blocks`].
    pub role: String,
    pub column: Option<i64>,
    pub confidence_flags: Vec<String>,
    pub markdown_text: String,
}

impl Block {
    /// A block with upstream's defaults for every optional field.
    pub fn new(kind: &str, bbox: Box4, text: impl Into<String>, score: f64, source: &str) -> Self {
        Block {
            kind: kind.to_string(),
            bbox,
            text: text.into(),
            score,
            source: source.to_string(),
            page_index: None,
            image_size: None,
            line_id: None,
            reading_order: None,
            is_display: None,
            role: String::new(),
            column: None,
            confidence_flags: Vec::new(),
            markdown_text: String::new(),
        }
    }

    /// `serialization.block_to_json`: optional keys only when set or non-empty.
    pub fn to_json(&self) -> Value {
        let mut m = Map::new();
        m.insert("kind".into(), json!(self.kind));
        m.insert("box".into(), box_to_json(&self.bbox));
        m.insert("text".into(), json!(self.text));
        m.insert("score".into(), json!(self.score));
        if !self.source.is_empty() {
            m.insert("source".into(), json!(self.source));
        }
        if let Some(v) = self.page_index {
            m.insert("page_index".into(), json!(v));
        }
        if let Some((w, h)) = self.image_size {
            m.insert("image_size".into(), json!([w, h]));
        }
        if let Some(v) = self.line_id {
            m.insert("line_id".into(), json!(v));
        }
        if let Some(v) = self.reading_order {
            m.insert("reading_order".into(), json!(v));
        }
        if let Some(v) = self.is_display {
            m.insert("is_display".into(), json!(v));
        }
        if !self.role.is_empty() {
            m.insert("role".into(), json!(self.role));
        }
        if let Some(v) = self.column {
            m.insert("column".into(), json!(v));
        }
        if !self.markdown_text.is_empty() {
            m.insert("markdown_text".into(), json!(self.markdown_text));
        }
        if !self.confidence_flags.is_empty() {
            m.insert("confidence_flags".into(), json!(self.confidence_flags));
        }
        Value::Object(m)
    }
}

/// Upstream `OCRRegion`: a recognised text segment, listed before conflict resolution.
#[derive(Clone, Debug, PartialEq)]
pub struct Region {
    pub bbox: Box4,
    pub text: String,
    pub score: f64,
}

impl Region {
    pub fn to_json(&self) -> Value {
        json!({"box": box_to_json(&self.bbox), "text": self.text, "score": self.score})
    }
}

pub fn box_to_json(b: &Box4) -> Value {
    Value::Array(b.iter().map(|p| json!([p[0], p[1]])).collect())
}

// ---------------------------------------------------------------------------------------------
// Box helpers
// ---------------------------------------------------------------------------------------------

/// `box_to_xyxy`: min/max over the four points.
pub fn box_to_xyxy(b: &Box4) -> [f64; 4] {
    let mut r = [b[0][0], b[0][1], b[0][0], b[0][1]];
    for p in &b[1..] {
        r[0] = pymin(r[0], p[0]);
        r[1] = pymin(r[1], p[1]);
        r[2] = pymax(r[2], p[0]);
        r[3] = pymax(r[3], p[1]);
    }
    r
}

/// Python `min(a, b)`: `b` only when it is strictly smaller.
fn pymin(a: f64, b: f64) -> f64 {
    if b < a {
        b
    } else {
        a
    }
}

/// Python `max(a, b)`: `b` only when it is strictly greater.
fn pymax(a: f64, b: f64) -> f64 {
    if b > a {
        b
    } else {
        a
    }
}

pub fn xyxy_to_box(x1: f64, y1: f64, x2: f64, y2: f64) -> Box4 {
    [[x1, y1], [x2, y1], [x2, y2], [x1, y2]]
}

/// `box_to_points`: the float32 corner array handed to `get_rotate_crop_image`.
pub fn box_to_points(b: &Box4) -> [[f32; 2]; 4] {
    b.map(|p| [p[0] as f32, p[1] as f32])
}

pub fn box_area(b: &Box4) -> f64 {
    let [x1, y1, x2, y2] = box_to_xyxy(b);
    pymax(0.0, x2 - x1) * pymax(0.0, y2 - y1)
}

pub fn intersection_area(a: &Box4, b: &Box4) -> f64 {
    let [ax1, ay1, ax2, ay2] = box_to_xyxy(a);
    let [bx1, by1, bx2, by2] = box_to_xyxy(b);
    let w = pymax(0.0, pymin(ax2, bx2) - pymax(ax1, bx1));
    let h = pymax(0.0, pymin(ay2, by2) - pymax(ay1, by1));
    w * h
}

/// `overlap_ratio(first, second)` with the default denominator (the first box's area).
pub fn overlap_ratio(first: &Box4, second: &Box4) -> f64 {
    let area = box_area(first);
    if area <= 0.0 {
        return 0.0;
    }
    intersection_area(first, second) / area
}

pub fn y_overlap_ratio(a: &Box4, b: &Box4) -> f64 {
    let [_, ay1, _, ay2] = box_to_xyxy(a);
    let [_, by1, _, by2] = box_to_xyxy(b);
    let overlap = pymax(0.0, pymin(ay2, by2) - pymax(ay1, by1));
    let height = pymax(1.0, pymin(ay2 - ay1, by2 - by1));
    overlap / height
}

fn union_box(blocks: &[&Block]) -> Box4 {
    let xy: Vec<[f64; 4]> = blocks.iter().map(|b| box_to_xyxy(&b.bbox)).collect();
    let fold = |i: usize, f: fn(f64, f64) -> f64| xy[1..].iter().fold(xy[0][i], |acc, v| f(acc, v[i]));
    xyxy_to_box(fold(0, pymin), fold(1, pymin), fold(2, pymax), fold(3, pymax))
}

// ---------------------------------------------------------------------------------------------
// Text OCR around formulas (4.2-4.4)
// ---------------------------------------------------------------------------------------------

/// `runtime._formula_mask_margin`: `max(2, int(round(max(W, H) / 640)))`, round half to even.
pub fn formula_mask_margin(width: usize, height: usize) -> i64 {
    ((width.max(height) as f64 / 640.0).round_ties_even() as i64).max(2)
}

/// `mask_boxes(image_rgb, boxes, margin)`: each box, grown by `margin` (corners truncated with
/// `int()`), painted white on a copy.
pub fn mask_boxes(image: ArrayView3<u8>, boxes: &[Box4], margin: i64) -> Array3<u8> {
    let mut masked = image.to_owned();
    let (h, w, _) = masked.dim();
    for b in boxes {
        let [x1, y1, x2, y2] = box_to_xyxy(b);
        let left = (x1.trunc() as i64 - margin).max(0);
        let top = (y1.trunc() as i64 - margin).max(0);
        let right = (x2.trunc() as i64 + margin).min(w as i64);
        let bottom = (y2.trunc() as i64 + margin).min(h as i64);
        if right > left && bottom > top {
            masked.slice_mut(s![top as usize..bottom as usize, left as usize..right as usize, ..]).fill(255);
        }
    }
    masked
}

/// Thresholds of `is_informative_ocr_box`.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct InformativeParams {
    pub min_width: f64,
    pub min_height: f64,
    pub min_area: f64,
    pub blank_mean_threshold: f64,
    pub blank_std_threshold: f64,
}

impl InformativeParams {
    /// The defaults, used for text boxes and segments.
    pub const TEXT: InformativeParams =
        InformativeParams { min_width: 6.0, min_height: 6.0, min_area: 48.0, blank_mean_threshold: 249.0, blank_std_threshold: 4.0 };
    /// The values `recognize_mixed` uses for detected formula boxes.
    pub const FORMULA: InformativeParams =
        InformativeParams { min_width: 4.0, min_height: 4.0, min_area: 24.0, blank_mean_threshold: 252.0, blank_std_threshold: 3.0 };
}

/// `is_informative_ocr_box(image, box, ...)`: big enough and not a blank (bright and flat) crop.
/// Mean and population std run over every channel of the uint8 crop; the std uses numpy's
/// pairwise sum of the squared deviations (the same code as `text_det::is_informative_ocr_box`,
/// which has the default thresholds only).
pub fn is_informative_box(image: ArrayView3<u8>, b: &Box4, p: &InformativeParams) -> bool {
    let [x1, y1, x2, y2] = box_to_xyxy(b);
    let (width, height) = (x2 - x1, y2 - y1);
    if width < p.min_width || height < p.min_height || width * height < p.min_area {
        return false;
    }
    let (img_h, img_w, _) = image.dim();
    let left = (x1.floor() as i64).max(0);
    let top = (y1.floor() as i64).max(0);
    let right = (x2.ceil() as i64).min(img_w as i64);
    let bottom = (y2.ceil() as i64).min(img_h as i64);
    if right <= left || bottom <= top {
        return false;
    }
    let crop = image.slice(s![top as usize..bottom as usize, left as usize..right as usize, ..]);
    let n = crop.len();
    if n == 0 {
        return false;
    }
    // A sum of uint8 values is exact in float64 in any order.
    let mean = crop.iter().map(|&v| v as u64).sum::<u64>() as f64 / n as f64;
    if mean < p.blank_mean_threshold {
        return true;
    }
    let sq: Vec<f64> = crop
        .iter()
        .map(|&v| {
            let d = v as f64 - mean;
            d * d
        })
        .collect();
    let std = (crate::text_det::numpy_pairwise_sum(&sq) / n as f64).sqrt();
    std > p.blank_std_threshold
}

/// `split_text_box_around_formulas(text_box, formula_boxes)` (overlap threshold 0.1, minimum
/// width 8): the parts of a text line left and right of every formula that overlaps it.
pub fn split_text_box_around_formulas(text_box: &Box4, formula_boxes: &[Box4]) -> Vec<Box4> {
    const OVERLAP_THRESHOLD: f64 = 0.1;
    const MIN_WIDTH: f64 = 8.0;
    let [tx1, ty1, tx2, ty2] = box_to_xyxy(text_box);
    let mut intervals = vec![(tx1, tx2)];
    let mut relevant: Vec<&Box4> = formula_boxes
        .iter()
        .filter(|f| overlap_ratio(text_box, f) >= OVERLAP_THRESHOLD || y_overlap_ratio(text_box, f) >= 0.6)
        .collect();
    relevant.sort_by(|a, b| fcmp(box_to_xyxy(a)[0], box_to_xyxy(b)[0]));
    for f in relevant {
        let [fx1, _, fx2, _] = box_to_xyxy(f);
        let mut next = Vec::new();
        for &(start, end) in &intervals {
            if fx2 <= start || fx1 >= end {
                next.push((start, end));
                continue;
            }
            let left_end = pymax(start, pymin(end, fx1));
            let right_start = pymin(end, pymax(start, fx2));
            if left_end - start >= MIN_WIDTH {
                next.push((start, left_end));
            }
            if end - right_start >= MIN_WIDTH {
                next.push((right_start, end));
            }
        }
        intervals = next;
        if intervals.is_empty() {
            break;
        }
    }
    intervals.into_iter().filter(|(s0, e)| e - s0 >= MIN_WIDTH).map(|(s0, e)| xyxy_to_box(s0, ty1, e, ty2)).collect()
}

/// Ordering of Python floats in `sorted` keys (only `<` is used, so NaN compares equal).
fn fcmp(a: f64, b: f64) -> std::cmp::Ordering {
    a.partial_cmp(&b).unwrap_or(std::cmp::Ordering::Equal)
}

fn cmp_keys(a: [f64; 4], b: [f64; 4]) -> std::cmp::Ordering {
    for i in 0..4 {
        match fcmp(a[i], b[i]) {
            std::cmp::Ordering::Equal => continue,
            o => return o,
        }
    }
    std::cmp::Ordering::Equal
}

// ---------------------------------------------------------------------------------------------
// Python string semantics for the text rules
// ---------------------------------------------------------------------------------------------

/// Compiles a pattern written with `{S}` / `{NS}` / `{WS}` for `\s` / `\S` / `\s` inside a class.
fn py_regex(pattern: &str) -> Regex {
    let p = pattern.replace("{S}", r"\s").replace("{NS}", r"\S").replace("{WS}", r"\s");
    Regex::new(&p).expect("layout regex")
}

static PAGE_NUMBER_RE: LazyLock<Regex> = LazyLock::new(|| py_regex(r"(?i)^(?:\d{1,4}|[ivxlcdm]{1,8})$"));
static FORMULA_ANCHOR_RE: LazyLock<Regex> = LazyLock::new(|| py_regex(r"(?i)^(?:where|then|therefore|hence){S}*[:,.]?$"));
static FORMULA_LABEL_RE: LazyLock<Regex> = LazyLock::new(|| py_regex(r"^\(?\d{1,4}(?:\.\d{1,4})?[a-z]?\)?$"));
static DISPLAY_MATH_TEXT_RE: LazyLock<Regex> = LazyLock::new(|| {
    py_regex(
        r"\\begin{S}*\{{S}*(?:aligned|align|array|matrix|pmatrix|bmatrix|vmatrix|cases|split|gathered){S}*\}|\\left{S}*\(|\\begin{S}*\{{S}*matrix{S}*\}",
    )
});

/// `_is_formula_label_text`: `(12)`, `3.1a`, ...
pub fn is_formula_label_text(text: &str) -> bool {
    FORMULA_LABEL_RE.is_match(strip(text))
}

/// `_is_formula_anchor_text`: `where`, `then:`, ...
pub fn is_formula_anchor_text(text: &str) -> bool {
    FORMULA_ANCHOR_RE.is_match(strip(text))
}

/// `_PAGE_NUMBER_RE.match(text)` (the callers strip first).
pub fn is_page_number_text(text: &str) -> bool {
    PAGE_NUMBER_RE.is_match(text)
}

/// `_DISPLAY_MATH_TEXT_RE.search(text)`: aligned-type environments or `\left(`.
pub fn has_display_math_text(text: &str) -> bool {
    DISPLAY_MATH_TEXT_RE.is_match(text)
}

/// `_smart_join`: concatenates directly at a space/newline or before `$`, else with one space.
pub fn smart_join<S: AsRef<str>>(parts: &[S]) -> String {
    let mut result = String::new();
    for part in parts.iter().map(|p| p.as_ref()).filter(|p| !p.is_empty()) {
        if result.is_empty() {
            result.push_str(part);
        } else if result.ends_with([' ', '\n']) || part.starts_with([' ', '\n', '$']) {
            result.push_str(part);
        } else {
            result.push(' ');
            result.push_str(part);
        }
    }
    result
}

// ---------------------------------------------------------------------------------------------
// Block categories and columns
// ---------------------------------------------------------------------------------------------

fn is_inline_formula_like(b: &Block) -> bool {
    matches!(b.kind.as_str(), "embedding" | "formula" | "inline_formula")
}

fn is_display_formula_like(b: &Block) -> bool {
    matches!(b.kind.as_str(), "isolated" | "display_formula")
        || (b.source == "formula_rec" && !matches!(b.kind.as_str(), "embedding" | "inline_formula"))
}

/// The blocks `resolve_formula_text_conflicts` treats as formulas.
fn is_conflict_formula(b: &Block) -> bool {
    matches!(b.kind.as_str(), "formula" | "embedding" | "inline_formula" | "isolated" | "display_formula") || b.source == "formula_rec"
}

fn crosses_page_midline(x1: f64, x2: f64, page_width: f64) -> bool {
    x1 <= page_width * 0.45 && x2 >= page_width * 0.55
}

/// `_block_column`: 0 = left (or full width), 1 = right.
pub fn block_column(b: &Block) -> i64 {
    let Some((w, _)) = b.image_size.filter(|s| s.0 > 0) else { return 0 };
    let page_width = w as f64;
    let [x1, _, x2, _] = box_to_xyxy(&b.bbox);
    let width = x2 - x1;
    let midline = page_width * 0.5;
    if x1 >= midline {
        return 1;
    }
    if x2 <= midline {
        return 0;
    }
    if width >= page_width * 0.7 || crosses_page_midline(x1, x2, page_width) {
        return 0;
    }
    if (x1 + x2) / 2.0 >= midline {
        1
    } else {
        0
    }
}

/// `np.median` of a non-empty list.
fn np_median(values: &[f64]) -> f64 {
    let mut v = values.to_vec();
    v.sort_by(|a, b| a.total_cmp(b));
    let n = v.len();
    if n % 2 == 1 {
        v[n / 2]
    } else {
        (v[n / 2 - 1] + v[n / 2]) / 2.0
    }
}

fn line_column(line: &[&Block], line_box: &Box4, two_column_layout: bool) -> i64 {
    if line.is_empty() || !two_column_layout {
        return 0;
    }
    let Some((w, _)) = line[0].image_size.filter(|s| s.0 > 0) else { return block_column(line[0]) };
    let page_width = w as f64;
    let [x1, _, x2, _] = box_to_xyxy(line_box);
    let width = x2 - x1;
    let midline = page_width * 0.5;
    if x1 >= midline {
        return 1;
    }
    if x2 <= midline {
        return 0;
    }
    if width >= page_width * 0.7 || crosses_page_midline(x1, x2, page_width) {
        return 0;
    }
    let centers: Vec<f64> = line
        .iter()
        .map(|b| {
            let [bx1, _, bx2, _] = box_to_xyxy(&b.bbox);
            (bx1 + bx2) / 2.0
        })
        .collect();
    if np_median(&centers) >= midline {
        1
    } else {
        0
    }
}

// ---------------------------------------------------------------------------------------------
// Two-column detection (8.6)
// ---------------------------------------------------------------------------------------------

fn two_column_refs(blocks: &[&Block], image_size: Option<Size>) -> bool {
    // labels and anchors sit at the right margin without making a column
    let kept: Vec<&Block> = blocks.iter().copied().filter(|b| !matches!(b.role.as_str(), "formula_label" | "formula_anchor")).collect();
    if let Some(decided) = column_evidence(&kept, image_size) {
        return decided;
    }
    two_column_base(&kept, image_size)
}

/// VisualTeX: lines grouped as one column; a line whose blocks meet at the page middle next to an
/// inline formula (within 2 % of the width) reads across, a line with a blank gap of at least
/// 2.5 % of the width at the middle breaks at a gutter. More readings across than gutter breaks:
/// one column; two or more gutter breaks and no reading across: two columns; otherwise undecided.
/// Lines with two or more answer-choice labels (`A.`, `（B）`) are not counted. (Lines broken up by
/// inline formulas otherwise look like two columns on the GPU's text boxes: L01, mixed F16/F26.)
fn column_evidence(blocks: &[&Block], image_size: Option<Size>) -> Option<bool> {
    let page_width = image_size.or(blocks.first().and_then(|b| b.image_size)).unwrap_or((0, 0)).0 as f64;
    if page_width <= 0.0 || blocks.is_empty() {
        return None;
    }
    let content: Vec<&Block> = blocks
        .iter()
        .copied()
        .filter(|b| !strip(&b.text).is_empty() && matches!(b.kind.as_str(), "text" | "embedding" | "inline_formula"))
        .collect();
    let lines = group_refs(&content, image_size, Some(false), false);
    static CHOICE: OnceLock<Regex> = OnceLock::new();
    let choice = CHOICE.get_or_init(|| Regex::new(r"^[(（]?[A-HＡ-Ｈ]\s*[.．、)）]").unwrap());
    let (mut across, mut breaks) = (0usize, 0usize);
    for line in &lines {
        if line.len() < 2 {
            continue;
        }
        // answer choices spread over a line ("A. ...  B. ...") are not columns
        if line.iter().filter(|b| b.kind == "text" && choice.is_match(strip(&b.text))).count() >= 2 {
            continue;
        }
        let mut spans: Vec<(f64, f64, bool)> = line
            .iter()
            .map(|b| {
                let [x1, _, x2, _] = box_to_xyxy(&b.bbox);
                (x1, x2, b.kind != "text")
            })
            .collect();
        spans.sort_by(|a, b| a.0.total_cmp(&b.0).then(a.1.total_cmp(&b.1)));
        if spans.iter().any(|&(x1, x2, _)| crosses_page_midline(x1, x2, page_width)) {
            continue; // upstream's own continuation test sees blocks across the middle
        }
        let widest = spans
            .windows(2)
            .filter(|p| p[0].1 <= page_width * 0.55 && p[1].0 >= page_width * 0.45)
            .map(|p| (p[1].0 - p[0].1, p[0].2 || p[1].2))
            .max_by(|a, b| a.0.total_cmp(&b.0).then(a.1.cmp(&b.1)));
        let Some((gap, by_formula)) = widest else { continue };
        if gap <= page_width * 0.02 && by_formula {
            across += 1;
        } else if gap >= page_width * 0.025 {
            breaks += 1;
        }
    }
    if across >= breaks.max(1) {
        return Some(false);
    }
    if breaks >= 2 && across == 0 {
        return Some(true);
    }
    None
}

/// Upstream `_is_two_column_layout`.
fn two_column_base(blocks: &[&Block], image_size: Option<Size>) -> bool {
    if blocks.is_empty() {
        return false;
    }
    let page_width = image_size.or(blocks[0].image_size).unwrap_or((0, 0)).0 as f64;
    if page_width <= 0.0 {
        return false;
    }
    let candidates: Vec<&Block> =
        blocks.iter().copied().filter(|b| b.kind == "text" && !strip(&b.text).is_empty()).collect();
    if candidates.len() < 3 {
        let (mut left, mut right) = (0, 0);
        for b in blocks.iter().filter(|b| is_display_formula_like(b)) {
            let [x1, _, x2, _] = box_to_xyxy(&b.bbox);
            let center = (x1 + x2) / 2.0;
            if x2 - x1 >= page_width * 0.62 || crosses_page_midline(x1, x2, page_width) {
                continue;
            }
            if center < page_width * 0.46 {
                left += 1;
            } else if center > page_width * 0.54 {
                right += 1;
            }
        }
        return left >= 1 && right >= 1;
    }
    if has_repeated_midline_continuations(blocks, page_width) {
        return false;
    }
    let (mut wide, mut left, mut right) = (0usize, 0usize, 0usize);
    let mut right_candidates: Vec<&Block> = Vec::new();
    for &b in &candidates {
        let [x1, _, x2, _] = box_to_xyxy(&b.bbox);
        let center = (x1 + x2) / 2.0;
        if x2 - x1 >= page_width * 0.62 || crosses_page_midline(x1, x2, page_width) {
            wide += 1;
        } else if center < page_width * 0.46 {
            left += 1;
        } else if center > page_width * 0.54 {
            right += 1;
            right_candidates.push(b);
        }
    }
    if right_candidates.len() >= 3 {
        let numeric = right_candidates.iter().filter(|b| is_page_number_text(strip(&b.text))).count();
        if numeric as f64 / right_candidates.len() as f64 >= 0.65 {
            return false;
        }
    }
    // `int(len * 0.22)` truncates.
    if wide >= 2usize.max((candidates.len() as f64 * 0.22) as usize) {
        return false;
    }
    let has_center_display = blocks.iter().any(|b| {
        let [x1, _, x2, _] = box_to_xyxy(&b.bbox);
        is_display_formula_like(b) && crosses_page_midline(x1, x2, page_width)
    });
    if candidates.len() < 6 {
        if has_center_display && left >= 2 && right >= 1 && wide == 0 {
            return true;
        }
        return left >= 2 && right >= 2 && wide == 0;
    }
    left >= 3 && right >= 3
}

/// `_has_repeated_midline_continuations`: two or more single-column-grouped lines that run across
/// the middle of the page mean the page is one column.
fn has_repeated_midline_continuations(blocks: &[&Block], page_width: f64) -> bool {
    let content: Vec<&Block> = blocks.iter().copied().filter(|b| !strip(&b.text).is_empty()).collect();
    let lines = group_refs(&content, None, Some(false), false);
    let page_height = content
        .iter()
        .filter_map(|b| b.image_size.filter(|s| s.1 > 0).map(|s| s.1 as f64))
        .fold(0.0f64, pymax);
    let mut count = 0;
    for line in &lines {
        if line.len() < 2 {
            continue;
        }
        // The grouped line is already sorted by x1 (stable), as `sorted(line, key=x1)` would be.
        let ordered = line;
        let line_y2 = ordered.iter().map(|b| box_to_xyxy(&b.bbox)[3]).fold(f64::NEG_INFINITY, pymax);
        if page_height > 0.0 && line_y2 <= page_height * 0.1 {
            continue;
        }
        let line_x1 = box_to_xyxy(&ordered[0].bbox)[0];
        let line_x2 = box_to_xyxy(&ordered[ordered.len() - 1].bbox)[2];
        if line_x1 > page_width * 0.45 || line_x2 < page_width * 0.55 {
            continue;
        }
        let spans_midline = ordered.iter().any(|b| {
            let [x1, _, x2, _] = box_to_xyxy(&b.bbox);
            crosses_page_midline(x1, x2, page_width)
        });
        let mut gaps: Vec<f64> = Vec::new();
        for pair in ordered.windows(2) {
            let prev_x2 = box_to_xyxy(&pair[0].bbox)[2];
            let cur_x1 = box_to_xyxy(&pair[1].bbox)[0];
            if prev_x2 <= page_width * 0.55 && cur_x1 >= page_width * 0.45 {
                gaps.push(pymax(0.0, cur_x1 - prev_x2));
            }
        }
        let small_gap = !gaps.is_empty() && gaps[1..].iter().fold(gaps[0], |a, &g| pymax(a, g)) <= page_width * 0.003;
        if spans_midline || small_gap {
            count += 1;
            if count >= 2 {
                return true;
            }
        }
    }
    false
}

// ---------------------------------------------------------------------------------------------
// Line grouping (8.4)
// ---------------------------------------------------------------------------------------------

fn block_sort_key(b: &Block, two_column_layout: bool) -> [f64; 4] {
    let [x1, y1, _, _] = box_to_xyxy(&b.bbox);
    let column = if two_column_layout { block_column(b) } else { 0 };
    [b.page_index.unwrap_or(0) as f64, column as f64, y1, x1]
}

fn line_sort_key(line: &[&Block], two_column_layout: bool) -> [f64; 4] {
    let first = line[0];
    let [x1, y1, _, _] = box_to_xyxy(&union_box(line));
    let column = if two_column_layout { block_column(first) } else { 0 };
    [first.page_index.unwrap_or(0) as f64, column as f64, y1, x1]
}

fn same_layout_region(first: &Block, second: &Block, line_box: &Box4, two_column_layout: bool, strict_columns: bool) -> bool {
    // VisualTeX: in two columns an inline formula joins a line of the other column only when it
    // spans the page middle itself
    if two_column_layout
        && !strict_columns
        && block_column(first) != block_column(second)
        && (is_inline_formula_like(first) || is_inline_formula_like(second))
    {
        if let Some((w, _)) = first.image_size.or(second.image_size).filter(|s| s.0 > 0) {
            let middle = w as f64 / 2.0;
            let spans = [first, second].iter().any(|b| {
                let [x1, _, x2, _] = box_to_xyxy(&b.bbox);
                is_inline_formula_like(b) && x1 < middle && middle < x2
            });
            if !spans {
                return false;
            }
        }
    }
    if first.page_index.unwrap_or(0) != second.page_index.unwrap_or(0) {
        return false;
    }
    if !two_column_layout {
        return !(is_display_formula_like(first) || is_display_formula_like(second));
    }
    if strict_columns && (is_display_formula_like(first) || is_display_formula_like(second)) {
        return block_column(first) == block_column(second)
            && [first, second].iter().any(|b| b.kind == "text" && is_formula_label_text(strip(&b.text)));
    }
    if block_column(first) == block_column(second) {
        return true;
    }
    if strict_columns {
        return false;
    }
    if is_inline_formula_like(first) || is_inline_formula_like(second) {
        let Some((w, _)) = first.image_size.or(second.image_size).filter(|s| s.0 > 0) else { return false };
        let [lx1, _, lx2, _] = box_to_xyxy(line_box);
        let [sx1, _, sx2, _] = box_to_xyxy(&second.bbox);
        let gap = pymax(0.0, pymax(lx1, sx1) - pymin(lx2, sx2));
        return y_overlap_ratio(line_box, &second.bbox) >= 0.45 && gap <= w as f64 * 0.08;
    }
    false
}

fn group_refs<'a>(blocks: &[&'a Block], image_size: Option<Size>, two_column_layout: Option<bool>, strict_columns: bool) -> Vec<Vec<&'a Block>> {
    const Y_OVERLAP_THRESHOLD: f64 = 0.45;
    let two = two_column_layout.unwrap_or_else(|| two_column_refs(blocks, image_size));
    let mut sorted: Vec<&Block> = blocks.to_vec();
    sorted.sort_by(|a, b| cmp_keys(block_sort_key(a, two), block_sort_key(b, two)));
    let mut lines: Vec<Vec<&Block>> = Vec::new();
    for block in sorted {
        let mut best: Option<usize> = None;
        let mut best_overlap = 0.0;
        for (i, line) in lines.iter().enumerate() {
            let line_box = union_box(line);
            if !same_layout_region(line[0], block, &line_box, two, strict_columns) {
                continue;
            }
            let overlap = y_overlap_ratio(&line_box, &block.bbox);
            if overlap > best_overlap {
                best_overlap = overlap;
                best = Some(i);
            }
        }
        match best {
            Some(i) if best_overlap >= Y_OVERLAP_THRESHOLD => lines[i].push(block),
            _ => lines.push(vec![block]),
        }
    }
    // The line order uses each line's first block before the lines are sorted by x.
    lines.sort_by(|a, b| cmp_keys(line_sort_key(a, two), line_sort_key(b, two)));
    for line in &mut lines {
        line.sort_by(|a, b| fcmp(box_to_xyxy(&a.bbox)[0], box_to_xyxy(&b.bbox)[0]));
    }
    lines
}

// ---------------------------------------------------------------------------------------------
// Display formulas and line roles (8.5)
// ---------------------------------------------------------------------------------------------

/// `_is_display_formula_block(block, line, image_size)`.
fn is_display_formula_block(b: &Block, line_len: usize, image_size: Option<Size>) -> bool {
    if b.kind == "isolated" {
        return true;
    }
    if has_display_math_text(&b.text) {
        return true;
    }
    if !matches!(b.kind.as_str(), "formula" | "display_formula") {
        return false;
    }
    if line_len > 1 {
        return false;
    }
    let Some((w, _)) = image_size.filter(|s| s.0 > 0) else { return true };
    let [x1, _, x2, _] = box_to_xyxy(&b.bbox);
    x2 - x1 >= w as f64 * 0.35
}

fn display_line_refs(line: &[&Block], image_size: Option<Size>) -> bool {
    if line.is_empty() {
        return false;
    }
    if line.iter().any(|b| b.is_display == Some(true)) {
        return line.iter().all(|b| {
            b.is_display == Some(true)
                || matches!(b.kind.as_str(), "isolated" | "display_formula")
                || matches!(b.role.as_str(), "formula_anchor" | "formula_label")
        });
    }
    let is_formula = |b: &Block| matches!(b.kind.as_str(), "formula" | "isolated" | "display_formula") || b.source == "formula_rec";
    let formula: Vec<&Block> = line.iter().copied().filter(|b| is_formula(b)).collect();
    let non_formula =
        line.iter().filter(|b| !is_formula(b) && !matches!(b.role.as_str(), "formula_anchor" | "formula_label")).count();
    if formula.len() == 1 && non_formula == 0 {
        return is_display_formula_block(formula[0], 1, image_size);
    }
    if line.len() > 1 {
        return false;
    }
    is_display_formula_block(line[0], line.len(), image_size)
}

fn line_role_refs(line: &[&Block], image_size: Option<Size>) -> &'static str {
    if line.iter().all(|b| b.role == "formula_anchor") {
        return "formula_anchor";
    }
    if line.iter().all(|b| b.role == "formula_label") {
        return "formula_label";
    }
    if display_line_refs(line, image_size) {
        return "formula";
    }
    "paragraph"
}

/// Upstream `_LineInfo`.
struct LineInfo<'a> {
    blocks: Vec<&'a Block>,
    column: i64,
    role: &'static str,
    is_display: bool,
}

fn block_role(b: &Block, info: &LineInfo) -> String {
    if matches!(b.role.as_str(), "formula_anchor" | "formula_label") {
        return b.role.clone();
    }
    if matches!(b.kind.as_str(), "isolated" | "display_formula") || info.is_display {
        return "formula".to_string();
    }
    if matches!(b.kind.as_str(), "formula" | "embedding" | "inline_formula") {
        return "formula".to_string();
    }
    if info.role.is_empty() { "paragraph" } else { info.role }.to_string()
}

/// `annotate_blocks(blocks, image_size=..., page_index=None, native_two_columns=None)`: groups the
/// blocks into lines and fills `image_size`, `line_id`, `reading_order`, `is_display`, `role`,
/// `column` and `confidence_flags` (`low_score` below 0.55). Blocks come out in reading order.
pub fn annotate_blocks(blocks: &[Block], image_size: Option<Size>) -> Vec<Block> {
    let seeded: Vec<Block> = blocks
        .iter()
        .map(|b| {
            let mut b = b.clone();
            if b.image_size.is_none() {
                b.image_size = image_size;
            }
            b
        })
        .collect();
    let refs: Vec<&Block> = seeded.iter().collect();
    let two = two_column_refs(&refs, image_size);
    let lines = group_refs(&refs, image_size, Some(two), false);
    let infos: Vec<LineInfo> = lines
        .into_iter()
        .map(|line| {
            let bbox = union_box(&line);
            LineInfo {
                column: line_column(&line, &bbox, two),
                is_display: display_line_refs(&line, image_size),
                role: line_role_refs(&line, image_size),
                blocks: line,
            }
        })
        .collect();
    let mut out = Vec::with_capacity(seeded.len());
    let mut reading_order = 0i64;
    for (line_id, info) in infos.iter().enumerate() {
        for &b in &info.blocks {
            let mut set: std::collections::BTreeSet<String> = b.confidence_flags.iter().cloned().collect();
            if b.score < 0.55 {
                set.insert("low_score".to_string());
            }
            let mut n = b.clone();
            n.line_id = Some(b.line_id.unwrap_or(line_id as i64));
            n.reading_order = Some(b.reading_order.unwrap_or(reading_order));
            n.is_display = Some(if matches!(b.role.as_str(), "formula_anchor" | "formula_label") {
                false
            } else {
                b.is_display.unwrap_or(info.is_display)
            });
            n.role = if b.role.is_empty() { block_role(b, info) } else { b.role.clone() };
            n.column = Some(b.column.unwrap_or(info.column));
            n.confidence_flags = set.into_iter().collect();
            out.push(n);
            reading_order += 1;
        }
    }
    out
}

// ---------------------------------------------------------------------------------------------
// Conflict resolution (8.3)
// ---------------------------------------------------------------------------------------------

fn is_formula_adjacent(b: &Block, formulas: &[&Block], image_size: Option<Size>) -> bool {
    let [bx1, by1, bx2, by2] = box_to_xyxy(&b.bbox);
    let block_height = pymax(1.0, by2 - by1);
    let block_center_x = (bx1 + bx2) / 2.0;
    let page_width = image_size.filter(|s| s.0 > 0).map_or(0.0, |s| s.0 as f64);
    for f in formulas {
        let [fx1, fy1, fx2, fy2] = box_to_xyxy(&f.bbox);
        let vertical_gap = pymax(0.0, pymax(fy1 - by2, by1 - fy2));
        let overlaps_y = y_overlap_ratio(&b.bbox, &f.bbox) >= 0.15;
        let overlaps_x = pymax(0.0, pymin(bx2, fx2) - pymax(bx1, fx1)) >= pymin(bx2 - bx1, fx2 - fx1) * 0.1;
        let center_close = page_width > 0.0 && (block_center_x - (fx1 + fx2) / 2.0).abs() <= page_width * 0.16;
        let horizontal_gap = pymin((bx2 - fx1).abs(), (fx2 - bx1).abs());
        let beside = page_width > 0.0 && horizontal_gap <= page_width * 0.06;
        if vertical_gap <= block_height * 2.2 && (overlaps_x || center_close || beside) {
            return true;
        }
        if overlaps_y && (overlaps_x || beside) {
            return true;
        }
    }
    false
}

fn is_text_swallowed_by_formula(b: &Block, formulas: &[&Block]) -> bool {
    let text = strip(&b.text);
    if text.is_empty() {
        return true;
    }
    if is_formula_anchor_text(text) || is_formula_label_text(text) {
        return false;
    }
    formulas.iter().any(|f| overlap_ratio(&b.bbox, &f.bbox) >= 0.82)
}

/// `resolve_formula_text_conflicts(blocks, image_size)`: tags short text next to a formula as a
/// label (`(1)`) or anchor (`where`) and drops text that a formula covers (>= 82 % of its area).
fn resolve_conflicts_base(blocks: &[Block], image_size: Option<Size>) -> Vec<Block> {
    let formulas: Vec<&Block> = blocks.iter().filter(|b| is_conflict_formula(b)).collect();
    if formulas.is_empty() {
        return blocks.to_vec();
    }
    let mut out = Vec::with_capacity(blocks.len());
    for b in blocks {
        if is_conflict_formula(b) || b.kind != "text" {
            out.push(b.clone());
            continue;
        }
        let text = strip(&b.text);
        let adjacent = is_formula_adjacent(b, &formulas, image_size);
        if is_formula_label_text(text) && adjacent {
            let mut n = b.clone();
            if n.role.is_empty() {
                n.role = "formula_label".into();
            }
            out.push(n);
            continue;
        }
        if is_formula_anchor_text(text) && adjacent {
            let mut n = b.clone();
            if n.role.is_empty() {
                n.role = "formula_anchor".into();
            }
            out.push(n);
            continue;
        }
        if is_text_swallowed_by_formula(b, &formulas) {
            continue;
        }
        out.push(b.clone());
    }
    out
}

/// Upstream `resolve_formula_text_conflicts` ([`resolve_conflicts_base`]), then VisualTeX's rules, in
/// this order:
/// - text like `(1)`, `(2.7)` or `（3a）` with no role, beside a display formula's right edge (at
///   least half its height overlapping it, starting no more than a quarter of its height left of
///   the formula's right edge) becomes a `formula_label`;
/// - `[]`, `()`, `||` or `|` as text touching a display formula on its line is dropped, and so is one
///   Latin letter touching a display's left edge (a misread bracket);
/// - a `formula_label` left of the nearest formula on its line is a list number: no role;
/// - a display formula with (non-label, at least 2 characters) text ending just left of it on its
///   line becomes inline (`embedding`).
pub fn resolve_formula_text_conflicts(blocks: &[Block], image_size: Option<Size>) -> Vec<Block> {
    let resolved = resolve_conflicts_base(blocks, image_size);
    static PAREN_LABEL: OnceLock<Regex> = OnceLock::new();
    static BRACKETS: OnceLock<Regex> = OnceLock::new();
    let paren_label = PAREN_LABEL.get_or_init(|| Regex::new(r"^[\(（]\s*\d{1,4}(?:[.\-]\d{1,4})*[a-z]?\s*[\)）]$").unwrap());
    let brackets = BRACKETS.get_or_init(|| Regex::new(r"^(?:\[\]|\(\)|\|\||\|)$").unwrap());
    let overlap = |a: [f64; 4], b: [f64; 4]| pymin(a[3], b[3]) - pymax(a[1], b[1]);
    let displays: Vec<[f64; 4]> =
        resolved.iter().filter(|b| matches!(b.kind.as_str(), "isolated" | "display_formula")).map(|b| box_to_xyxy(&b.bbox)).collect();
    let formulas: Vec<[f64; 4]> = resolved.iter().filter(|b| b.source == "formula_rec").map(|b| box_to_xyxy(&b.bbox)).collect();
    let mut out: Vec<Block> = Vec::with_capacity(resolved.len());
    for b in resolved {
        if b.kind != "text" {
            out.push(b);
            continue;
        }
        let t = box_to_xyxy(&b.bbox);
        let h = pymax(1.0, t[3] - t[1]);
        let text = strip(&b.text).to_string();
        let text = text.as_str();
        if brackets.is_match(text)
            && displays.iter().any(|f| pymin((t[2] - f[0]).abs(), (f[2] - t[0]).abs()) <= 0.5 * h && overlap(t, *f) > 0.5 * h)
        {
            continue;
        }
        // one Latin letter touching a display formula's left edge: a misread bracket or rule, not text
        let lone_letter = text.chars().count() == 1 && text.chars().all(|ch| ch.is_ascii_alphabetic());
        if lone_letter && displays.iter().any(|f| (f[0] - t[2]).abs() <= 0.5 * h && overlap(t, *f) > 0.5 * h) {
            continue;
        }
        let mut b = b;
        if b.role.is_empty() && paren_label.is_match(text) && displays.iter().any(|f| overlap(t, *f) >= 0.5 * h && t[0] >= f[2] - 0.25 * h) {
            b.role = "formula_label".into();
        } else if b.role == "formula_label" {
            let center = (t[0] + t[2]) / 2.0;
            let nearest = formulas
                .iter()
                .filter(|f| overlap(t, **f) > 0.0)
                .min_by(|a, c| (((a[0] + a[2]) / 2.0) - center).abs().total_cmp(&(((c[0] + c[2]) / 2.0) - center).abs()));
            if let Some(f) = nearest {
                if center < (f[0] + f[2]) / 2.0 {
                    b.role = String::new();
                }
            }
        }
        out.push(b);
    }
    let texts: Vec<[f64; 4]> = out
        .iter()
        .filter(|b| b.kind == "text" && !matches!(b.role.as_str(), "formula_label" | "formula_anchor") && strip(&b.text).chars().count() >= 2)
        .map(|b| box_to_xyxy(&b.bbox))
        .collect();
    for b in out.iter_mut().filter(|b| b.kind == "isolated") {
        let f = box_to_xyxy(&b.bbox);
        let inline = texts.iter().any(|t| {
            let th = pymax(1.0, t[3] - t[1]);
            t[2] <= f[0] + 0.5 * th && f[0] - t[2] <= 2.5 * th && overlap(*t, f) >= 0.6 * th
        });
        if inline {
            b.kind = "embedding".into();
        }
    }
    out
}

// ---------------------------------------------------------------------------------------------
// Text output (8.7)
// ---------------------------------------------------------------------------------------------

/// `merge_blocks_text(blocks)`: regroups the blocks (page size taken from the first block), wraps
/// display formulas in `$$\n...\n$$` on their own paragraph and inline (`embedding`) formulas in
/// ` $...$ `.
pub fn merge_blocks_text(blocks: &[Block]) -> String {
    let refs: Vec<&Block> = blocks.iter().collect();
    let lines = group_refs(&refs, None, None, false);
    let mut line_texts: Vec<String> = Vec::new();
    for line in &lines {
        let mut parts: Vec<String> = Vec::new();
        let mut has_isolated = false;
        for b in line {
            let text = strip(&b.text);
            if text.is_empty() {
                continue;
            }
            if b.is_display == Some(true) || b.kind == "isolated" {
                has_isolated = true;
                parts.push(format!("$$\n{text}\n$$"));
            } else if b.kind == "embedding" {
                parts.push(format!(" ${text}$ "));
            } else {
                parts.push(text.to_string());
            }
        }
        let joined = smart_join(&parts);
        let merged = strip(&joined);
        if !merged.is_empty() {
            line_texts.push(if has_isolated { format!("\n{merged}\n") } else { merged.to_string() });
        }
    }
    let mut text = line_texts.join("\n");
    while text.contains("\n\n\n") {
        text = text.replace("\n\n\n", "\n\n");
    }
    strip(&text).to_string()
}

/// The output lines of [`merge_blocks_text`], one entry per line it writes, in the same order:
/// the same grouping, blocks with empty (stripped) text dropped, lines left empty dropped. VisualTeX uses it to build one LaTeX row per
/// line of the merged text without re-parsing the Markdown.
pub fn merged_text_lines(blocks: &[Block]) -> Vec<Vec<&Block>> {
    let refs: Vec<&Block> = blocks.iter().collect();
    let lines = group_refs(&refs, None, None, false);
    let mut out = Vec::new();
    for line in &lines {
        let kept: Vec<&Block> = line.iter().copied().filter(|b| !strip(&b.text).is_empty()).collect();
        if !kept.is_empty() {
            out.push(kept);
        }
    }
    out
}

