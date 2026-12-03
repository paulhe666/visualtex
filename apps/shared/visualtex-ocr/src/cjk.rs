//! VisualTeX: Chinese inside a formula (`\text{当 } x \geq 0 \text{ 时}`, `F_{\text{合}}`, `\frac{\text{路程}}{\text{时间}}`).
//!
//! The formula recogniser's vocabulary (1200 tokens) holds no Chinese character, so it reads one as
//! look-alike symbols, and the garbage often breaks the math next to it. Measured on 30 formulas
//! with Chinese at two resolutions (quality/cases_cjk.py, user 2026-11-30 "test all options"):
//! whole-formula reading 1/30 correct; cutting the formula at the Chinese 17/30 (scripts and short
//! pieces break); one placeholder glyph per run 22-28/30; one placeholder per character 26-29/30;
//! a star per character, then a box per character when the star reading does not fit, 28-29/30.
//!
//! The steps: the text detector finds text boxes in the formula image; each box is cut at blank
//! columns and rows into ink segments (pieces of a neighbouring line cut by the box edge dropped);
//! the text recogniser reads each segment and gives every character's centre; Chinese characters
//! are mapped onto the segment's ink and joined into runs. Each character is painted over with a
//! placeholder glyph, the formula is read, and the placeholder tokens are replaced by
//! `\text{run}` in reading order. When the tokens do not match the runs, the next glyph is tried,
//! then the plain reading is kept.

use std::collections::BTreeSet;
use std::sync::LazyLock;

use ndarray::{Array2, Array3, ArrayView2, ArrayView3};
use regex::Regex;

use crate::text_rec::{RecChar, TextRecognizer};
use crate::Result;

/// A run of Chinese characters, `[x1, x2) x [y1, y2)` in image pixels.
#[derive(Clone, Debug, PartialEq)]
pub struct Region {
    pub x1: usize,
    pub y1: usize,
    pub x2: usize,
    pub y2: usize,
    pub text: String,
}

impl Region {
    /// How many placeholders [`paint_with`] draws for the region: one per character. (One for every
    /// region read much worse, 68 against 100 of 200; one for runs at script size found too few of
    /// them by size, 106 against 107; mixed bench, 2026-12-02.)
    pub fn marks(&self) -> usize {
        self.text.chars().count().max(1)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Glyph {
    Star,
    Square,
}

/// The order the glyphs are tried in.
pub const GLYPHS: [Glyph; 2] = [Glyph::Star, Glyph::Square];

const MIN_CONF: f64 = 0.6;
/// A weaker character joins when a neighbour in the same segment is accepted.
const WEAK_CONF: f64 = 0.25;
/// Shapes math symbols are read as (`+` as 十, `=` as 二, a box as 口): alone in a segment they
/// need a near-certain reading.
const CONFUSABLE: &str = "一二三十口日丨丶八人入工土干于〇卜匚冂凵乙几儿冖亠丿乛";
const PAD: usize = 3;

pub fn is_ideograph(c: char) -> bool {
    matches!(c, '\u{3400}'..='\u{4DBF}' | '\u{4E00}'..='\u{9FFF}')
}

/// Glyph-size places that may hold a Chinese character the text detector gave no box of its own (a
/// lone character in a script, `t_{初}`): single ink pieces, roughly square, between script size and a
/// little over glyph size. `(x1, y1, x2, y2)` padded by a pixel; the recogniser decides. Used only
/// where nothing else found a character (see [`find_regions`]).
pub fn glyph_candidates(rgb: ArrayView3<u8>) -> Vec<(usize, usize, usize, usize)> {
    let ink = ink_mask(rgb);
    let (h, w) = ink.dim();
    let (labels, n) = crate::ink::label8(&ink);
    let n = n as usize;
    let mut bb = vec![[usize::MAX, usize::MAX, 0usize, 0usize]; n + 1];
    for y in 0..h {
        for x in 0..w {
            let l = labels[[y, x]] as usize;
            if l != 0 {
                let b = &mut bb[l];
                b[0] = b[0].min(x);
                b[1] = b[1].min(y);
                b[2] = b[2].max(x + 1);
                b[3] = b[3].max(y + 1);
            }
        }
    }
    let mut heights: Vec<usize> = bb[1..].iter().map(|b| b[3] - b[1]).filter(|&v| v >= 3).collect();
    if heights.is_empty() {
        return Vec::new();
    }
    heights.sort_unstable();
    let scale = heights[heights.len() * 3 / 4].max(6) as f64;
    let glyph_sized = |b: &[usize; 4]| {
        let (cw, ch) = ((b[2] - b[0]) as f64, (b[3] - b[1]) as f64);
        ch >= 0.45 * scale && ch <= 1.3 * scale && cw >= 0.6 * ch && cw <= 1.6 * ch
    };
    let pad = |b: &[usize; 4]| (b[0].saturating_sub(1), b[1].saturating_sub(1), (b[2] + 1).min(w), (b[3] + 1).min(h));
    let mut single = Vec::new();
    for b in &bb[1..] {
        let p = pad(b);
        if glyph_sized(b) && !single.contains(&p) {
            single.push(p);
        }
    }
    single
}

/// Ink pixels: the shared definition ([`crate::prep::ink`], Sauvola's adaptive threshold).
pub fn ink_mask(rgb: ArrayView3<u8>) -> Array2<bool> {
    crate::prep::ink(rgb)
}

/// `[start, end)` of the true runs.
fn runs(flags: &[bool]) -> Vec<(usize, usize)> {
    let mut out = Vec::new();
    let mut start = None;
    for (i, &f) in flags.iter().chain(std::iter::once(&false)).enumerate() {
        match (f, start) {
            (true, None) => start = Some(i),
            (false, Some(s)) => {
                out.push((s, i));
                start = None;
            }
            _ => {}
        }
    }
    out
}

/// Runs with gaps shorter than `gap_min` closed.
fn bands(flags: &[bool], gap_min: usize) -> Vec<(usize, usize)> {
    let mut out: Vec<(usize, usize)> = Vec::new();
    for (a, b) in runs(flags) {
        match out.last_mut() {
            Some(last) if a - last.1 < gap_min => last.1 = b,
            _ => out.push((a, b)),
        }
    }
    out
}

/// Rows of `[y1, y2) x [x1, x2)` holding ink.
fn rows_any(ink: ArrayView2<bool>, y1: usize, y2: usize, x1: usize, x2: usize) -> Vec<bool> {
    (y1..y2).map(|y| (x1..x2).any(|x| ink[[y, x]])).collect()
}

fn cols_any(ink: ArrayView2<bool>, y1: usize, y2: usize, x1: usize, x2: usize) -> Vec<bool> {
    (x1..x2).map(|x| (y1..y2).any(|y| ink[[y, x]])).collect()
}

fn py_round(v: f64) -> usize {
    v.round_ties_even().max(0.0) as usize
}

/// XY cut of a text box into ink segments `(x1, y1, x2, y2)`. Row bands touching the text box's
/// own edge and much lower than the tallest are pieces of a neighbouring line and are dropped.
fn segments(ink: ArrayView2<bool>, b: (usize, usize, usize, usize), depth: usize, edge: (usize, usize), out: &mut Vec<(usize, usize, usize, usize)>) {
    let (x1, y1, x2, y2) = b;
    let rows = rows_any(ink, y1, y2, x1, x2);
    let Some(first) = rows.iter().position(|&v| v) else { return };
    let last = rows.iter().rposition(|&v| v).unwrap();
    let g = (last - first + 1) as f64;
    let col_gap = py_round(0.2 * g.min(40.0)).max(3);
    let row_gap = py_round(0.12 * g.min(40.0)).max(3);
    for (a, bb) in bands(&cols_any(ink, y1, y2, x1, x2), col_gap) {
        let row_bands = bands(&rows_any(ink, y1, y2, x1 + a, x1 + bb), row_gap);
        let Some(tall) = row_bands.iter().map(|(d, e)| e - d).max() else { continue };
        let keep: Vec<(usize, usize)> = row_bands
            .iter()
            .copied()
            .filter(|&(d, e)| !((y1 + d == edge.0 || y1 + e == edge.1) && ((e - d) as f64) < 0.5 * tall as f64))
            .collect();
        if keep.is_empty() {
            continue;
        }
        if keep.len() > 1 && depth < 3 {
            for &(d, e) in &keep {
                segments(ink, (x1 + a, y1 + d, x1 + bb, y1 + e), depth + 1, edge, out);
            }
            continue;
        }
        let (d, e) = (keep[0].0, keep[keep.len() - 1].1);
        if keep.len() < row_bands.len() && depth < 3 {
            segments(ink, (x1 + a, y1 + d, x1 + bb, y1 + e), depth + 1, edge, out);
            continue;
        }
        let cols = cols_any(ink, y1 + d, y1 + e, x1 + a, x1 + bb);
        let c0 = cols.iter().position(|&v| v).unwrap_or(0);
        let c1 = cols.iter().rposition(|&v| v).map_or(cols.len(), |v| v + 1);
        out.push((x1 + a + c0, y1 + d, x1 + a + c1, y1 + e));
    }
}

#[derive(Clone, Debug)]
struct Char {
    x1: usize,
    y1: usize,
    x2: usize,
    y2: usize,
    text: String,
    conf: f64,
    seg: usize,
    idx: usize,
    /// found in a text box or a cluster, not only in a fallback piece
    primary: bool,
}

/// Chinese runs in `rgb`, reading order (lines top to bottom, left to right). `boxes`: the text
/// detector's boxes on `rgb` as `(x1, y1, x2, y2)`. `fallback`: places read last; a character found
/// only there needs a near-certain reading and never displaces one found in `boxes` (read alone, the
/// characters of a word beat the word's reading and split it: mixed bench 96 against 111).
pub fn find_regions(rgb: ArrayView3<u8>, boxes: &[(usize, usize, usize, usize)], fallback: &[(usize, usize, usize, usize)], rec: &mut TextRecognizer) -> Result<Vec<Region>> {
    let ink = ink_mask(rgb);
    let mut cache: std::collections::HashMap<(usize, usize, usize, usize), Vec<RecChar>> = Default::default();
    let first = find_with_ink(rgb, ink.view(), boxes, fallback, rec, &mut cache)?;
    if first.is_empty() {
        return Ok(first);
    }
    // Long horizontal strokes (fraction bars, arrows, over- and underlines) are no part of a
    // character: a Chinese stroke is at most about one em long.
    let mut heights: Vec<usize> = first.iter().map(|r| r.y2 - r.y1).collect();
    heights.sort_unstable();
    let em = if heights.len() % 2 == 1 {
        heights[heights.len() / 2] as f64
    } else {
        (heights[heights.len() / 2 - 1] + heights[heights.len() / 2]) as f64 / 2.0
    };
    let min_len = py_round(1.4 * em).max(8);
    let (h, w) = ink.dim();
    let mut cleaned = ink.clone();
    let mut any_line = false;
    for y in 0..h {
        for (a, b) in runs(&(0..w).map(|x| ink[[y, x]]).collect::<Vec<_>>()) {
            if b - a >= min_len {
                any_line = true;
                for x in a..b {
                    cleaned[[y, x]] = false;
                }
            }
        }
    }
    if !any_line {
        return Ok(first);
    }
    // (a segment the strokes did not touch is the same crop: its reading is taken from the first pass)
    find_with_ink(rgb, cleaned.view(), boxes, fallback, rec, &mut cache)
}

/// Whether any of the text detector's boxes, each read whole, holds a Chinese character read with
/// [`MIN_CONF`]: the cheap test before the boxes are cut into segments and read one by one (on a
/// formula without Chinese that reading took most of the time).
pub fn any_chinese(rgb: ArrayView3<u8>, boxes: &[(usize, usize, usize, usize)], rec: &mut TextRecognizer) -> Result<bool> {
    let (h0, w0, _) = rgb.dim();
    let crops: Vec<Array3<u8>> = boxes
        .iter()
        .filter(|b| b.2 > b.0 + 2 && b.3 > b.1 + 2)
        .map(|&(x1, y1, x2, y2)| {
            let (a, b) = (x1.saturating_sub(PAD), y1.saturating_sub(PAD));
            let (c, d) = ((x2 + PAD).min(w0), (y2 + PAD).min(h0));
            Array3::from_shape_fn((d - b, c - a, 3), |(y, x, k)| rgb[[b + y, a + x, 2 - k]])
        })
        .collect();
    if crops.is_empty() {
        return Ok(false);
    }
    Ok(rec.recognize_chars(&crops)?.iter().flatten().any(|c| c.conf >= MIN_CONF && c.text.chars().next().is_some_and(is_ideograph)))
}

/// Fallback characters need this reading.
const FALLBACK_CONF: f64 = 0.9;

type ReadCache = std::collections::HashMap<(usize, usize, usize, usize), Vec<RecChar>>;

/// Readings of `segs` through `cache` (read in one batch when missing).
fn read_segments(rgb: ArrayView3<u8>, segs: &[(usize, usize, usize, usize)], rec: &mut TextRecognizer, cache: &mut ReadCache) -> Result<Vec<Vec<RecChar>>> {
    let (h0, w0, _) = rgb.dim();
    let missing: Vec<(usize, usize, usize, usize)> = segs.iter().copied().filter(|s| !cache.contains_key(s)).collect();
    if !missing.is_empty() {
        let crops: Vec<Array3<u8>> = missing
            .iter()
            .map(|&(x1, y1, x2, y2)| {
                let (a, b) = (x1.saturating_sub(PAD), y1.saturating_sub(PAD));
                let (c, d) = ((x2 + PAD).min(w0), (y2 + PAD).min(h0));
                // the recogniser takes BGR crops
                Array3::from_shape_fn((d - b, c - a, 3), |(y, x, k)| rgb[[b + y, a + x, 2 - k]])
            })
            .collect();
        for (s, r) in missing.into_iter().zip(rec.recognize_chars(&crops)?) {
            cache.insert(s, r);
        }
    }
    Ok(segs.iter().map(|s| cache[s].clone()).collect())
}

fn find_with_ink(rgb: ArrayView3<u8>, ink: ArrayView2<bool>, boxes: &[(usize, usize, usize, usize)], fallback: &[(usize, usize, usize, usize)], rec: &mut TextRecognizer, cache: &mut ReadCache) -> Result<Vec<Region>> {
    let (h0, w0, _) = rgb.dim();
    let mut segs: Vec<(usize, usize, usize, usize)> = Vec::new();
    let mut primary_segs = 0;
    for (bi, &(x1, y1, x2, y2)) in boxes.iter().chain(fallback).enumerate() {
        if bi == boxes.len() {
            primary_segs = segs.len();
        }
        let (x2, y2) = (x2.min(w0), y2.min(h0));
        if x2 < x1 + 3 || y2 < y1 + 3 {
            continue;
        }
        let mut found = Vec::new();
        segments(ink, (x1, y1, x2, y2), 0, (y1, y2), &mut found);
        for s in found {
            if !segs.contains(&s) {
                segs.push(s);
            }
        }
    }
    if fallback.is_empty() {
        primary_segs = segs.len();
    }
    if segs.is_empty() {
        return Ok(Vec::new());
    }
    // every segment its own input: packed side by side into strips, small segments were lost
    // (2026-12-02: `mv_{末}` read empty in a strip, `m v 末` alone)
    let mut read = read_segments(rgb, &segs[..primary_segs], rec, cache)?;
    // the fallback places are read only where the other places found Chinese: in a formula without
    // any, reading every glyph-size piece took 40 % of the time (Kardar, 2026-12-03)
    let found_chinese = read.iter().flatten().any(|c| c.conf >= MIN_CONF && c.text.chars().next().is_some_and(is_ideograph));
    if found_chinese && primary_segs < segs.len() {
        read.extend(read_segments(rgb, &segs[primary_segs..], rec, cache)?);
    } else {
        segs.truncate(primary_segs);
    }
    let confusable: Vec<char> = CONFUSABLE.chars().collect();
    let mut chars: Vec<Char> = Vec::new();
    for (si, (&s, flat)) in segs.iter().zip(&read).enumerate() {
        let primary = si < primary_segs;
        let is_cjk = |c: &RecChar| c.text.chars().next().is_some_and(is_ideograph);
        if !flat.iter().any(is_cjk) {
            continue;
        }
        let sx1 = s.0.saturating_sub(PAD);
        let clusters: Vec<(usize, usize)> = runs(&cols_any(ink, s.1, s.3, s.0, s.2)).into_iter().map(|(a, b)| (s.0 + a, s.0 + b)).collect();
        if clusters.is_empty() {
            continue;
        }
        let n_ideo = flat.iter().filter(|c| is_cjk(c)).count();
        let mut accepted = BTreeSet::new();
        for (idx, c) in flat.iter().enumerate() {
            let lone_confusable = n_ideo == 1 && c.text.chars().next().is_some_and(|ch| confusable.contains(&ch)) && c.conf < 0.97;
            let sure = if primary { c.conf >= MIN_CONF } else { c.conf >= FALLBACK_CONF };
            if is_cjk(c) && sure && !lone_confusable {
                accepted.insert(idx);
            }
        }
        let strong = accepted.clone();
        for (idx, c) in flat.iter().enumerate() {
            let next_to = (idx > 0 && strong.contains(&(idx - 1))) || strong.contains(&(idx + 1));
            if primary && !accepted.contains(&idx) && is_cjk(c) && c.conf >= WEAK_CONF && next_to {
                accepted.insert(idx);
            }
        }
        let segh = (s.3 - s.1) as f64;
        for &idx in &accepted {
            let c = &flat[idx];
            let cx = sx1 as f64 + c.x;
            // the glyph height: ink rows in a narrow window around the centre
            let wa = (cx - 0.15 * segh).max(s.0 as f64) as usize;
            let wb = ((cx + 0.15 * segh + 1.0).min(s.2 as f64) as usize).max(wa);
            let rr = rows_any(ink, s.1, s.3, wa, wb);
            let (Some(r0), Some(r1)) = (rr.iter().position(|&v| v), rr.iter().rposition(|&v| v)) else { continue };
            let gh = (r1 - r0 + 1) as f64;
            let (lo, hi) = (cx - 0.6 * gh, cx + 0.6 * gh);
            // (columns within the character's own rows instead of the segment's height fixed T_{临} but
            // read worse overall: 103 against 107 of 200, 2026-12-02)
            let mut parts: Vec<(usize, usize)> = Vec::new();
            for &(a, b) in &clusters {
                let mid = (a + b) as f64 / 2.0;
                if (b - a) as f64 > 1.5 * gh {
                    // several glyphs run together: the window's share
                    let (a2, b2) = (a.max(lo.max(0.0) as usize), b.min(hi.max(0.0) as usize + 1));
                    if b2 > a2 {
                        parts.push((a2, b2));
                    }
                } else if lo <= mid && mid <= hi {
                    parts.push((a, b));
                }
            }
            // an ink cluster that also holds a neighbouring non-Chinese glyph's centre (a subscript
            // tucked under its base: `F_{合}`) is cut at the midpoint between the two centres
            let neighbour = |j: usize| (!is_cjk(&flat[j])).then(|| sx1 as f64 + flat[j].x);
            let left = if idx > 0 { neighbour(idx - 1) } else { None };
            let right = flat.get(idx + 1).and_then(|_| neighbour(idx + 1));
            let parts: Vec<(usize, usize)> = parts
                .into_iter()
                .map(|(mut a, mut b)| {
                    if let Some(nx) = left.filter(|&nx| (a as f64) <= nx && nx < b as f64) {
                        a = a.max(((nx + cx) / 2.0).ceil() as usize);
                    }
                    if let Some(nx) = right.filter(|&nx| (a as f64) <= nx && nx < b as f64) {
                        b = b.min(((cx + nx) / 2.0).floor() as usize);
                    }
                    (a, b)
                })
                .filter(|(a, b)| b > a)
                .collect();
            if parts.is_empty() {
                continue;
            }
            let rx1 = parts.iter().map(|p| p.0).min().unwrap();
            let rx2 = parts.iter().map(|p| p.1).max().unwrap();
            // (Trimming edge columns whose ink reaches past the character's rows, meant for a base
            // letter touching its script, `I_{副}`, cut the characters' own radicals: 吨 代 内; mixed
            // 117 against 118, Kardar 730 against 733, 2026-12-02.)
            // rows: the tallest ink band, small gaps inside a glyph closed
            let rb = bands(&rows_any(ink, s.1, s.3, rx1, rx2), ((0.15 * gh) as usize).max(2));
            let Some(&(d, e)) = rb.iter().reduce(|best, x| if x.1 - x.0 > best.1 - best.0 { x } else { best }) else { continue };
            chars.push(Char { x1: rx1, y1: s.1 + d, x2: rx2, y2: s.1 + e, text: c.text.clone(), conf: c.conf, seg: si, idx, primary });
        }
    }
    // overlapping text boxes (and a piece of a character read on its own) read a glyph twice: one
    // character per place, the surest reading (fallback places last); the overlap counts against
    // the smaller box
    chars.sort_by(|a, b| b.primary.cmp(&a.primary).then(b.conf.partial_cmp(&a.conf).unwrap_or(std::cmp::Ordering::Equal)));
    let mut kept: Vec<Char> = Vec::new();
    for c in chars {
        let area = ((c.x2 - c.x1) * (c.y2 - c.y1)) as f64;
        let overlaps = kept.iter().any(|k| {
            let iw = c.x2.min(k.x2).saturating_sub(c.x1.max(k.x1));
            let ih = c.y2.min(k.y2).saturating_sub(c.y1.max(k.y1));
            (iw * ih) as f64 > 0.4 * area.min(((k.x2 - k.x1) * (k.y2 - k.y1)) as f64)
        });
        if !overlaps {
            kept.push(c);
        }
    }
    // runs: left to right, a character joins the run it follows in its segment or touches on its line
    // (by place, not by segment order: characters may come from several sources)
    kept.sort_by_key(|c| (c.x1, c.y1));
    let mut regions: Vec<(Region, usize, usize)> = Vec::new(); // region, segment, last index
    for c in kept {
        let joined = regions.iter_mut().find(|(p, seg, last)| {
            let same = *seg == c.seg && c.idx == *last + 1;
            let ov = c.y2.min(p.y2) as i64 - c.y1.max(p.y1) as i64;
            let (hp, hc) = (p.y2 - p.y1, c.y2 - c.y1);
            let gap = c.x1 as i64 - p.x2 as i64;
            let touch = ov as f64 > 0.5 * hp.min(hc) as f64 && gap >= -2 && gap as f64 <= 0.3 * hp.max(hc) as f64;
            same || touch
        });
        if let Some((p, seg, last)) = joined {
            p.x1 = p.x1.min(c.x1);
            p.y1 = p.y1.min(c.y1);
            p.x2 = p.x2.max(c.x2);
            p.y2 = p.y2.max(c.y2);
            p.text.push_str(&c.text);
            *seg = c.seg;
            *last = c.idx;
            continue;
        }
        regions.push((Region { x1: c.x1, y1: c.y1, x2: c.x2, y2: c.y2, text: c.text }, c.seg, c.idx));
    }
    Ok(reading_order(regions.into_iter().map(|r| r.0).collect()))
}

/// Lines = regions chained by vertical overlap (a superscript joins its line; the rows of a
/// `cases` stay apart), top to bottom; in a line left to right, and of two regions above each
/// other (numerator, denominator) the upper first.
fn reading_order(regions: Vec<Region>) -> Vec<Region> {
    let n = regions.len();
    let mut line: Vec<usize> = (0..n).collect();
    fn root(line: &mut [usize], mut i: usize) -> usize {
        while line[i] != i {
            line[i] = line[line[i]];
            i = line[i];
        }
        i
    }
    for i in 0..n {
        for j in i + 1..n {
            let (a, b) = (&regions[i], &regions[j]);
            if a.y1.max(b.y1) < a.y2.min(b.y2) {
                let (ri, rj) = (root(&mut line, i), root(&mut line, j));
                line[ri] = rj;
            }
        }
    }
    let mut groups: Vec<Vec<usize>> = Vec::new();
    let mut keys: Vec<usize> = Vec::new();
    for i in 0..n {
        let r = root(&mut line, i);
        match keys.iter().position(|&k| k == r) {
            Some(p) => groups[p].push(i),
            None => {
                keys.push(r);
                groups.push(vec![i]);
            }
        }
    }
    groups.sort_by_key(|g| g.iter().map(|&i| regions[i].y1).min().unwrap_or(0));
    let mut out = Vec::with_capacity(n);
    for mut g in groups {
        g.sort_by_key(|&i| (regions[i].x1, regions[i].y1));
        for k in 1..g.len() {
            let mut j = k;
            while j > 0 {
                let (a, b) = (&regions[g[j - 1]], &regions[g[j]]);
                let ov = a.x2.min(b.x2).saturating_sub(a.x1.max(b.x1)) as f64;
                let narrow = (a.x2 - a.x1).min(b.x2 - b.x1) as f64;
                if ov > 0.3 * narrow && b.y1 < a.y1 {
                    g.swap(j - 1, j);
                    j -= 1;
                } else {
                    break;
                }
            }
        }
        out.extend(g.into_iter().map(|i| regions[i].clone()));
    }
    out
}

/// The rounds of placeholder shapes tried (see [`assign`]).
pub const ROUNDS: usize = 2;

/// The placeholder shape of each region in round `round`: one shape per round (star, then square).
/// (Alternating shapes between neighbouring regions read worse on the mixed bench, 2026-12-02: 63
/// against 68 of 200; the model reads a lone square in a script less reliably than a star.)
pub fn assign(n: usize, round: usize) -> Vec<Glyph> {
    vec![GLYPHS[round % GLYPHS.len()]; n]
}

/// [`paint`] with each region's own shape.
pub fn paint_with(rgb: ArrayView3<u8>, regions: &[Region], glyphs: &[Glyph]) -> Array3<u8> {
    let mut out = rgb.to_owned();
    let (h, w, _) = rgb.dim();
    // ink pieces that lie mostly outside every region (the base letter a subscript is tucked under:
    // the arm of W over W_{有用}) are kept: the region's rectangle is wiped, then they and their
    // anti-aliased rim are put back
    let ink = ink_mask(rgb);
    let (labels, n) = crate::ink::label8(&ink);
    let mut total = vec![0usize; n as usize + 1];
    let mut inside = vec![0usize; n as usize + 1];
    for y in 0..h {
        for x in 0..w {
            let l = labels[[y, x]] as usize;
            if l != 0 {
                total[l] += 1;
                if regions.iter().any(|r| y + 1 >= r.y1 && y <= r.y2 && x + 1 >= r.x1 && x <= r.x2) {
                    inside[l] += 1;
                }
            }
        }
    }
    // (also wiping small pieces that poke out of a region, a character's stray stroke, read worse:
    // 102 against 107 of 200, 2026-12-02)
    let keep_piece: Vec<bool> = (0..=n as usize).map(|l| l != 0 && (inside[l] as f64) < 0.7 * total[l] as f64).collect();
    let kept = |y: usize, x: usize| {
        (y.saturating_sub(1)..(y + 2).min(h)).any(|a| (x.saturating_sub(1)..(x + 2).min(w)).any(|b| keep_piece[labels[[a, b]] as usize]))
    };
    for (r, &glyph) in regions.iter().zip(glyphs) {
        // the background: per channel median of the ring just outside the region
        let (rx1, ry1) = (r.x1.saturating_sub(2), r.y1.saturating_sub(2));
        let (rx2, ry2) = ((r.x2 + 2).min(w), (r.y2 + 2).min(h));
        let mut ring: [Vec<u8>; 3] = [Vec::new(), Vec::new(), Vec::new()];
        for y in ry1..ry2 {
            for x in rx1..rx2 {
                if y + 1 < r.y1 || y > r.y2 || x + 1 < r.x1 || x > r.x2 {
                    for k in 0..3 {
                        ring[k].push(rgb[[y, x, k]]);
                    }
                }
            }
        }
        let bg: [f32; 3] = std::array::from_fn(|k| {
            let v = &mut ring[k];
            v.sort_unstable();
            if v.is_empty() { 255.0 } else { v[v.len() / 2] as f32 }
        });
        let luma = 0.299 * bg[0] + 0.587 * bg[1] + 0.114 * bg[2];
        let fg: [f32; 3] = if luma < 128.0 { [255.0; 3] } else { [0.0; 3] };
        for y in r.y1.saturating_sub(1)..(r.y2 + 1).min(h) {
            for x in r.x1.saturating_sub(1)..(r.x2 + 1).min(w) {
                if kept(y, x) {
                    continue;
                }
                for k in 0..3 {
                    out[[y, x, k]] = bg[k] as u8;
                }
            }
        }
        let n = r.marks();
        let rh = (r.y2 - r.y1) as f64;
        let cw = (r.x2 - r.x1) as f64 / n as f64;
        // (placeholders at 0.6 of the region height read worse, at 1.0 no better: 90 and 100 against
        // 100 of 200, 2026-12-02)
        for k in 0..n {
            let size = if n > 1 { (0.8 * rh).min(0.9 * cw) } else { 0.8 * rh };
            let size = size.round().max(4.0);
            let cx = r.x1 as f64 + (k as f64 + 0.5) * cw;
            let cy = (r.y1 + r.y2) as f64 / 2.0;
            match glyph {
                Glyph::Star => {
                    let pts: Vec<(f64, f64)> = (0..10)
                        .map(|i| {
                            let ang = -std::f64::consts::FRAC_PI_2 + i as f64 * std::f64::consts::PI / 5.0;
                            let rad = if i % 2 == 0 { size / 2.0 } else { size / 5.0 };
                            (cx + rad * ang.cos(), cy + rad * ang.sin())
                        })
                        .collect();
                    fill_polygon(&mut out, &pts, fg);
                }
                Glyph::Square => {
                    let a = (cx - size / 2.0).round() as i64;
                    let b = (cy - size / 2.0).round() as i64;
                    let s = size as i64;
                    let t = ((0.09 * size).round() as i64).max(1);
                    for y in b..b + s {
                        for x in a..a + s {
                            let edge = y < b + t || y >= b + s - t || x < a + t || x >= a + s - t;
                            if edge && y >= 0 && x >= 0 && (y as usize) < h && (x as usize) < w {
                                for c in 0..3 {
                                    out[[y as usize, x as usize, c]] = fg[c] as u8;
                                }
                            }
                        }
                    }
                }
            }
        }
    }
    out
}

/// Even-odd polygon fill with 4x4 supersampled coverage.
fn fill_polygon(img: &mut Array3<u8>, pts: &[(f64, f64)], fg: [f32; 3]) {
    let (h, w, _) = img.dim();
    let x0 = pts.iter().map(|p| p.0).fold(f64::MAX, f64::min).floor().max(0.0) as usize;
    let x1 = (pts.iter().map(|p| p.0).fold(f64::MIN, f64::max).ceil() as usize).min(w.saturating_sub(1));
    let y0 = pts.iter().map(|p| p.1).fold(f64::MAX, f64::min).floor().max(0.0) as usize;
    let y1 = (pts.iter().map(|p| p.1).fold(f64::MIN, f64::max).ceil() as usize).min(h.saturating_sub(1));
    let inside = |px: f64, py: f64| {
        let mut c = false;
        let mut j = pts.len() - 1;
        for i in 0..pts.len() {
            let (xi, yi) = pts[i];
            let (xj, yj) = pts[j];
            if (yi > py) != (yj > py) && px < (xj - xi) * (py - yi) / (yj - yi) + xi {
                c = !c;
            }
            j = i;
        }
        c
    };
    for y in y0..=y1 {
        for x in x0..=x1 {
            let mut hit = 0;
            for sy in 0..4 {
                for sx in 0..4 {
                    if inside(x as f64 + (sx as f64 + 0.5) / 4.0, y as f64 + (sy as f64 + 0.5) / 4.0) {
                        hit += 1;
                    }
                }
            }
            if hit > 0 {
                let a = hit as f32 / 16.0;
                for k in 0..3 {
                    let v = img[[y, x, k]] as f32;
                    img[[y, x, k]] = (v + (fg[k] - v) * a).round() as u8;
                }
            }
        }
    }
}

const SPACE: &str = r"(?:\\[,;:! ]|\\quad|\\qquad|~|\\hspace\s*\*?\s*\{[^{}]*\})";

fn token(glyph: Glyph) -> &'static str {
    match glyph {
        // small stars are often read as card suits
        Glyph::Star => r"\\(?:big)?star|\\(?:spade|club|heart|diamond)suit",
        Glyph::Square => r"\\square|\\Box|\\fbox\s*\{\s*\}|\\blacksquare",
    }
}

static GROUPS: LazyLock<[Regex; 2]> = LazyLock::new(|| {
    GLYPHS.map(|g| {
        let t = token(g);
        Regex::new(&format!(r"(?:{t})(?:\s*(?:{SPACE}\s*)*(?:{t}))*")).expect("cjk group regex")
    })
});
/// `\i` and `\j` (dotless letters, text mode only, an error in math): the model's reading of a
/// stroke left at the edge of a painted character.
static LEFTOVER: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"\s*\\[ij]\b").expect("cjk leftover regex"));
static TOKENS: LazyLock<[Regex; 2]> = LazyLock::new(|| GLYPHS.map(|g| Regex::new(token(g)).expect("cjk token regex")));

/// [`substitute`] for regions painted with their own shapes: the placeholder groups of each shape are
/// handed to the regions of that shape by place (see [`match_by_place`]), or else one token per
/// character in order. `None` when a shape's placeholders do not fit its regions.
pub fn substitute_with(latex: &str, regions: &[Region], glyphs: &[Glyph]) -> Option<String> {
    let mut swaps: Vec<(usize, usize, &Region)> = Vec::new();
    for (k, &g) in GLYPHS.iter().enumerate() {
        let mine: Vec<&Region> = regions.iter().zip(glyphs).filter(|(_, &gg)| gg == g).map(|(r, _)| r).collect();
        let groups: Vec<_> = GROUPS[k].find_iter(latex).collect();
        if groups.len() == mine.len() {
            let ranges: Vec<(usize, usize)> = groups.iter().map(|m| (m.start(), m.end())).collect();
            let order = match_by_place(latex, k, &ranges, &mine).unwrap_or_else(|| (0..mine.len()).collect());
            for (m, &ri) in groups.iter().zip(&order) {
                swaps.push((m.start(), m.end(), mine[ri]));
            }
            continue;
        }
        let marks: Vec<_> = TOKENS[k].find_iter(latex).collect();
        let total: usize = mine.iter().map(|r| r.marks()).sum();
        if marks.len() != total {
            return None;
        }
        let mut i = 0;
        for r in &mine {
            let n = r.marks();
            if n == 0 {
                continue;
            }
            swaps.push((marks[i].start(), marks[i + n - 1].end(), r));
            i += n;
        }
    }
    swaps.sort_by_key(|s| s.0);
    if swaps.windows(2).any(|w| w[1].0 < w[0].1) {
        return None;
    }
    let mut out = String::new();
    let mut last = 0;
    for (a, b, r) in swaps {
        out.push_str(&latex[last..a]);
        out.push_str(&format!("\\text{{{}}}", r.text));
        last = b;
    }
    out.push_str(&latex[last..]);
    Some(LEFTOVER.replace_all(&out, "").into_owned())
}

/// Which region each placeholder group stands for, by place: the groups' positions in the reading's
/// layout ([`layout_positions`]) and the regions' centres on the page, each scaled to its own bounding
/// box, paired with the least total squared distance (every pairing tried; up to 7 regions). The
/// order of placeholders in LaTeX is not the order on the page (`\int_{lower}^{upper}`, a raised
/// numerator after the script before it); places are the same in both. `None`: fall back to order.
fn match_by_place(latex: &str, k: usize, groups: &[(usize, usize)], regions: &[&Region]) -> Option<Vec<usize>> {
    let n = groups.len();
    if n < 2 || n > 7 {
        return None;
    }
    let tokens = layout_positions(latex, k);
    let mut ph: Vec<(f64, f64)> = Vec::with_capacity(n);
    for &(a, b) in groups {
        let inside: Vec<&(usize, f64, f64)> = tokens.iter().filter(|t| t.0 >= a && t.0 < b).collect();
        if inside.is_empty() {
            return None;
        }
        let m = inside.len() as f64;
        ph.push((inside.iter().map(|t| t.1).sum::<f64>() / m, inside.iter().map(|t| t.2).sum::<f64>() / m));
    }
    let rc: Vec<(f64, f64)> = regions.iter().map(|r| ((r.x1 + r.x2) as f64 / 2.0, (r.y1 + r.y2) as f64 / 2.0)).collect();
    let (ph, rc) = scale_places(&ph, &rc);
    let cost = |i: usize, j: usize| (ph[i].0 - rc[j].0).powi(2) + (ph[i].1 - rc[j].1).powi(2);
    let mut best: (f64, Vec<usize>) = (f64::MAX, Vec::new());
    let mut perm: Vec<usize> = (0..n).collect();
    // Heap's algorithm over all pairings
    fn heap(k: usize, perm: &mut Vec<usize>, eval: &mut dyn FnMut(&[usize])) {
        if k == 1 {
            eval(perm);
            return;
        }
        for i in 0..k {
            heap(k - 1, perm, eval);
            let j = if k % 2 == 0 { i } else { 0 };
            perm.swap(j, k - 1);
        }
    }
    heap(n, &mut perm, &mut |p: &[usize]| {
        let c: f64 = p.iter().enumerate().map(|(i, &j)| cost(i, j)).sum();
        if c < best.0 - 1e-12 {
            best = (c, p.to_vec());
        }
    });
    Some(best.1)
}

/// Placeholder places (layout units) and region centres (pixels) on one footing: within each set,
/// each axis scaled by its own spread but by at least 0.3 of the other axis's spread, so an axis with
/// almost no spread (an aligned column) cannot decide, while a small real one (numerator over
/// denominator in a long line) keeps its weight. (Leaving such an axis out broke G03/G18; one scale for
/// both axes let a column's spread swamp a row's.)
fn scale_places(ph: &[(f64, f64)], rc: &[(f64, f64)]) -> (Vec<(f64, f64)>, Vec<(f64, f64)>) {
    let spread = |v: &[(f64, f64)], y: bool| {
        let vals = v.iter().map(|p| if y { p.1 } else { p.0 });
        let (lo, hi) = vals.fold((f64::MAX, f64::MIN), |a, x| (a.0.min(x), a.1.max(x)));
        (lo, hi - lo)
    };
    let scale = |v: &[(f64, f64)]| -> Vec<(f64, f64)> {
        let ((x0, xs), (y0, ys)) = (spread(v, false), spread(v, true));
        let (sx, sy) = (xs.max(0.3 * ys).max(1e-9), ys.max(0.3 * xs).max(1e-9));
        v.iter().map(|p| ((p.0 - x0) / sx, (p.1 - y0) / sy)).collect()
    };
    (scale(ph), scale(rc))
}

/// Approximate places of the placeholder tokens (shape `k`) in a LaTeX reading: (byte offset, x, y)
/// from a coarse layout (one unit per glyph; scripts at 0.7 size, raised or lowered; a fraction's
/// numerator above its denominator; rows of an environment one under the other, cells side by side;
/// the limits of `\sum`-like operators under and over them).
fn layout_positions(latex: &str, k: usize) -> Vec<(usize, f64, f64)> {
    static TOK: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"\\[A-Za-z]+\*?|\\.|[{}^_&]|\S").unwrap());
    let toks: Vec<(usize, &str)> = TOK.find_iter(latex).map(|m| (m.start(), m.as_str())).collect();
    let mut out = Vec::new();
    let mut lay = Layout { toks: &toks, k, out: &mut out, record: true };
    let mut i = 0;
    lay.seq(&mut i, 0.0, 0.0, 1.0, &[]);
    out
}

struct Layout<'a, 'b> {
    toks: &'a [(usize, &'a str)],
    k: usize,
    out: &'b mut Vec<(usize, f64, f64)>,
    /// false while measuring (an environment's first pass)
    record: bool,
}

impl Layout<'_, '_> {
    /// A sequence up to an unmatched `}` (consumed) or one of `stop`; returns the width.
    fn seq(&mut self, i: &mut usize, x0: f64, y: f64, s: f64, stop: &[&str]) -> f64 {
        let mut x = x0;
        while *i < self.toks.len() {
            let t = self.toks[*i].1;
            if t == "}" {
                *i += 1;
                break;
            }
            if stop.contains(&t) {
                break;
            }
            if t == "\\end" {
                break;
            }
            let (w, big_op) = self.atom(i, x, y, s);
            let mut wmax = w;
            // scripts
            while *i < self.toks.len() && (self.toks[*i].1 == "^" || self.toks[*i].1 == "_") {
                let up = self.toks[*i].1 == "^";
                *i += 1;
                let (sx, sy) = if big_op { (x, y + if up { -1.1 } else { 1.1 } * s) } else { (x + w, y + if up { -0.45 } else { 0.45 } * s) };
                let sw = self.arg(i, sx, sy, 0.7 * s);
                wmax = if big_op { wmax.max(sw) } else { wmax.max(w + sw) };
            }
            x += wmax;
        }
        x - x0
    }

    /// One argument: a group or a single atom.
    fn arg(&mut self, i: &mut usize, x: f64, y: f64, s: f64) -> f64 {
        if *i < self.toks.len() && self.toks[*i].1 == "{" {
            *i += 1;
            return self.seq(i, x, y, s, &[]);
        }
        self.atom(i, x, y, s).0
    }

    /// One atom at (x, y): its width and whether it is a big operator (limits under and over).
    fn atom(&mut self, i: &mut usize, x: f64, y: f64, s: f64) -> (f64, bool) {
        let Some(&(off, t)) = self.toks.get(*i) else { return (0.0, false) };
        *i += 1;
        if TOKENS[self.k].is_match(t) && TOKENS[self.k].find(t).is_some_and(|m| m.as_str() == t) {
            if self.record {
                self.out.push((off, x + 0.5 * s, y));
            }
            return (s, false);
        }
        match t {
            "{" => (self.seq(i, x, y, s, &[]), false),
            "\\frac" | "\\dfrac" | "\\tfrac" | "\\cfrac" | "\\binom" => {
                let a = self.arg(i, x, y - 0.65 * s, 0.9 * s);
                let b = self.arg(i, x, y + 0.65 * s, 0.9 * s);
                (a.max(b), false)
            }
            "\\sqrt" => {
                if self.toks.get(*i).is_some_and(|t| t.1 == "[") {
                    while *i < self.toks.len() && self.toks[*i].1 != "]" {
                        *i += 1;
                    }
                    *i += 1;
                }
                (0.5 * s + self.arg(i, x + 0.5 * s, y, s), false)
            }
            "\\begin" => (self.env(i, x, y, s), false),
            "\\left" | "\\right" | "\\middle" | "\\big" | "\\Big" | "\\bigg" | "\\Bigg" | "\\bigl" | "\\bigr" | "\\Bigl" | "\\Bigr" => {
                *i += 1;
                (0.5 * s, false)
            }
            "\\overset" | "\\stackrel" => {
                let a = self.arg(i, x, y - 0.9 * s, 0.7 * s);
                let b = self.arg(i, x, y, s);
                (a.max(b), false)
            }
            "\\underset" => {
                let a = self.arg(i, x, y + 0.9 * s, 0.7 * s);
                let b = self.arg(i, x, y, s);
                (a.max(b), false)
            }
            "\\underbrace" | "\\overbrace" | "\\text" | "\\mathrm" | "\\mathbf" | "\\boldsymbol" | "\\mathit" | "\\mathcal" | "\\operatorname" | "\\hat" | "\\bar" | "\\vec" | "\\tilde" | "\\dot" | "\\overline" | "\\underline" | "\\mathbb" => {
                let big = t == "\\underbrace" || t == "\\overbrace";
                (self.arg(i, x, y, s), big)
            }
            "\\sum" | "\\prod" | "\\lim" | "\\bigcup" | "\\bigcap" | "\\coprod" | "\\max" | "\\min" | "\\sup" | "\\inf" | "\\bigoplus" | "\\xrightarrow" | "\\xleftarrow" => (1.2 * s, true),
            "\\quad" => (s, false),
            "\\qquad" => (2.0 * s, false),
            "\\," | "\\;" | "\\:" | "\\!" | "~" => (0.2 * s, false),
            _ => (s, false),
        }
    }

    /// An environment (the `\begin` already read): rows one under the other, cells side by side.
    fn env(&mut self, i: &mut usize, x: f64, y: f64, s: f64) -> f64 {
        // the name, and an array's column spec
        if self.toks.get(*i).is_some_and(|t| t.1 == "{") {
            *i += 1;
            self.skip_group(i);
        }
        if self.toks.get(*i).is_some_and(|t| t.1 == "{") && self.toks.get(*i + 1).is_some_and(|t| t.1.chars().all(|c| "lcr|".contains(c))) {
            *i += 1;
            self.skip_group(i);
        }
        // rows first (their count sets the vertical places)
        let start = *i;
        let mut rows = 1;
        let mut depth = 0;
        let mut j = start;
        while j < self.toks.len() {
            match self.toks[j].1 {
                "\\begin" => depth += 1,
                "\\end" if depth == 0 => break,
                "\\end" => depth -= 1,
                "\\\\" if depth == 0 => rows += 1,
                _ => {}
            }
            j += 1;
        }
        // two passes: the widest cell of each column (columns are aligned), then the places
        let mut col_w: Vec<f64> = Vec::new();
        let record = self.record;
        for pass in 0..2 {
            *i = start;
            self.record = record && pass == 1;
            for r in 0..rows {
                let ry = y + (r as f64 - (rows as f64 - 1.0) / 2.0) * 1.3 * s;
                let mut c = 0;
                loop {
                    let cx = x + col_w.iter().take(c).map(|w| w + s).sum::<f64>();
                    let w = self.seq(i, cx, ry, s, &["&", "\\\\"]);
                    if pass == 0 {
                        if col_w.len() <= c {
                            col_w.push(w);
                        } else {
                            col_w[c] = col_w[c].max(w);
                        }
                    }
                    c += 1;
                    match self.toks.get(*i).map(|t| t.1) {
                        Some("&") => {
                            *i += 1;
                        }
                        Some("\\\\") => {
                            *i += 1;
                            break;
                        }
                        _ => break,
                    }
                }
            }
        }
        self.record = record;
        let width: f64 = col_w.iter().map(|w| w + s).sum();
        // \end{name}
        if self.toks.get(*i).is_some_and(|t| t.1 == "\\end") {
            *i += 1;
            if self.toks.get(*i).is_some_and(|t| t.1 == "{") {
                *i += 1;
                self.skip_group(i);
            }
        }
        width
    }

    fn skip_group(&mut self, i: &mut usize) {
        let mut depth = 1;
        while *i < self.toks.len() && depth > 0 {
            match self.toks[*i].1 {
                "{" => depth += 1,
                "}" => depth -= 1,
                _ => {}
            }
            *i += 1;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn placed(text: &str, x1: usize, y1: usize) -> Region {
        Region { x1, y1, x2: x1 + 10, y2: y1 + 10, text: text.into() }
    }

    #[test]
    fn placeholders_matched_by_place() {
        // \int_{t_初}^{t_末} F_合: regions in page reading order (upper limit first)
        let r = [placed("末", 20, 0), placed("合", 60, 40), placed("初", 20, 80)];
        let g = assign(3, 0);
        assert_eq!(
            substitute_with(r"\int _ { t _ { \star } } ^ { t _ { \star } } F _ { \star }", &r, &g).as_deref(),
            Some(r"\int _ { t _ { \text{初} } } ^ { t _ { \text{末} } } F _ { \text{合} }")
        );
        // C_总 = {cases: 并联 / 串联}: the raised first row comes first in page order
        let r = [placed("并联", 200, 0), placed("总", 10, 50), placed("串联", 200, 90)];
        assert_eq!(
            substitute_with(r"C _ { \star } = \begin{cases} a, & \star \star, \\ b, & \star \star, \end{cases}", &r, &g).as_deref(),
            Some(r"C _ { \text{总} } = \begin{cases} a, & \text{并联}, \\ b, & \text{串联}, \end{cases}")
        );
        // cases rows with first cells of different widths: the text column is aligned on the page
        let r = [placed("上升", 120, 0), placed("到达", 121, 30), placed("下落", 119, 60)];
        assert_eq!(
            substitute_with(r"v = \begin{cases} v _ { 0 } - g t, & \star \star, \\ 0, & \star \star, \\ - g ( t - t _ { 1 } ), & \star \star. \end{cases}", &r, &g).as_deref(),
            Some(r"v = \begin{cases} v _ { 0 } - g t, & \text{上升}, \\ 0, & \text{到达}, \\ - g ( t - t _ { 1 } ), & \text{下落}. \end{cases}")
        );
    }

    #[test]
    fn shapes_tell_regions_apart() {
        let r = [region("初"), region("末"), region("合")];
        assert_eq!(
            substitute_with(r"\int _ { t _ { \star } } ^ { t _ { \star } } F _ { \star }", &r, &assign(3, 0)).as_deref(),
            Some(r"\int _ { t _ { \text{初} } } ^ { t _ { \text{末} } } F _ { \text{合} }")
        );
        let g = [Glyph::Square, Glyph::Star, Glyph::Square];
        assert_eq!(
            substitute_with(r"\int _ { t _ { \square } } ^ { t _ { \star } } F _ { \square }", &r, &g).as_deref(),
            Some(r"\int _ { t _ { \text{初} } } ^ { t _ { \text{末} } } F _ { \text{合} }")
        );
    }

    fn region(text: &str) -> Region {
        Region { x1: 0, y1: 0, x2: 10, y2: 10, text: text.into() }
    }

    /// [`substitute_with`] with every region painted in one shape.
    fn substitute(latex: &str, regions: &[Region], glyph: Glyph) -> Option<String> {
        substitute_with(latex, regions, &vec![glyph; regions.len()])
    }

    #[test]
    fn groups_become_text() {
        let r = [region("当"), region("时")];
        assert_eq!(
            substitute(r"\star x \geq 0 \ \star,", &r, Glyph::Star).as_deref(),
            Some(r"\text{当} x \geq 0 \ \text{时},")
        );
        let r = [region("路程"), region("时间")];
        assert_eq!(substitute(r"v = \frac { \star \star } { \star \star }", &r, Glyph::Star).as_deref(), Some(r"v = \frac { \text{路程} } { \text{时间} }"));
        assert_eq!(substitute(r"W _ { \square } = Q", &[region("内")], Glyph::Square).as_deref(), Some(r"W _ { \text{内} } = Q"));
        // strokes left at a painted edge, read as dotless letters, go; \in stays
        assert_eq!(substitute(r"P ( \star \star \i ) \in A", &[region("命中")], Glyph::Star).as_deref(), Some(r"P ( \text{命中} ) \in A"));
    }

    #[test]
    fn characters_handed_out_when_groups_differ() {
        let r = [region("总价"), region("单价"), region("数量")];
        assert_eq!(substitute(r"\star \star = \star \star \star \star", &r, Glyph::Star).as_deref(), Some(r"\text{总价} = \text{单价} \text{数量}"));
        assert_eq!(substitute(r"\star = \star", &r, Glyph::Star), None);
    }

    #[test]
    fn reading_order_cases_and_fraction() {
        let r = |x1, y1, x2, y2, t: &str| Region { x1, y1, x2, y2, text: t.into() };
        // cases rows: row by row
        let got = reading_order(vec![r(153, 59, 171, 80, "c"), r(237, 25, 257, 47, "b"), r(153, 26, 171, 47, "a"), r(237, 58, 257, 80, "d")]);
        assert_eq!(got.iter().map(|r| r.text.as_str()).collect::<String>(), "abcd");
        // numerator before denominator, even when the denominator starts further left
        let got = reading_order(vec![r(18, 28, 61, 49, "a"), r(61, 50, 106, 71, "c"), r(62, 19, 106, 40, "b")]);
        assert_eq!(got.iter().map(|r| r.text.as_str()).collect::<String>(), "abc");
        // a superscript joins its line
        let got = reading_order(vec![r(60, 18, 90, 32, "b"), r(18, 28, 40, 49, "a")]);
        assert_eq!(got.iter().map(|r| r.text.as_str()).collect::<String>(), "ab");
    }
}
