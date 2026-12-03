//! VisualTeX: a formula image split into its rows (the lines of an aligned derivation, of `align`, of
//! a gathered display), each read like a one-line formula (user 2026-12-01; measured on the Kardar
//! source set: the true rows read one by one are exact for 54 % of the multi-line formulas, the whole
//! image for 38 %, the earlier splitter for 31 %).
//!
//! The recogniser stretches every image to 384 x 384, and it reads one line well and a tall stack of
//! lines badly; the rows must be whole lines, though: a fraction's numerator and denominator, an
//! operator's limits, a script, belong to their line. As in line finding of mature OCR (Tesseract,
//! OCRopus: pieces of ink assigned to lines) and math OCR (InftyReader: structures bind their parts):
//!
//! 1. Ink pieces (8-connected) and the formula's scale (median height of its glyph-size pieces).
//! 2. Candidate cuts: valleys of the ink row profile (rows holding little ink).
//! 3. A cut is refused when a large piece crosses it (a brace, a tall bracket, an integral: they hold
//!    several lines together) or when it parts a structure: a fraction bar from its numerator or
//!    denominator, a big operator from its limits.
//! 4. Every row must have a glyph of the line's size; a strip of small pieces only (scripts, limits)
//!    joins the nearer neighbour.
//! 5. Each piece goes to the row its middle lies in (rows interlock: a limit reaches above the cut,
//!    a superscript below it); a row image holds its own pieces only, on white.

use ndarray::{Array2, Array3, ArrayView3};

use crate::formula_lines::FormulaLineCrop;

#[derive(Clone, Copy, Debug)]
struct Piece {
    x1: usize,
    y1: usize,
    x2: usize,
    y2: usize,
    area: usize,
}

impl Piece {
    fn h(&self) -> usize {
        self.y2 - self.y1
    }
    fn w(&self) -> usize {
        self.x2 - self.x1
    }
    fn mid_y(&self) -> f64 {
        (self.y1 + self.y2) as f64 / 2.0
    }
    fn mid_x(&self) -> f64 {
        (self.x1 + self.x2) as f64 / 2.0
    }
}

fn label(ink: &Array2<bool>) -> (Array2<u32>, Vec<Piece>) {
    let (h, w) = ink.dim();
    let mut labels = Array2::<u32>::zeros((h, w));
    let mut pieces = Vec::new();
    let mut stack = Vec::new();
    for y in 0..h {
        for x in 0..w {
            if !ink[[y, x]] || labels[[y, x]] != 0 {
                continue;
            }
            let id = pieces.len() as u32 + 1;
            let mut p = Piece { x1: x, y1: y, x2: x + 1, y2: y + 1, area: 0 };
            labels[[y, x]] = id;
            stack.push((y, x));
            while let Some((cy, cx)) = stack.pop() {
                p.x1 = p.x1.min(cx);
                p.x2 = p.x2.max(cx + 1);
                p.y1 = p.y1.min(cy);
                p.y2 = p.y2.max(cy + 1);
                p.area += 1;
                for (dy, dx) in [(-1i64, -1i64), (-1, 0), (-1, 1), (0, -1), (0, 1), (1, -1), (1, 0), (1, 1)] {
                    let (ny, nx) = (cy as i64 + dy, cx as i64 + dx);
                    if ny < 0 || nx < 0 || ny >= h as i64 || nx >= w as i64 {
                        continue;
                    }
                    let (ny, nx) = (ny as usize, nx as usize);
                    if ink[[ny, nx]] && labels[[ny, nx]] == 0 {
                        labels[[ny, nx]] = id;
                        stack.push((ny, nx));
                    }
                }
            }
            pieces.push(p);
        }
    }
    (labels, pieces)
}

fn median(mut v: Vec<f64>) -> f64 {
    if v.is_empty() {
        return 0.0;
    }
    v.sort_by(|a, b| a.partial_cmp(b).unwrap());
    v[v.len() / 2]
}

/// A horizontal bar (fraction bar, overline): flat and wide against the scale.
fn is_bar(p: &Piece, scale: f64) -> bool {
    p.w() >= 3 * p.h() && (p.h() as f64) <= (0.3 * scale).max(3.0) && p.w() as f64 >= (0.45 * scale).max(4.0)
}

/// A horizontal brace or long arrow (over/underbrace, `\\xrightarrow`): much wider than high, no
/// taller than a glyph.
fn is_hbrace(p: &Piece, scale: f64) -> bool {
    p.w() >= 4 * p.h() && p.w() as f64 >= 3.0 * scale && (p.h() as f64) <= 1.3 * scale
}

/// `[top, bottom)` of the structure a binder holds together: a fraction bar with its numerator and
/// denominator, a big operator with its limits. The nearest pieces over the binder's columns within
/// `reach` above and below it (an operator's: its script-size limits; full-size glyphs only within
/// about half of it), then the pieces overlapping what was taken (scripts, accents, the rest
/// of a numerator's line), never across a blank gap: the next line, interlocked with this one, stays
/// out.
fn bound_region(b: &Piece, pieces: &[Piece], reach: f64, small_only: Option<f64>, scale: f64) -> (usize, usize) {
    // glyphs (not another stroke of an equals sign) centred over the binder's columns
    let over = |p: &Piece| p.mid_x() >= b.x1 as f64 && p.mid_x() <= b.x2 as f64 && p.w() <= b.w() + 2 && p.h() >= 3 && p.w() < 3 * p.h().max(1) + 3;
    let cols = |p: &Piece| p.x2 > b.x1 && p.x1 < b.x2;
    let (mut top, mut bottom) = (b.y1, b.y2);
    // the nearest glyphs above and below (within reach), and those level with them (no further than
    // a third of the scale beyond the nearest): a numerator, a denominator, limits; the next line,
    // further off, stays out
    let reach_for = |p: &Piece| match small_only {
        Some(script) if p.h() as f64 > script => 0.55 * reach,
        _ => reach,
    };
    let gap_up = |p: &Piece| (p.y2 <= b.y1).then(|| (b.y1 - p.y2) as f64);
    let gap_down = |p: &Piece| (p.y1 >= b.y2).then(|| (p.y1 - b.y2) as f64);
    let near_up = pieces.iter().filter(|p| over(p)).filter_map(|p| gap_up(p).filter(|&g| g <= reach_for(p))).fold(f64::INFINITY, f64::min);
    let near_down = pieces.iter().filter(|p| over(p)).filter_map(|p| gap_down(p).filter(|&g| g <= reach_for(p))).fold(f64::INFINITY, f64::min);
    for p in pieces.iter().filter(|p| over(p)) {
        if let Some(g) = gap_up(p) {
            if g <= reach_for(p) && g <= near_up + 0.33 * scale {
                top = top.min(p.y1);
            }
        }
        if let Some(g) = gap_down(p) {
            if g <= reach_for(p) && g <= near_down + 0.33 * scale {
                bottom = bottom.max(p.y2);
            }
        }
    }
    loop {
        let (t0, b0) = (top, bottom);
        for p in pieces {
            if cols(p) && p.y1 < top && p.y2 > top {
                top = p.y1;
            }
            if cols(p) && p.y2 > bottom && p.y1 < bottom {
                bottom = p.y2;
            }
        }
        if (top, bottom) == (t0, b0) {
            break;
        }
    }
    (top, bottom)
}

/// The limit line of a big operator above or below it: the pieces nearest to it within `reach`
/// over its columns, grown sideways along their line (pieces level with them, no wider gap than half
/// the scale), kept when the whole line is centred on the operator. `[top, bottom)` of the line.
fn limit_group(op: &Piece, pieces: &[Piece], reach: f64, scale: f64, below: bool) -> Option<(usize, usize)> {
    let gap = |p: &Piece| -> Option<f64> {
        if below {
            (p.y1 >= op.y2).then(|| (p.y1 - op.y2) as f64)
        } else {
            (p.y2 <= op.y1).then(|| (op.y1 - p.y2) as f64)
        }
    };
    // script-size pieces (as for the operator's other limits), on the nearest line only
    let script = |p: &Piece| (p.h() as f64) <= 0.8 * scale;
    let near: Vec<&Piece> = pieces
        .iter()
        .filter(|p| p.x2 > op.x1 && p.x1 < op.x2 && script(p) && gap(p).is_some_and(|g| g <= reach))
        .collect();
    let nearest = near.iter().filter_map(|p| gap(p)).fold(f64::INFINITY, f64::min);
    let seeds: Vec<&Piece> = near.into_iter().filter(|p| gap(p).is_some_and(|g| g <= nearest + 0.33 * scale)).collect();
    if seeds.is_empty() {
        return None;
    }
    let (mut x1, mut x2) = (seeds.iter().map(|p| p.x1).min()?, seeds.iter().map(|p| p.x2).max()?);
    let (mut y1, mut y2) = (seeds.iter().map(|p| p.y1).min()?, seeds.iter().map(|p| p.y2).max()?);
    loop {
        let before = (x1, x2, y1, y2);
        for p in pieces.iter().filter(|p| script(p) && gap(p).is_some()) {
            let level = p.y1 < y2 && p.y2 > y1;
            let near = (p.x1 as f64) <= x2 as f64 + 0.5 * scale && (p.x2 as f64) >= x1 as f64 - 0.5 * scale;
            if level && near {
                x1 = x1.min(p.x1);
                x2 = x2.max(p.x2);
                y1 = y1.min(p.y1);
                y2 = y2.max(p.y2);
            }
        }
        if (x1, x2, y1, y2) == before {
            break;
        }
    }
    let centre = (x1 + x2) as f64 / 2.0;
    let slack = 0.25 * op.w() as f64;
    // a limit is centred on its operator and not much wider than a few of it
    (centre >= op.x1 as f64 - slack && centre <= op.x2 as f64 + slack && x2 - x1 <= 4 * op.w().max(1)).then(|| if below { (op.y1, y2) } else { (y1, op.y2) })
}

/// The rows of a formula image (light background); empty when it has fewer than two.
pub fn split_rows(rgb: ArrayView3<u8>) -> Vec<FormulaLineCrop> {
    let (h, w, _) = rgb.dim();
    if h < 16 || w < 16 {
        return Vec::new();
    }
    let ink = crate::prep::ink(rgb);
    let (labels, all) = label(&ink);
    // specks are not glyphs
    let keep: Vec<usize> = (0..all.len()).filter(|&i| all[i].area >= 3).collect();
    let pieces: Vec<Piece> = keep.iter().map(|&i| all[i]).collect();
    if pieces.len() < 2 {
        return Vec::new();
    }
    // the line's glyph size: the median height of the taller half of the glyph pieces (scripts,
    // dots and minus signs make up much of the lower half)
    // (letter-like pieces only: thin delimiters, tall brackets and bars are not glyph-sized)
    let hs: Vec<f64> = pieces.iter().filter(|p| !is_bar(p, 1e9) && p.h() >= 3 && 3 * p.w() >= p.h()).map(|p| p.h() as f64).collect();
    let mid = median(hs.clone());
    let scale = median(hs.into_iter().filter(|&v| v >= mid).collect()).max(6.0);

    // 2. valleys of the row profile
    let prof: Vec<usize> = (0..h).map(|y| (0..w).filter(|&x| ink[[y, x]]).count()).collect();
    let busy = median(prof.iter().filter(|&&v| v > 0).map(|&v| v as f64).collect());
    let low = (0.15 * busy).max(1.0);
    let mut cuts: Vec<usize> = Vec::new();
    let mut y = 0;
    while y < h {
        if (prof[y] as f64) <= low {
            let start = y;
            while y < h && (prof[y] as f64) <= low {
                y += 1;
            }
            if start > 0 && y < h {
                // the emptiest row of the valley, its middle on ties
                let min = (start..y).map(|r| prof[r]).min().unwrap();
                let rows: Vec<usize> = (start..y).filter(|&r| prof[r] == min).collect();
                cuts.push(rows[rows.len() / 2]);
            }
        } else {
            y += 1;
        }
    }
    // 3. refused cuts
    let large = |p: &Piece| (p.h() as f64) > 1.4 * scale && !is_bar(p, scale);
    let mut bound: Vec<(usize, usize)> = Vec::new();
    for p in &pieces {
        if is_bar(p, scale) {
            // a short bar holds only what sits right on it (a minus sign has glyphs a line away); a
            // long display fraction's denominator may sit a glyph's height under it
            let reach = if p.w() as f64 >= 2.0 * scale { 1.3 * scale } else { 0.6 * scale };
            let (t, b) = bound_region(p, &pieces, reach, None, scale);
            if t < p.y1 && b > p.y2 {
                bound.push((t, b));
            }
        } else if is_hbrace(p, scale) {
            // an over/underbrace holds what it spans and its label
            let (t, b) = bound_region(p, &pieces, 1.3 * scale, None, scale);
            if t < p.y1 || b > p.y2 {
                bound.push((t, b));
            }
        } else if large(p) && p.w() * 2 >= p.h() && !pieces.iter().any(|q| q.mid_x() > p.x1 as f64 && q.mid_x() < p.x2 as f64 && q.mid_y() > p.y1 as f64 && q.mid_y() < p.y2 as f64 && q.area < p.area) {
            // a big operator (wide: sum, product; a delimiter or an integral is narrow and has no
            // limits over it; a radical holds its radicand inside, not limits) holds its limits
            let (mut t, mut b) = bound_region(p, &pieces, 0.9 * scale, Some(0.8 * scale), scale);
            // a limit wider than the operator (`\\sum_{\\{n_k\\}}`) is a line of pieces centred on it
            for below in [false, true] {
                if let Some((lt, lb)) = limit_group(p, &pieces, 0.9 * scale, scale, below) {
                    t = t.min(lt);
                    b = b.max(lb);
                }
            }
            bound.push((t, b));
        }
    }
    cuts.retain(|&c| {
        // a large piece holds the lines on both sides when it reaches well into both (a third of
        // the glyph size); the tip of an integral or bracket poking into the gap does not
        let reach = (scale / 3.0) as usize;
        let crossed = pieces.iter().any(|p| p.y1 + reach < c && p.y2 > c + 1 + reach && large(p));
        let parts = bound.iter().any(|&(t, b)| t < c && b > c + 1);
        !crossed && !parts
    });
    if cuts.is_empty() {
        return Vec::new();
    }
    // 4. bands, each with a glyph of the line's size; small-only strips join the nearer neighbour
    let mut edges: Vec<usize> = std::iter::once(0).chain(cuts.iter().copied()).chain(std::iter::once(h)).collect();
    loop {
        let bands: Vec<(usize, usize)> = edges.windows(2).map(|e| (e[0], e[1])).collect();
        if bands.len() < 2 {
            return Vec::new();
        }
        let member = |b: (usize, usize)| pieces.iter().filter(move |p| p.mid_y() >= b.0 as f64 && p.mid_y() < b.1 as f64);
        let gap = |a: (usize, usize), b: (usize, usize)| {
            let ya = member(a).map(|p| p.y2).max().unwrap_or(a.1);
            let yb = member(b).map(|p| p.y1).min().unwrap_or(b.0);
            yb as i64 - ya as i64
        };
        // a strip of scripts: no glyph of the line's size, and hanging on a neighbour (closer than
        // a row gap); a line of small glyphs (`= a^2.`) at a row's distance is a line
        let near = |k: usize| {
            let up = if k > 0 { gap(bands[k - 1], bands[k]) } else { i64::MAX };
            let down = if k + 1 < bands.len() { gap(bands[k], bands[k + 1]) } else { i64::MAX };
            (up.min(down) as f64) <= 0.4 * scale
        };
        let weak = (0..bands.len()).position(|k| {
            !member(bands[k]).any(|p| p.h() as f64 >= 0.75 * scale && !is_bar(p, scale) && !is_hbrace(p, scale))
                && (near(k) || member(bands[k]).next().is_none())
        });
        let Some(k) = weak else { break };
        // the neighbour with the smaller ink gap
        let drop_edge = if k == 0 {
            1
        } else if k == bands.len() - 1 {
            edges.len() - 2
        } else if gap(bands[k - 1], bands[k]) <= gap(bands[k], bands[k + 1]) {
            k
        } else {
            k + 1
        };
        edges.remove(drop_edge);
    }
    let bands: Vec<(usize, usize)> = edges.windows(2).map(|e| (e[0], e[1])).collect();
    // 5. each piece to the row its middle lies in; a row image holds its pieces only
    let row_of = |p: &Piece| bands.iter().position(|&(a, b)| p.mid_y() >= a as f64 && p.mid_y() < b as f64).unwrap_or(bands.len() - 1);
    let bg: [u8; 3] = [255, 255, 255];
    let mut piece_row = vec![usize::MAX; all.len() + 1];
    for (j, &i) in keep.iter().enumerate() {
        piece_row[i + 1] = row_of(&pieces[j]);
    }
    // each row cropped with 4 px around its pieces
    let (pad_x, pad_y) = (4usize, 4usize);
    let mut out = Vec::new();
    for r in 0..bands.len() {
        let mine: Vec<&Piece> = keep.iter().enumerate().filter(|(j, _)| row_of(&pieces[*j]) == r).map(|(j, _)| &pieces[j]).collect();
        if mine.is_empty() {
            return Vec::new();
        }
        let (x1, y1) = (mine.iter().map(|p| p.x1).min().unwrap().saturating_sub(pad_x), mine.iter().map(|p| p.y1).min().unwrap().saturating_sub(pad_y));
        let (x2, y2) = ((mine.iter().map(|p| p.x2).max().unwrap() + pad_x).min(w), (mine.iter().map(|p| p.y2).max().unwrap() + pad_y).min(h));
        let mut img = Array3::<u8>::from_elem((y2 - y1, x2 - x1, 3), 255);
        for yy in y1..y2 {
            for xx in x1..x2 {
                // own ink, and the light rim around it (anti-aliasing: blank pixels next to own ink)
                let own = |py: usize, px: usize| {
                    let l = labels[[py, px]] as usize;
                    l != 0 && piece_row[l] == r
                };
                let keep_px = if labels[[yy, xx]] != 0 {
                    own(yy, xx)
                } else {
                    let near_own = (yy.saturating_sub(1)..(yy + 2).min(h)).any(|a| (xx.saturating_sub(1)..(xx + 2).min(w)).any(|b| own(a, b)));
                    let near_other = (yy.saturating_sub(1)..(yy + 2).min(h)).any(|a| (xx.saturating_sub(1)..(xx + 2).min(w)).any(|b| labels[[a, b]] != 0 && !own(a, b)));
                    near_own || !near_other
                };
                if keep_px {
                    for k in 0..3 {
                        img[[yy - y1, xx - x1, k]] = rgb[[yy, xx, k]];
                    }
                } else {
                    for k in 0..3 {
                        img[[yy - y1, xx - x1, k]] = bg[k];
                    }
                }
            }
        }
        out.push(FormulaLineCrop { image: img, bbox: [x1, y1, x2, y2] });
    }
    out
}
