//! VisualTeX: pieces of neighbouring text cut off at the edges of a capture. A screenshot of a
//! formula usually takes in part of the line above and below it, and of the characters beside an
//! inline formula; the recognisers read those pieces as extra rows or text lines (user 2026-11-30).
//!
//! What stays and what goes (user 2026-12-01, quality/edge references):
//! - A text line cut by the top or bottom edge is judged whole: it stays when at least 85 % of
//!   its height shows and goes otherwise (between 50 and 85 % the models misread a third of the
//!   lines and miss another third). Never part of a line.
//! - A character cut by the left or right edge is judged on its own: it stays when at least 70 %
//!   of its width shows.
//!
//! How much of a cut line shows comes from the line itself, as mature OCR measures text by its
//! own scale rather than by fixed sizes:
//! - Latin script (the recogniser reads words: four letters at least, 70 % letters): the x-height
//!   body is the densest run of ink rows, with sparse ascender and descender zones around it. The
//!   line stays when the body and a margin beyond it (0.15 x-height, 2 rows at least) show. Cut
//!   at the top with less, it goes (a line of words has ascenders); at the bottom it stays only
//!   when it ends on its baseline (the fullest rows at the body's foot, the body not short
//!   against the ascender zone): a line without descenders.
//! - Chinese: characters are square and set on a fixed pitch. The recogniser's character steps
//!   give a first pitch, refined by fitting the cell grid to the blank columns between
//!   characters; the band's height against the pitch (ink 0.92 of it) gives the share that shows.
//! - Anything else (unreadable pieces): a band clearly lower than the rest (below 0.8 of their
//!   median) whose strokes cross the edge goes, and slivers of 3 rows or fewer always go; never
//!   a band a tall piece reaches into or that only a single blank row parts from the rest.
//!
//! Side characters: a Chinese one by the ink columns of its cell (on the fitted grid) against
//! whole cells; a Latin one by its width against the median letter's. Neither (a formula's
//! glyph) stays.
//!
//! Lines are the bands of ink rows, found without tall pieces (0.45 of the height or more: an
//! integral, a big bracket), which are never taken. A line a few pixels join to the formula (a
//! descender over an integral's limit) is parted at rows with little ink (4 % of the fullest
//! row) and judged only as text. A band is only judged when it does not rest on a fraction bar
//! and spans 0.8 of the width or the content has blank margins (a loose capture; in a tight crop
//! numerators and scripts touch the sides). Side characters are only judged in a capture with a
//! text line at the top or bottom edge, never more than 30 % of a band's ink. Removed pieces are
//! painted with the border's background colour, anti-aliased rim included. Measured on the edge
//! set (82 captures, references approved 2026-12-01) and 100 tight crops (nothing to clear).

use ndarray::{s, Array2, Array3};

use crate::cjk::{ink_mask, is_ideograph};
use crate::text_rec::{RecChar, TextRecognizer};

/// A cut line stays when this share of its height shows.
const KEEP_LINE: f64 = 0.85;
/// A side character stays when this share of its width shows.
const KEEP_CHAR: f64 = 0.7;
/// Ink height of a line of Chinese against its pitch (measured on the edge set's whole lines).
const CJK_HEIGHT: f64 = 0.92;

/// Ink bands `[start, end)` of `flags`, gaps shorter than `close` closed.
fn bands(flags: &[bool], close: usize) -> Vec<(usize, usize)> {
    let mut out: Vec<(usize, usize)> = Vec::new();
    let mut start = None;
    for (i, &f) in flags.iter().chain(std::iter::once(&false)).enumerate() {
        match (f, start) {
            (true, None) => start = Some(i),
            (false, Some(s)) => {
                match out.last_mut() {
                    Some(last) if s - last.1 < close => last.1 = i,
                    _ => out.push((s, i)),
                }
                start = None;
            }
            _ => {}
        }
    }
    out
}

fn median(mut v: Vec<f64>) -> f64 {
    if v.is_empty() {
        return 0.0;
    }
    v.sort_by(|a, b| a.partial_cmp(b).unwrap());
    let n = v.len();
    if n % 2 == 1 { v[n / 2] } else { (v[n / 2 - 1] + v[n / 2]) / 2.0 }
}

/// A connected piece of ink (8-connected): bounding box `[x1, x2) x [y1, y2)` and pixel count.
#[derive(Clone, Copy, Debug)]
struct Piece {
    x1: usize,
    y1: usize,
    x2: usize,
    y2: usize,
    area: usize,
}

/// Labels the 8-connected ink pieces; returns the label image (0 = no ink, k = piece k - 1) and the pieces.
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
                for dy in -1i64..=1 {
                    for dx in -1i64..=1 {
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
            }
            pieces.push(p);
        }
    }
    (labels, pieces)
}

/// The script of a band of text, with what it tells about the band's completeness.
#[derive(Clone, Copy, Debug, PartialEq)]
enum Script {
    /// x-height body rows `[start, end)` (band coordinates)
    Latin { body: (usize, usize) },
    /// pitch (em) in pixels
    Chinese { pitch: f64 },
    Unknown,
}

/// The x-height body of a band of Latin text: the longest run of dense rows (a fifth of the
/// densest row or more, the density being the row's ink over the band's ink width), with sparse
/// rows (ascenders, descenders) beside it holding clearly less ink.
fn latin_body(ink: &Array2<bool>, rows: (usize, usize), cols: (usize, usize)) -> Option<(usize, usize)> {
    let d = densities(ink, rows, cols);
    let peak = d.iter().cloned().fold(0.0, f64::max);
    if peak <= 0.0 {
        return None;
    }
    let dense: Vec<bool> = d.iter().map(|&v| v > 0.25 * peak).collect();
    let runs = bands(&dense, 1);
    let &(b0, b1) = runs.iter().max_by_key(|r| r.1 - r.0)?;
    if b1 - b0 < 4 {
        return None;
    }
    // every other row is sparse, and at least two of them lie beside the body
    if runs.len() > 1 || (b0 < 2 && d.len() - b1 < 2) {
        return None;
    }
    let body = d[b0..b1].iter().sum::<f64>() / (b1 - b0) as f64;
    let rest: Vec<f64> = d[..b0].iter().chain(&d[b1..]).cloned().collect();
    let sparse = rest.iter().sum::<f64>() / rest.len().max(1) as f64;
    (sparse <= 0.35 * body).then_some((b0, b1))
}

/// Whether the recogniser read words of Latin letters: four letters at least, and letters for
/// 70 % of what it read (a formula's row reads as symbols and digits).
fn words(read: &[RecChar]) -> bool {
    let chars: Vec<char> = read.iter().flat_map(|c| c.text.chars()).filter(|c| !c.is_whitespace()).collect();
    let letters = chars.iter().filter(|c| c.is_ascii_alphabetic()).count();
    letters >= 4 && letters as f64 >= 0.7 * chars.len() as f64
}

/// Ink of each row of `rows` over the width of `cols`.
fn densities(ink: &Array2<bool>, rows: (usize, usize), cols: (usize, usize)) -> Vec<f64> {
    let span = (cols.1 - cols.0).max(1) as f64;
    (rows.0..rows.1).map(|y| (cols.0..cols.1).filter(|&x| ink[[y, x]]).count() as f64 / span).collect()
}

/// Ideographs (and full-width punctuation, which takes a full cell) among the recognised characters.
fn cjk_cells(chars: &[RecChar]) -> Vec<f64> {
    chars
        .iter()
        .filter(|c| c.text.chars().next().is_some_and(|ch| is_ideograph(ch) || matches!(ch, '\u{3000}'..='\u{303F}' | '\u{FF01}'..='\u{FF5E}')))
        .map(|c| c.x)
        .collect()
}

/// The pitch of a run of Chinese characters: the median step between neighbouring cells.
fn cjk_pitch(xs: &[f64]) -> Option<f64> {
    if xs.len() < 2 {
        return None;
    }
    let mut steps: Vec<f64> = xs.windows(2).map(|p| p[1] - p[0]).filter(|&d| d > 0.0).collect();
    if steps.is_empty() {
        return None;
    }
    // neighbouring characters make the short steps (words may stand apart): the lower quartile
    steps.sort_by(|a, b| a.partial_cmp(b).unwrap());
    let m = steps[(steps.len() - 1) / 4];
    // steps over a skipped character count as two
    let one: Vec<f64> = steps.into_iter().map(|d| if d > 1.6 * m { d / (d / m).round() } else { d }).collect();
    let p = median(one);
    (p > 0.0).then_some(p)
}

/// Chinese characters sit in cells of one pitch, with blank columns between them. Fits the cell
/// grid to the blank columns of a line (`blank[d]`, d counted from where the grid starts), near
/// the recogniser's pitch `p0` (0.8 to 1.25 of it): the pitch and phase whose boundaries fall on
/// blank columns and whose cell centres on ink most often. Returns (pitch, phase): boundaries at
/// `phase + k * pitch`.
fn cjk_grid(blank: &[bool], p0: f64) -> (f64, f64) {
    let n = blank.len();
    let near_blank = |b: f64| {
        let c = b.floor() as i64;
        (c - 1..=c + 1).any(|x| x >= 0 && (x as usize) < n && blank[x as usize])
    };
    let ink_at = |b: f64| {
        let c = b.floor() as i64;
        c >= 0 && (c as usize) < n && !blank[c as usize]
    };
    let mut best = (f64::MIN, p0, 0.0);
    for pi in 0..=90 {
        let p = p0 * (0.8 + 0.005 * pi as f64);
        let mut phase = 0.0;
        while phase < p {
            let (mut hits, mut total) = (0usize, 0usize);
            let mut b = phase;
            while b + p <= n as f64 {
                hits += near_blank(b) as usize + ink_at(b + 0.5 * p) as usize;
                total += 2;
                b += p;
            }
            if total >= 4 {
                let score = hits as f64 / total as f64 - 0.05 * (p / p0 - 1.0).abs();
                if score > best.0 {
                    best = (score, p, phase);
                }
            }
            phase += 0.5;
        }
    }
    (best.1, best.2)
}

struct Reader<'a> {
    rec: Option<&'a mut TextRecognizer>,
}

impl Reader<'_> {
    /// The characters the text recogniser reads in `rgb[rows, cols]` (x in image columns).
    fn read(&mut self, rgb: &Array3<u8>, rows: (usize, usize), cols: (usize, usize)) -> Vec<RecChar> {
        let Some(rec) = self.rec.as_deref_mut() else { return Vec::new() };
        if rows.1 <= rows.0 + 2 || cols.1 <= cols.0 + 2 {
            return Vec::new();
        }
        // a little background above and below, as a text detector's box leaves
        let (h, w, _) = rgb.dim();
        let pad = ((rows.1 - rows.0) / 4).max(2);
        let mut crop = Array3::<u8>::from_elem((rows.1 - rows.0 + 2 * pad, cols.1 - cols.0, 3), 255);
        let bg: [u8; 3] = std::array::from_fn(|k| rgb[[0, 0, k]].max(rgb[[h - 1, w - 1, k]]));
        crop.indexed_iter_mut().for_each(|((_, _, k), v)| *v = bg[k]);
        crop.slice_mut(s![pad..pad + rows.1 - rows.0, .., ..]).assign(&rgb.slice(s![rows.0..rows.1, cols.0..cols.1, ..]));
        let read = rec.recognize_chars(&[crop]).ok().and_then(|mut v| v.pop()).unwrap_or_default();
        read.into_iter().map(|mut c| {
            c.x += cols.0 as f64;
            c
        }).collect()
    }
}

/// Clears cut-off pieces at the edges of `rgb` in place; returns whether anything was cleared.
/// `rec` reads the bands (which script, a Chinese band's pitch); without it every band is judged
/// as unknown script and no side character is taken.
pub fn clear_edge_fragments(rgb: &mut Array3<u8>, rec: Option<&mut TextRecognizer>) -> bool {
    let (h, w, _) = rgb.dim();
    if h < 8 || w < 8 {
        return false;
    }
    let mut reader = Reader { rec };
    let full_ink: Array2<bool> = ink_mask(rgb.view());
    let (labels, pieces) = label(&full_ink);
    let bg = background(rgb);
    // Tall pieces (an integral sign, a big bracket: 0.45 of the height or more) can reach into
    // the line above or below and join it to the formula; lines are found without them, and
    // they are never taken.
    let tall: Vec<bool> = pieces.iter().map(|p| (p.y2 - p.y1) * 100 >= 45 * h).collect();
    let mut ink = full_ink.clone();
    let mut seen = rgb.clone();
    if tall.iter().any(|&t| t) {
        for ((y, x), v) in ink.indexed_iter_mut() {
            let l = labels[[y, x]];
            if l != 0 && tall[l as usize - 1] {
                *v = false;
                for k in 0..3 {
                    seen[[y, x, k]] = bg[k];
                }
            }
        }
    }
    let row_ink: Vec<bool> = (0..h).map(|y| (0..w).any(|x| ink[[y, x]])).collect();
    let rows = bands(&row_ink, 1);
    if rows.len() < 2 {
        return false;
    }
    let ink_cols = |band: (usize, usize)| -> Option<(usize, usize)> {
        let cols: Vec<usize> = (0..w).filter(|&x| (band.0..band.1).any(|y| ink[[y, x]])).collect();
        Some((*cols.first()?, cols.last()? + 1))
    };
    // the content's own side margins: a loose capture leaves blank beside it, a tight crop does not
    let margins = |rest: &[(usize, usize)]| {
        let cols: Vec<usize> = (0..w).filter(|&x| rest.iter().any(|b| (b.0..b.1).any(|y| ink[[y, x]]))).collect();
        cols.first().is_some_and(|&f| f >= 2) && cols.last().is_some_and(|&l| l + 3 <= w)
    };
    // The script of a band, read from its rows profile or by the recogniser.
    let script_of = |band: (usize, usize), reader: &mut Reader, rgb: &Array3<u8>| -> Script {
        let Some(cols) = ink_cols(band) else { return Script::Unknown };
        let read = reader.read(rgb, band, cols);
        let cells = cjk_cells(&read);
        if cells.len() * 2 >= read.len().max(1) {
            // two characters only may stand in separate cells (a matrix's words): their step
            // counts as the pitch only when it could be one for a whole line this high
            let pitch = cjk_pitch(&cells).filter(|&p| cells.len() >= 3 || p <= 1.3 * (band.1 - band.0) as f64);
            if let Some(p0) = pitch {
                let blank: Vec<bool> = (cols.0..cols.1).map(|x| !(band.0..band.1).any(|y| ink[[y, x]])).collect();
                return Script::Chinese { pitch: cjk_grid(&blank, p0).0 };
            }
        }
        match latin_body(&ink, band, cols) {
            Some(body) if words(&read) => Script::Latin { body },
            _ => Script::Unknown,
        }
    };
    // Judges a band touching the top (`at_top`) or bottom edge: Some(true) = a text line whole
    // enough to stay, Some(false) = a cut line to clear, None = not a cut text line.
    let judge = |band: (usize, usize), at_top: bool, next: (usize, usize), rest: &[(usize, usize)], text_only: bool, reader: &mut Reader, rgb: &Array3<u8>| -> (Option<bool>, bool) {
        let height = band.1 - band.0;
        let gap = if next.0 >= band.1 { next.0 - band.1 } else { band.0.saturating_sub(next.1) };
        // a single blank row may part a line of text from the next, not a formula's pieces
        if next.1 - next.0 <= 3 {
            return (None, false);
        }
        let Some(cols) = ink_cols(band) else { return (None, false) };
        let wide = (cols.1 - cols.0) as f64 >= 0.8 * w as f64;
        let inner: Vec<(usize, usize)> = rest.iter().copied().filter(|b| b.0 > 1 && b.1 + 1 < h).collect();
        if !(wide || margins(&inner)) {
            return (None, false);
        }
        if height <= 3 {
            return (if gap >= 2 { Some(false) } else { None }, false);
        }
        let script = script_of(band, reader, rgb);
        // a tall piece reaching into the band (an integral's limits, a matrix's bracket) makes
        // it part of the formula unless it reads as text
        let attached = pieces.iter().zip(&tall).any(|(p, &t)| t && p.y1 < band.1 && p.y2 > band.0);
        if (gap < 2 || text_only || attached) && script == Script::Unknown {
            return (None, false);
        }
        let verdict = match script {
            Script::Latin { body } => {
                let margin = ((0.15 * (body.1 - body.0) as f64).round() as usize).max(2);
                // rows of the band beyond the body on the cut side
                let beyond = if at_top { body.0 } else { height - body.1 };
                if beyond >= margin {
                    Some(true)
                } else if at_top {
                    // cut at or through the mean line: a line of words has ascenders
                    Some(false)
                } else {
                    // A line without descenders ends on its baseline, whose row holds the most
                    // ink (the letters' feet); a cut through the body ends on ordinary rows, and
                    // its body is short against the ascender zone above it.
                    let d = densities(&ink, band, cols);
                    let rows = &d[body.0..body.1];
                    let typical = median(rows.to_vec());
                    let foot = rows[rows.len().saturating_sub(2)..].iter().cloned().fold(0.0, f64::max);
                    Some(foot >= 1.3 * typical && (body.0 as f64) <= 0.7 * (body.1 - body.0) as f64)
                }
            }
            Script::Chinese { pitch } => Some(height as f64 >= KEEP_LINE * CJK_HEIGHT * pitch),
            Script::Unknown => {
                let reference = median(rest.iter().map(|b| (b.1 - b.0) as f64).collect());
                // strokes cross the edge: two runs of ink in the edge row, or three ink pixels
                let y = if at_top { band.0 } else { band.1 - 1 };
                let row: Vec<bool> = (0..w).map(|x| ink[[y, x]]).collect();
                let crossing = bands(&row, 1).len() >= 2 || row.iter().filter(|&&v| v).count() >= 3;
                ((height as f64) < 0.8 * reference && crossing).then_some(false)
            }
        };
        (verdict, !matches!(script, Script::Unknown))
    };
    let mut clear_rows: Vec<(usize, usize)> = Vec::new();
    let (mut top, mut bottom) = (0usize, rows.len());
    let mut text_edge = false;
    // Lines a few pixels join to the formula (a descender over an integral's limit): rows with
    // little ink (4 % of the fullest row) part them; only judged as text.
    let counts: Vec<usize> = (0..h).map(|y| (0..w).filter(|&x| ink[[y, x]]).count()).collect();
    let thin = (counts.iter().max().copied().unwrap_or(0) as f64 * 0.04).max(2.0) as usize;
    let loose = bands(&counts.iter().map(|&c| c > thin).collect::<Vec<_>>(), 1);
    if rows[0].0 <= 1 {
        let (v, text) = judge(rows[0], true, rows[1], &rows[1..], false, &mut reader, &seen);
        text_edge |= text || v == Some(false);
        if v == Some(false) {
            clear_rows.push(rows[0]);
            top = 1;
        } else if let Some(next) = loose.iter().skip(1).find(|b| b.1 - b.0 > 3).filter(|_| v.is_none() && loose[0].0 <= 1 && loose[0].1 < rows[0].1) {
            // judged with its thin rows (descenders), cleared by the pieces whose middle is above them
            let (v, _) = judge((loose[0].0, next.0), true, *next, &loose[1..], true, &mut reader, &seen);
            // only a cleared line tells of a loose capture (a formula's last row may read as words)
            text_edge |= v == Some(false);
            if v == Some(false) {
                clear_rows.push(loose[0]);
            }
        }
    }
    if rows[rows.len() - 1].1 + 1 >= h && bottom - top > 1 {
        let last = rows[rows.len() - 1];
        let (v, text) = judge(last, false, rows[rows.len() - 2], &rows[top..rows.len() - 1], false, &mut reader, &seen);
        text_edge |= text || v == Some(false);
        if v == Some(false) {
            clear_rows.push(last);
            bottom -= 1;
        } else if let Some(prev) = loose.iter().rev().skip(1).find(|b| b.1 - b.0 > 3).filter(|_| v.is_none() && loose[loose.len() - 1].1 + 1 >= h && loose[loose.len() - 1].0 > last.0) {
            let n = loose.len();
            let (v, _) = judge((prev.1, loose[n - 1].1), false, *prev, &loose[..n - 1], true, &mut reader, &seen);
            text_edge |= v == Some(false);
            if v == Some(false) {
                clear_rows.push(loose[n - 1]);
            }
        }
    }
    // a cleared line: its pieces, those whose middle lies in it (a descender reaching out of a
    // loose band); a tall piece reaching into it stays
    let mut clear_pieces: Vec<usize> = Vec::new();
    for &(a, b) in &clear_rows {
        clear_pieces.extend((0..pieces.len()).filter(|&i| {
            let p = pieces[i];
            let mid = (p.y1 + p.y2) / 2;
            !tall[i] && mid >= a && mid < b && (p.y1 >= a || p.y2 <= b) && p.y2 - p.y1 <= 2 * (b - a)
        }));
    }
    // Side characters, band by band, only in a capture with a text line at the top or bottom.
    if text_edge {
        for &band in &rows[top..bottom] {
            let inside: Vec<usize> = (0..pieces.len()).filter(|&i| !tall[i] && !clear_pieces.contains(&i) && pieces[i].y1 >= band.0 && pieces[i].y2 <= band.1).collect();
            let band_ink: usize = inside.iter().map(|&i| pieces[i].area).sum::<usize>().max(1);
            for left in [true, false] {
                let edge: Vec<usize> = inside.iter().copied().filter(|&i| if left { pieces[i].x1 == 0 } else { pieces[i].x2 == w }).collect();
                if edge.is_empty() {
                    continue;
                }
                let take = side_cut(&pieces, &inside, &edge, left, w, &ink, &seen, &mut reader);
                if take.iter().map(|&i| pieces[i].area).sum::<usize>() * 10 <= band_ink * 3 {
                    clear_pieces.extend(take);
                }
            }
        }
    }
    if clear_pieces.is_empty() {
        return false;
    }
    // a cleared piece takes its anti-aliased rim (blank pixels next to it) with it
    for &i in &clear_pieces {
        let p = pieces[i];
        let id = i as u32 + 1;
        for y in p.y1.saturating_sub(1)..(p.y2 + 1).min(h) {
            for x in p.x1.saturating_sub(1)..(p.x2 + 1).min(w) {
                let own = labels[[y, x]] == id;
                let rim = labels[[y, x]] == 0
                    && (y.saturating_sub(1)..(y + 2).min(h)).any(|yy| (x.saturating_sub(1)..(x + 2).min(w)).any(|xx| labels[[yy, xx]] == id));
                if own || rim {
                    for k in 0..3 {
                        rgb[[y, x, k]] = bg[k];
                    }
                }
            }
        }
    }
    true
}

/// The background: per channel median of the border pixels.
fn background(rgb: &Array3<u8>) -> [u8; 3] {
    let (h, w, _) = rgb.dim();
    let mut border: [Vec<u8>; 3] = [Vec::new(), Vec::new(), Vec::new()];
    for x in 0..w {
        for y in [0, h - 1] {
            for k in 0..3 {
                border[k].push(rgb[[y, x, k]]);
            }
        }
    }
    for y in 0..h {
        for x in [0, w - 1] {
            for k in 0..3 {
                border[k].push(rgb[[y, x, k]]);
            }
        }
    }
    std::array::from_fn(|k| {
        border[k].sort_unstable();
        border[k][border[k].len() / 2]
    })
}

/// The pieces of the character cut by the left (`left`) or right edge of a band that go: those
/// of a character showing less than [`KEEP_CHAR`] of its width. `edge` are the band's pieces
/// touching that edge, `inside` all the band's pieces.
#[allow(clippy::too_many_arguments)]
fn side_cut(pieces: &[Piece], inside: &[usize], edge: &[usize], left: bool, w: usize, ink: &Array2<bool>, rgb: &Array3<u8>, reader: &mut Reader) -> Vec<usize> {
    // distance from the edge
    let near = |i: usize| if left { pieces[i].x1 } else { w - pieces[i].x2 };
    let far = |i: usize| if left { pieces[i].x2 } else { w - pieces[i].x1 };
    // the text line the cut character sits in: rows of the pieces near the edge overlapping it,
    // tall ones (a formula's fraction or bracket) aside
    let (e1, e2) = (edge.iter().map(|&i| pieces[i].y1).min().unwrap(), edge.iter().map(|&i| pieces[i].y2).max().unwrap());
    let near_reach = 3 * (e2 - e1).max(8);
    let cand: Vec<usize> = inside.iter().copied().filter(|&i| near(i) < near_reach && pieces[i].y1 < e2 && pieces[i].y2 > e1).collect();
    let hm = median(cand.iter().map(|&i| (pieces[i].y2 - pieces[i].y1) as f64).collect());
    let mut local: Vec<usize> = cand.into_iter().filter(|&i| edge.contains(&i) || (pieces[i].y2 - pieces[i].y1) as f64 <= 2.0 * hm).collect();
    let (y1, y2) = (local.iter().map(|&i| pieces[i].y1).min().unwrap(), local.iter().map(|&i| pieces[i].y2).max().unwrap());
    let line_h = (y2 - y1) as f64;
    let reach = (8.0 * line_h) as usize;
    local = inside.iter().copied().filter(|&i| near(i) < reach && pieces[i].y1 >= y1.saturating_sub(1) && pieces[i].y2 <= y2 + 1).collect();
    for &i in edge {
        if !local.contains(&i) {
            local.push(i);
        }
    }
    // the script of the characters nearest the edge (further in may be the formula)
    let span = (4.0 * line_h) as usize;
    let cols = if left { (0, span.min(w)) } else { (w.saturating_sub(span), w) };
    let mut read = reader.read(rgb, (y1, y2), cols);
    read.sort_by(|a, b| {
        let (da, db) = if left { (a.x, b.x) } else { (-a.x, -b.x) };
        da.partial_cmp(&db).unwrap()
    });
    read.retain(|c| !c.text.trim().is_empty());
    read.truncate(4);
    let cells = cjk_cells(&read);
    let chinese = !cells.is_empty() && cells.len() * 2 >= read.len();
    let latin = {
        let letters = read.iter().filter(|c| c.text.chars().all(|ch| ch.is_ascii_alphabetic())).count();
        letters >= 2 && letters * 4 >= read.len() * 3
    };
    let full = reader.read(rgb, (y1, y2), if left { (0, reach.min(w)) } else { (w.saturating_sub(reach), w) });
    let cells_full = cjk_cells(&full);
    // the cut character's pieces: those touching the edge, and those over the same columns
    let mut take: Vec<usize> = edge.to_vec();
    let visible: f64;
    let expected: f64;
    if chinese {
        // cells on the character pitch: the first boundary inside from the edge ends the cut cell
        let p0 = cjk_pitch(&cells_full).filter(|p| (0.8 * line_h..1.4 * line_h).contains(p)).unwrap_or(line_h / CJK_HEIGHT);
        let blank: Vec<bool> = (0..reach.min(w))
            .map(|d| {
                let x = if left { d } else { w - 1 - d };
                !(y1..y2).any(|y| ink[[y, x]])
            })
            .collect();
        let (em, phase) = cjk_grid(&blank, p0);
        let end = if phase < 0.1 * em { phase + em } else { phase };
        take = local.iter().copied().filter(|&i| (far(i) as f64) <= end + 1.0 && (near(i) as f64) < end).collect();
        if take.is_empty() {
            return take;
        }
        // ink columns of the cut cell against those of whole cells (median)
        let col_ink = |a: f64, b: f64| -> f64 {
            let (a, b) = (a.max(0.0) as usize, (b.min(w as f64)) as usize);
            (a..b).filter(|&d| {
                let x = if left { d } else { w - 1 - d };
                (y1..y2).any(|y| ink[[y, x]])
            }).count() as f64
        };
        visible = col_ink(0.0, end);
        let whole: Vec<f64> = (0..6).map(|k| end + k as f64 * em).filter(|&a| a + em <= reach as f64).map(|a| col_ink(a, a + em)).filter(|&v| v > 0.0).collect();
        expected = median(whole).max(1.0);
    } else if latin {
        loop {
            let span = take.iter().map(|&i| far(i)).max().unwrap();
            let more: Vec<usize> = local.iter().copied().filter(|i| !take.contains(i) && near(*i) < span).collect();
            if more.is_empty() {
                break;
            }
            take.extend(more);
        }
        visible = take.iter().map(|&i| far(i)).max().unwrap() as f64;
        // a letter's width: the median of the whole letters near the edge (marks and dots aside)
        let widths: Vec<f64> = local.iter().copied().filter(|i| !take.contains(i) && (pieces[*i].y2 - pieces[*i].y1) as f64 >= 0.4 * line_h).map(|i| (pieces[i].x2 - pieces[i].x1) as f64).collect();
        expected = median(widths).max(1.0);
    } else {
        // neither Chinese nor words: maybe a formula's glyph, left alone
        return Vec::new();
    }
    let share = visible / expected;
    if share >= KEEP_CHAR { Vec::new() } else { take }
}
