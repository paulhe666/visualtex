//! Stage 3: is the capture one display formula, or a page? It is one display when the formula
//! boxes hold its ink, or when none of its lines is prose (words inside a display's lines, a note at
//! a row end, pieces the boxes missed belong to the display). On a page, display lines (text on a
//! line of its own is text, unless it sits in a formula's structure; user 2026-12-02) become display
//! boxes.

use ndarray::ArrayView3;

use crate::formula_det::{FormulaBox, FormulaKind};
use crate::formula_lines;
use crate::layout::{self, Block};
use crate::Result;

/// `_FORMULA_DOMINANT_MIN_INK_COVERAGE`
const FORMULA_DOMINANT_MIN_INK_COVERAGE: f64 = 0.95;

/// The display lines of a page as display boxes (see `mixed_after_prep`): visual lines are blocks
/// chained by vertical overlap; a line is a display line when it holds a formula box, starts more
/// than 1.5 em right of the page's left margin, and its text is not dominant prose (narrower than
/// its formulas, or not prose). Display lines closer than 1.2 em become one box (kind Isolated), with at most
/// one equation number (a second numbered line starts the next display); the formula boxes inside it go, the
/// others stay.
pub(super) fn group_display_lines(boxes: Vec<FormulaBox>, texts: &[Block]) -> Vec<FormulaBox> {
    #[derive(Clone)]
    struct Item {
        r: [f64; 4],
        text: Option<String>,
    }
    let mut items: Vec<Item> = boxes.iter().map(|f| Item { r: f.xyxy(), text: None }).collect();
    items.extend(texts.iter().map(|t| Item { r: layout::box_to_xyxy(&t.bbox), text: Some(t.text.clone()) }));
    if items.is_empty() || texts.is_empty() {
        return boxes;
    }
    let mut heights: Vec<f64> = texts.iter().map(|t| { let r = layout::box_to_xyxy(&t.bbox); r[3] - r[1] }).collect();
    heights.sort_by(|a, b| a.total_cmp(b));
    let em = heights[heights.len() / 2].max(4.0);
    let margin = items.iter().map(|i| i.r[0]).fold(f64::MAX, f64::min);
    // visual lines: chained by vertical overlap of half the smaller height
    let n = items.len();
    let mut line: Vec<usize> = (0..n).collect();
    fn root(l: &mut [usize], mut i: usize) -> usize {
        while l[i] != i {
            l[i] = l[l[i]];
            i = l[i];
        }
        i
    }
    for a in 0..n {
        for b in a + 1..n {
            let (ra, rb) = (items[a].r, items[b].r);
            let ov = ra[3].min(rb[3]) - ra[1].max(rb[1]);
            if ov >= 0.5 * (ra[3] - ra[1]).min(rb[3] - rb[1]) {
                let (x, y) = (root(&mut line, a), root(&mut line, b));
                line[x] = y;
            }
        }
    }
    let mut groups: std::collections::BTreeMap<usize, Vec<usize>> = Default::default();
    for i in 0..n {
        let r = root(&mut line, i);
        groups.entry(r).or_default().push(i);
    }
    // display lines: (top, bottom, x1, x2) and whether the line carries an equation number
    let mut displays: Vec<([f64; 4], bool)> = Vec::new();
    for members in groups.values() {
        let has_formula = members.iter().any(|&i| items[i].text.is_none());
        if !has_formula {
            continue;
        }
        let x1 = members.iter().map(|&i| items[i].r[0]).fold(f64::MAX, f64::min);
        let x2 = members.iter().map(|&i| items[i].r[2]).fold(f64::MIN, f64::max);
        let y1 = members.iter().map(|&i| items[i].r[1]).fold(f64::MAX, f64::min);
        let y2 = members.iter().map(|&i| items[i].r[3]).fold(f64::MIN, f64::max);
        let text_w: f64 = members.iter().filter(|&&i| items[i].text.is_some()).map(|&i| items[i].r[2] - items[i].r[0]).sum();
        let formula_w: f64 = members.iter().filter(|&&i| items[i].text.is_none()).map(|&i| items[i].r[2] - items[i].r[0]).sum();
        let words: Vec<&str> = members.iter().filter_map(|&i| items[i].text.as_deref()).collect();
        // a note set off from the formulas by a wide space (`\qquad`): a display row with its note
        let note = members.iter().filter(|&&i| items[i].text.is_some()).all(|&i| {
            members.iter().filter(|&&j| items[j].text.is_none()).all(|&j| (items[i].r[0] - items[j].r[2]).max(items[j].r[0] - items[i].r[2]) >= em)
        });
        // a centred line is a display unless its text takes the most width (the rows of a centred
        // block of short text and formulas: 第一组： ... 的本征矢); a line at the margin only when it is a
        // display row with its note
        let centred = x1 > margin + 1.5 * em;
        let prose = if centred { !note && text_w >= formula_w && is_prose_line(&words.join(" ")) } else { line_is_prose(&words.join(" "), text_w, formula_w, note) };
        if (centred || note) && !prose {
            let numbered = words.iter().any(|w| layout::is_formula_label_text(w));
            displays.push(([y1, y2, x1, x2], numbered));
        }
    }
    if displays.is_empty() {
        return boxes;
    }
    displays.sort_by(|a, b| a.0[0].total_cmp(&b.0[0]));
    // close display lines are one display, which carries at most one equation number: a second numbered line
    // is the next equation
    let mut merged: Vec<([f64; 4], bool)> = Vec::new();
    for (d, numbered) in displays {
        match merged.last_mut() {
            Some((m, has_number)) if d[0] - m[1] < 1.2 * em && !(*has_number && numbered) => {
                m[1] = m[1].max(d[1]);
                m[2] = m[2].min(d[2]);
                m[3] = m[3].max(d[3]);
                *has_number |= numbered;
            }
            _ => merged.push((d, numbered)),
        }
    }
    let merged: Vec<[f64; 4]> = merged.into_iter().map(|(m, _)| m).collect();
    let mut out: Vec<FormulaBox> = Vec::new();
    let inside = |f: &FormulaBox, m: &[f64; 4]| {
        let r = f.xyxy();
        let (cx, cy) = ((r[0] + r[2]) / 2.0, (r[1] + r[3]) / 2.0);
        cx >= m[2] && cx <= m[3] && cy >= m[0] && cy <= m[1]
    };
    for f in &boxes {
        if !merged.iter().any(|m| inside(f, m)) {
            out.push(f.clone());
        }
    }
    for m in &merged {
        let template = boxes.iter().find(|f| inside(f, m)).cloned();
        if let Some(mut f) = template {
            f.box_ = layout::xyxy_to_box(m[2], m[0], m[3], m[1]);
            f.kind = FormulaKind::Isolated;
            out.push(f);
        }
    }
    out
}

/// VisualTeX: whether a line of the capture is prose: the text recogniser's blocks on it take at
/// least half of the line's width (formula boxes reaching over half of its height share the line),
/// and that text reads as prose (Chinese, or two words or more, no mathematical symbol). A word or a
/// note inside a display's line, or a piece of a formula the boxes missed, is no prose line.
pub(super) fn has_prose_line(texts: &[Block], formulas: &[FormulaBox]) -> bool {
    texts.iter().any(|t| {
        let [_, ty1, _, ty2] = layout::box_to_xyxy(&t.bbox);
        let band = (ty2 - ty1).max(1.0);
        let on_line = |y1: f64, y2: f64| (y2.min(ty2) - y1.max(ty1)).max(0.0) >= 0.5 * band.min(y2 - y1);
        let line_texts: Vec<&Block> = texts
            .iter()
            .filter(|o| {
                let [_, y1, _, y2] = layout::box_to_xyxy(&o.bbox);
                on_line(y1, y2)
            })
            .collect();
        let text_w: f64 = line_texts.iter().map(|o| {
            let [x1, _, x2, _] = layout::box_to_xyxy(&o.bbox);
            x2 - x1
        }).sum();
        let formula_w: f64 = formulas
            .iter()
            .filter(|f| {
                let [_, y1, _, y2] = f.xyxy();
                (y2.min(ty2) - y1.max(ty1)).max(0.0) >= 0.5 * band
            })
            .map(|f| {
                let [x1, _, x2, _] = f.xyxy();
                x2 - x1
            })
            .sum();
        let words: Vec<&str> = line_texts.iter().map(|o| o.text.as_str()).collect();
        // a note set off from the formulas on its line by a wide space (`\qquad`) is no prose
        let line_formulas: Vec<[f64; 4]> = formulas
            .iter()
            .map(|f| f.xyxy())
            .filter(|r| (r[3].min(ty2) - r[1].max(ty1)).max(0.0) >= 0.5 * band)
            .collect();
        let note = !line_formulas.is_empty()
            && line_texts.iter().all(|o| {
                let [x1, _, x2, _] = layout::box_to_xyxy(&o.bbox);
                // one text-line height (about 1.4 em: a `\qquad` is 2 em, prose spacing far less)
                line_formulas.iter().all(|r| (x1 - r[2]).max(r[0] - x2) >= band)
            });
        line_is_prose(&words.join(" "), text_w, formula_w, note)
    })
}

/// Whether a line's text makes it a prose line: it reads as prose and is no note set off by a wide
/// space, and either holds real prose (6 Chinese characters or 3 words or more, however wide the
/// inline formulas around them) or takes as much width as the formulas. A connective or a short note
/// inside a display (`\text{且}`, `\text{其他情况}`) stays below that.
pub(super) fn line_is_prose(words: &str, text_w: f64, formula_w: f64, note: bool) -> bool {
    if note || !is_prose_line(words) {
        return false;
    }
    let han = words.chars().filter(|&c| crate::cjk::is_ideograph(c)).count();
    let latin = words.split(|c: char| !c.is_ascii_alphabetic()).filter(|w| w.len() >= 2).count();
    han >= 6 || latin >= 3 || text_w >= formula_w
}

/// Whether a line read by the text recogniser is prose: Chinese, or at least two words of two or more
/// letters, and no mathematical symbol (relations, operators, scripts, Greek letters).
pub(super) fn is_prose_line(text: &str) -> bool {
    let math = |c: char| "=<>+^_/\\|\u{2202}\u{222b}\u{2211}\u{220f}\u{221a}\u{221e}\u{00b1}\u{00d7}\u{00b7}\u{2264}\u{2265}\u{2248}\u{2260}\u{2192}\u{2190}\u{2208}\u{2207}\u{2032}".contains(c) || ('\u{0370}'..='\u{03FF}').contains(&c);
    if text.chars().any(math) {
        return false;
    }
    if text.chars().any(crate::cjk::is_ideograph) {
        return true;
    }
    text.split(|c: char| !c.is_ascii_alphabetic()).filter(|w| w.len() >= 2).count() >= 2
}

pub(super) fn is_formula_dominant_image(rgb: ArrayView3<u8>, boxes: &[FormulaBox]) -> Result<bool> {
    if boxes.is_empty() || boxes.iter().any(|b| b.kind != FormulaKind::Isolated) {
        return Ok(false);
    }
    let rects: Vec<Vec<[f64; 2]>> = boxes.iter().map(|b| b.box_.to_vec()).collect();
    Ok(formula_lines::formula_boxes_ink_coverage(rgb, &rects)? >= FORMULA_DOMINANT_MIN_INK_COVERAGE)
}
