//! Equation numbers printed beside a display formula: upstream 0.3.5 `equation_numbers.py` (commit
//! 52185f8), used as the single place where a formula's number is found.
//!
//! A number is a small bracketed group on the right, across a blank lane from the formula and level
//! with it. It is cut off the image and read on its own; the reading must be a number such as `1.31`,
//! `3.60a` or `2-4`. The formula is then read without it and the number is written as `\tag{..}`.

use ndarray::{s, Array3, ArrayView3, Axis};
use regex::Regex;
use std::sync::OnceLock;

use crate::ink::{ink_mask, row_bands};

fn number_re() -> &'static Regex {
    static R: OnceLock<Regex> = OnceLock::new();
    R.get_or_init(|| Regex::new(r"^[0-9]{1,4}(?:[.-][0-9]{1,4}){0,3}[a-zA-Z]?$").unwrap())
}

fn explicit_re() -> &'static Regex {
    static R: OnceLock<Regex> = OnceLock::new();
    R.get_or_init(|| Regex::new(r"\\(?:tag\s*\*?\s*\{\s*([^{}]+?)\s*\}|eqno\s*(\([^()]+\)))\s*$").unwrap())
}

/// NFKC for the characters a number can hold: full-width ASCII and the ideographic space.
fn nfkc_ascii(text: &str) -> String {
    text.chars()
        .map(|c| match c {
            '\u{FF01}'..='\u{FF5E}' => char::from_u32(c as u32 - 0xFEE0).unwrap_or(c),
            '\u{3000}' => ' ',
            _ => c,
        })
        .collect()
}

/// Upstream `read_equation_number`: the number in `text` (`(1.31)` or, unless `parenthesized`, `1.31`).
pub fn read_equation_number(text: &str, parenthesized: bool) -> Option<String> {
    let value: String = nfkc_ascii(text).split_whitespace().collect();
    let value = if value.starts_with('(') && value.ends_with(')') && value.len() >= 2 {
        value[1..value.len() - 1].to_string()
    } else if parenthesized {
        return None;
    } else {
        value
    };
    number_re().is_match(&value).then_some(value)
}

/// Upstream `split_equation_number`: a reading that ends in `\tag{..}` or `\eqno(..)` split into the
/// formula and its number.
pub fn split_equation_number(text: &str) -> (String, Option<String>) {
    if let Some(m) = explicit_re().captures(text) {
        let raw = m.get(1).or_else(|| m.get(2)).map(|g| g.as_str()).unwrap_or("");
        if let Some(v) = read_equation_number(raw, false) {
            let start = m.get(0).unwrap().start();
            return (text[..start].trim_end().to_string(), Some(v));
        }
    }
    (text.to_string(), None)
}

/// Upstream `with_equation_number`: the formula with its number as `\tag{..}` on a line of its own.
pub fn with_equation_number(text: &str, number: &str) -> String {
    let (body, _) = split_equation_number(text);
    format!("{}\n\\tag{{{}}}", body.trim_end(), number)
}

/// Upstream `separate_equation_number`: (the formula, the number's crop) when a number sits on the
/// right of a dark-on-light image.
pub fn separate_equation_number(rgb: ArrayView3<u8>) -> Option<(Array3<u8>, Array3<u8>)> {
    let (height, width, _) = rgb.dim();
    if height < 12 || width < 64 {
        return None;
    }
    let mask = ink_mask(rgb);
    let col_ink: Vec<bool> = mask.axis_iter(Axis(1)).map(|c| c.iter().any(|&v| v)).collect();
    let columns = row_bands(&col_ink);
    if columns.len() < 2 {
        return None;
    }
    let last_right = columns[columns.len() - 1].1;
    for k in (0..columns.len() - 1).rev() {
        let last_body = columns[k].1;
        let left = columns[k + 1].0;
        if (left as f64) < width as f64 * 0.62 {
            break;
        }
        let gap = left as i64 - last_body as i64 - 1;
        if gap < 10 {
            continue;
        }
        let group = mask.slice(s![.., left..=last_right]);
        let rows: Vec<usize> = (0..height).filter(|&y| group.row(y).iter().any(|&v| v)).collect();
        let (top, bottom) = (rows[0], rows[rows.len() - 1] + 1);
        let label = group.slice(s![top..bottom, ..]);
        let (size, span) = label.dim();
        if !((8f64.max(width as f64 * 0.008)) <= size as f64 && (1.0..=5.2).contains(&(span as f64 / size as f64))) {
            continue;
        }
        if (gap as f64) < size as f64 * 1.55 || !has_brackets(&label.to_owned()) {
            continue;
        }
        let body_rows: Vec<usize> = (0..height).filter(|&y| mask.slice(s![y, ..left]).iter().any(|&v| v)).collect();
        let center = (top + bottom) as f64 / 2.0;
        if let (Some(&first), Some(&last)) = (body_rows.first(), body_rows.last()) {
            if first as f64 <= center && center <= last as f64 {
                let body_right = (last_body + 1 + 6.min(gap as usize / 2)).min(width);
                let body = rgb.slice(s![.., ..body_right, ..]).to_owned();
                let label_img = rgb
                    .slice(s![top.saturating_sub(3)..(bottom + 3).min(height), left.saturating_sub(3)..(last_right + 4).min(width), ..])
                    .to_owned();
                return Some((body, label_img));
            }
        }
    }
    None
}

/// Upstream `_has_brackets`: both ends of the group curve like round brackets.
fn has_brackets(label: &ndarray::Array2<bool>) -> bool {
    let (height, width) = label.dim();
    let end = 3.max(height / 3).min(width);
    for side in 0..2 {
        // the first ink column per row, from the outer edge inwards
        let first: Vec<usize> = (0..height)
            .filter_map(|y| {
                (0..end).find(|&i| {
                    let x = if side == 0 { i } else { width - 1 - i };
                    label[[y, x]]
                })
            })
            .collect();
        if (first.len() as f64) < height as f64 * 0.7 {
            return false;
        }
        let band = 1.max(first.len() / 5);
        let med = |v: &[usize]| -> f64 {
            let mut v = v.to_vec();
            v.sort_unstable();
            let n = v.len();
            if n % 2 == 1 { v[n / 2] as f64 } else { (v[n / 2 - 1] + v[n / 2]) as f64 / 2.0 }
        };
        let lowest = *first.iter().min().unwrap() as f64;
        if med(&first[..band]).min(med(&first[first.len() - band..])) - lowest < 1.0 {
            return false;
        }
    }
    true
}

/// Upstream 0.3.5 `bind_equation_numbers`: a text block that is only a bracketed number, right of a
/// display formula and level with it (nothing else between them), becomes that display's `\tag{..}`.
/// Returns the text blocks that stay text.
pub fn bind_equation_numbers(formulas: &mut [crate::layout::Block], texts: Vec<crate::layout::Block>) -> Vec<crate::layout::Block> {
    use crate::layout::box_to_xyxy;
    if formulas.is_empty() || texts.is_empty() {
        return texts;
    }
    let displays: Vec<(usize, [f64; 4])> = formulas
        .iter()
        .enumerate()
        .filter(|(_, b)| b.kind == "isolated" || b.kind == "display_formula" || b.is_display == Some(true))
        .map(|(i, b)| (i, box_to_xyxy(&b.bbox)))
        .collect();
    if displays.is_empty() {
        return texts;
    }
    let text_boxes: Vec<[f64; 4]> = texts.iter().map(|b| box_to_xyxy(&b.bbox)).collect();
    let formula_boxes: Vec<[f64; 4]> = formulas.iter().map(|b| box_to_xyxy(&b.bbox)).collect();
    let mut assigned = std::collections::HashSet::new();
    let mut prose = Vec::new();
    for (tag_index, block) in texts.into_iter().enumerate() {
        let [left, top, _, bottom] = text_boxes[tag_index];
        let Some(number) = read_equation_number(&block.text, true) else {
            prose.push(block);
            continue;
        };
        let height = bottom - top;
        let center = (top + bottom) / 2.0;
        let mut candidates: Vec<(usize, f64, f64)> = Vec::new();
        for &(index, [_, y1, right, y2]) in &displays {
            let level = left - right >= 2f64.max(height * 0.2) && y1 - height * 0.15 <= center && center <= y2 + height * 0.15;
            let text_between = text_boxes.iter().enumerate().any(|(other, &[x1, ty1, x2, ty2])| {
                other != tag_index && x2.min(left) - x1.max(right) > height * 0.15 && ty1 <= center && center <= ty2
            });
            let formula_between = formula_boxes
                .iter()
                .enumerate()
                .any(|(other, &[x1, fy1, _, fy2])| other != index && right <= x1 && x1 < left && fy1 <= center && center <= fy2);
            if level && !text_between && !formula_between {
                candidates.push((index, right, (center - (y1 + y2) / 2.0).abs()));
            }
        }
        let best = candidates.iter().min_by(|a, b| a.2.partial_cmp(&b.2).unwrap_or(std::cmp::Ordering::Equal).then(b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal)));
        let Some(&(index, _, _)) = best else {
            prose.push(block);
            continue;
        };
        let existing = split_equation_number(&formulas[index].text).1;
        if assigned.contains(&index) || existing.as_deref().is_some_and(|e| e != number) {
            prose.push(block);
            continue;
        }
        formulas[index].text = with_equation_number(&formulas[index].text, &number);
        assigned.insert(index);
    }
    prose
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn numbers() {
        assert_eq!(read_equation_number("( 1 . 3 1 )", false).as_deref(), Some("1.31"));
        assert_eq!(read_equation_number("（３.６０a）", true).as_deref(), Some("3.60a"));
        assert_eq!(read_equation_number("1.31", true), None);
        assert_eq!(read_equation_number("(x+1)", false), None);
        assert_eq!(split_equation_number("a=b \\tag{2.4}"), ("a=b".to_string(), Some("2.4".to_string())));
        assert_eq!(split_equation_number("a=b \\eqno(2.4)").1.as_deref(), Some("2.4"));
        assert_eq!(with_equation_number("a=b \\tag{9}", "2.4"), "a=b\n\\tag{2.4}");
    }
}
