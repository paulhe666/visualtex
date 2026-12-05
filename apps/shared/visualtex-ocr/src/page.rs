//! The page as Markdown (stage 7, the engine's one writer of the page's text).
//!
//! First every line is cleaned ([`peel_text`]): text the formula model wrote into an inline formula at its start
//! or end (`\text{价} x`, `x = 1 \text{，}`) is moved out of it, and an inline formula of text only becomes text.
//! A display formula stays whole. Text between two pieces of math stays `\text{...}`.
//!
//! Then the printed lines are joined into paragraphs ([`paragraphs`]): a line wrapped at the page's edge
//! continues on the next one, which is not a new paragraph or list item.
//!
//! [`markdown`] writes the paragraphs: inline formulas `$...$` with a space beside them only next to Latin text,
//! display formulas `$$\n...\n$$` on lines of their own, a paragraph holding a display formula set off by blank
//! lines; a bracket pair read in two widths is made one. The OCR service builds its
//! rows from the same [`paragraphs`].

use crate::latex::pystr::strip;
use crate::equation_numbers::{split_equation_number, with_equation_number};
use crate::layout::{self, Block};

/// Blocks that hold LaTeX: recognised by the formula model, or typed as a formula by the layout.
pub fn is_formula_block(b: &Block) -> bool {
    matches!(b.source.as_str(), "formula_rec" | "formula_fallback") || matches!(b.kind.as_str(), "isolated" | "embedding" | "formula")
}

/// One part of a cleaned line: a text block, an inline formula, or a display formula with its equation
/// number (written as `\\tag{..}` by [`display_latex`]).
#[derive(Clone, Debug, PartialEq)]
pub enum Part {
    Text(String),
    Inline(String),
    Display(String, Option<String>),
}

/// A display formula's LaTeX: its number as `\\tag{..}` on a line of its own when numbers are kept.
pub fn display_latex(latex: &str, number: Option<&str>, keep_numbers: bool) -> String {
    match number {
        Some(number) if keep_numbers => with_equation_number(latex, number),
        _ => latex.to_string(),
    }
}

fn is_display_block(b: &Block) -> bool {
    b.is_display == Some(true) || b.kind == "isolated"
}

/// A line of [`layout::merged_text_lines`] as parts. A display formula stays whole (its text is part of the
/// equation); an inline formula's text at its edges is moved out ([`peel_text`]) and joins the text beside it (one
/// part, no space between CJK). Other formula blocks count as inline formulas; the other text blocks stay parts of
/// their own ([`markdown`] and the rows join them).
fn line_parts(line: &[&Block]) -> Vec<Part> {
    let mut parts = Vec::new();
    // the last part is text moved out of a formula: the next text joins it
    let mut glue = false;
    for b in line {
        let text = strip(&b.text);
        if text.is_empty() {
            continue;
        }
        if is_display_block(b) {
            let (latex, number) = split_equation_number(text);
            parts.push(Part::Display(latex, number));
            glue = false;
        } else if b.kind == "embedding" || (is_formula_block(b) && b.kind != "text") {
            let (before, core, after) = peel_text(text);
            let moved = before.is_some();
            if let Some(t) = before {
                join_text(&mut parts, &t);
            }
            glue = moved && core.is_empty();
            if !core.is_empty() {
                parts.push(Part::Inline(core));
            }
            if let Some(t) = after {
                parts.push(Part::Text(t));
                glue = true;
            }
        } else if glue {
            join_text(&mut parts, text);
            glue = false;
        } else {
            parts.push(Part::Text(text.to_string()));
        }
    }
    parts
}

/// Appends text to the last part when it is text (a space only where `needs_space` wants one).
fn join_text(parts: &mut Vec<Part>, text: &str) {
    if let Some(Part::Text(run)) = parts.last_mut() {
        if needs_space(run.chars().next_back(), text.chars().next()) {
            run.push(' ');
        }
        run.push_str(text);
    } else {
        parts.push(Part::Text(text.to_string()));
    }
}

/// A printed line for [`paragraphs`]: its parts and where it sits.
struct PageLine {
    parts: Vec<Part>,
    x1: f64,
    y1: f64,
    x2: f64,
    y2: f64,
    column: Option<i64>,
    display: bool,
}

/// The cleaned lines joined into paragraphs, as OCR tools do it from the layout: a line continues on the next
/// one when both are lines of text (no display formula) in the same column, the next sits right below at the
/// usual line spacing (at most 0.8 of a line's height between them), the line reached the column's right edge
/// (it was wrapped: within 2.5 line heights, 4 for a line of Latin text, which wraps whole words), and the next
/// is not indented against it (a first-line indent starts a paragraph; after the first line of a list item its
/// lines may start up to the marker's width further right, a hanging indent) and does not start a list item
/// (`(1)`, `1.`, `(a)`, `①`, `一、`). Joined like the text of a line (no space between CJK), a word hyphenated at the
/// line's end made whole again.
pub fn paragraphs(blocks: &[Block]) -> Vec<Vec<Part>> {
    let lines: Vec<PageLine> = layout::merged_text_lines(blocks)
        .iter()
        .map(|line| {
            let (mut x1, mut y1, mut x2, mut y2) = (f64::MAX, f64::MAX, f64::MIN, f64::MIN);
            for b in line {
                let r = layout::box_to_xyxy(&b.bbox);
                x1 = x1.min(r[0]);
                y1 = y1.min(r[1]);
                x2 = x2.max(r[2]);
                y2 = y2.max(r[3]);
            }
            let parts = line_parts(line);
            let display = parts.iter().any(|p| matches!(p, Part::Display(..)));
            PageLine { parts, x1, y1, x2, y2, column: line.first().and_then(|b| b.column), display }
        })
        .collect();
    let mut heights: Vec<f64> = lines.iter().filter(|l| !l.display).map(|l| l.y2 - l.y1).collect();
    heights.sort_by(f64::total_cmp);
    let h = heights.get(heights.len() / 2).copied().unwrap_or(0.0);
    let right_edge = |column: Option<i64>| {
        lines.iter().filter(|l| !l.display && l.column == column).fold(f64::MIN, |right, l| right.max(l.x2))
    };
    let mut out: Vec<Vec<Part>> = Vec::new();
    let mut last: Option<usize> = None;
    for (i, line) in lines.iter().enumerate() {
        if let Some(p) = last {
            if continues(&lines[p], line, h, right_edge(line.column)) {
                join_paragraph(out.last_mut().expect("a paragraph"), &line.parts);
                last = Some(i);
                continue;
            }
        }
        out.push(line.parts.clone());
        last = if line.display { None } else { Some(i) };
    }
    for paragraph in &mut out {
        match_brackets(paragraph);
    }
    out
}

/// A round bracket pair whose two sides differ in width (`（…)`, `(…）`: the text model reads each alone) takes one
/// width: full-width when it encloses Chinese, half-width otherwise (`式 (3.29)`). Pairs are matched over the
/// paragraph's text, inline formulas between them skipped.
fn match_brackets(paragraph: &mut [Part]) {
    // (part, byte offset, opening, full-width) of every round bracket in the text parts, in order
    let mut marks: Vec<(usize, usize, bool, bool)> = Vec::new();
    for (k, part) in paragraph.iter().enumerate() {
        if let Part::Text(t) = part {
            for (i, c) in t.char_indices() {
                match c {
                    '(' | '（' => marks.push((k, i, true, c == '（')),
                    ')' | '）' => marks.push((k, i, false, c == '）')),
                    _ => {}
                }
            }
        }
    }
    let mut open: Vec<usize> = Vec::new();
    let mut fix: Vec<(usize, usize, char)> = Vec::new();
    for (m, &(k, i, opening, full)) in marks.iter().enumerate() {
        if opening {
            open.push(m);
            continue;
        }
        let Some(o) = open.pop() else { continue };
        let (ok, oi, _, ofull) = marks[o];
        if ofull == full {
            continue;
        }
        // the text between the two brackets (inline formulas skipped)
        let inside: String = (ok..=k)
            .filter_map(|p| match &paragraph[p] {
                Part::Text(t) => {
                    let from = if p == ok { oi + t[oi..].chars().next().map_or(0, char::len_utf8) } else { 0 };
                    let to = if p == k { i } else { t.len() };
                    Some(t[from..to.max(from)].to_string())
                }
                _ => None,
            })
            .collect();
        let chinese = inside.chars().any(crate::cjk::is_ideograph);
        fix.push((ok, oi, if chinese { '（' } else { '(' }));
        fix.push((k, i, if chinese { '）' } else { ')' }));
    }
    // replaced from the end, so earlier offsets stay valid
    fix.sort_by(|a, b| (b.0, b.1).cmp(&(a.0, a.1)));
    for (k, i, c) in fix {
        if let Part::Text(t) = &mut paragraph[k] {
            let old = t[i..].chars().next().map_or(0, char::len_utf8);
            t.replace_range(i..i + old, &c.to_string());
        }
    }
}

/// Whether printed line `b` continues line `a`'s paragraph (see [`paragraphs`]).
fn continues(a: &PageLine, b: &PageLine, h: f64, right: f64) -> bool {
    if a.display || b.display || a.column != b.column || h <= 0.0 {
        return false;
    }
    let gap = b.y1 - a.y2;
    if gap < -0.5 * h || gap > 0.8 * h {
        return false;
    }
    let latin = !a.parts.iter().any(|p| matches!(p, Part::Text(t) if t.chars().any(is_cjk)));
    let slack = if latin { 4.0 } else { 2.5 } * h;
    // after a list item's first line its lines start under the item's text, up to a marker's width further right
    let hanging = matches!(a.parts.first(), Some(Part::Text(t)) if starts_new_item(t));
    if a.x2 < right - slack || b.x1 > a.x1 + if hanging { 4.0 } else { 1.0 } * h {
        return false;
    }
    !matches!(b.parts.first(), Some(Part::Text(t)) if starts_new_item(t))
}

/// A line that starts a list item: `(1)` `1.` `1、` `(a)` `a)` `（一）` `①` `一、`.
fn starts_new_item(text: &str) -> bool {
    static ITEM: std::sync::OnceLock<regex::Regex> = std::sync::OnceLock::new();
    ITEM.get_or_init(|| {
        regex::Regex::new(r"^\s*(?:[(（]?\d{1,2}[)）.、．]|[(（]?[a-zA-Z][)）]|[(（][一二三四五六七八九十]{1,3}[)）]|[①-⑳]|[一二三四五六七八九十]{1,3}[、．])").unwrap()
    })
    .is_match(text)
}

/// Appends the next printed line to a paragraph: text meeting text joins as in a line (a space only where
/// `needs_space` wants one), a word hyphenated at the line's end becomes whole.
fn join_paragraph(paragraph: &mut Vec<Part>, next: &[Part]) {
    let mut rest = next.iter().cloned().peekable();
    if let (Some(Part::Text(run)), Some(Part::Text(first))) = (paragraph.last_mut(), next.first()) {
        let hyphenated = run.ends_with('-')
            && run[..run.len() - 1].chars().next_back().is_some_and(|c| c.is_ascii_alphabetic())
            && first.chars().next().is_some_and(|c| c.is_ascii_lowercase());
        if hyphenated {
            run.pop();
        } else if needs_space(run.chars().next_back(), first.chars().next()) {
            run.push(' ');
        }
        run.push_str(first);
        rest.next();
    }
    paragraph.extend(rest);
}

/// The paragraphs as Markdown (see the module doc): a paragraph's parts joined as the rows join them (a space
/// beside an inline formula only where [`space_before_formula`] / [`space_after_formula`] want one, between texts
/// where [`needs_space`] does, between two formulas always), a display formula on lines of its own (the text beside
/// it on the lines before and after), its number as `\\tag` when numbers are kept.
pub fn markdown(paragraphs: &[Vec<Part>], keep_numbers: bool) -> String {
    let mut line_texts: Vec<String> = Vec::new();
    for paragraph in paragraphs {
        let mut joined = String::new();
        let mut has_isolated = false;
        for (k, part) in paragraph.iter().enumerate() {
            let previous = k.checked_sub(1).map(|p| &paragraph[p]);
            let space = match (previous, part) {
                (Some(Part::Text(a)), Part::Text(b)) => needs_space(a.chars().next_back(), b.chars().next()),
                (Some(Part::Text(a)), Part::Inline(_)) => space_before_formula(a),
                (Some(Part::Inline(_)), Part::Text(b)) => space_after_formula(b),
                (Some(Part::Inline(_)), Part::Inline(_)) => true,
                _ => false,
            };
            if space {
                joined.push(' ');
            }
            match part {
                Part::Text(t) => joined.push_str(t),
                Part::Inline(f) => {
                    joined.push('$');
                    joined.push_str(f);
                    joined.push('$');
                }
                Part::Display(f, number) => {
                    has_isolated = true;
                    joined.push_str(&format!("\n$$\n{}\n$$\n", display_latex(f, number.as_deref(), keep_numbers)));
                }
            }
        }
        let merged = strip(&joined);
        if merged.is_empty() {
            continue;
        }
        if has_isolated {
            let lines: Vec<&str> = merged.lines().map(str::trim).collect();
            line_texts.push(format!("\n{}\n", lines.join("\n")));
        } else {
            line_texts.push(merged.to_string());
        }
    }
    let mut text = line_texts.join("\n");
    while text.contains("\n\n\n") {
        text = text.replace("\n\n\n", "\n\n");
    }
    strip(&text).to_string()
}

/// A unit of a formula's top level for [`peel_text`]: `\text{..}` (its content), spacing, or anything
/// else (a command, a group, a character); byte ranges into the formula.
enum Unit<'a> {
    Text(usize, usize, &'a str),
    Space(usize, usize),
    Other(usize, usize),
}

/// The end (exclusive) of the brace group opening at `open`, escapes skipped.
pub(crate) fn group_end(s: &[u8], open: usize) -> Option<usize> {
    let mut depth = 0usize;
    let mut i = open;
    while i < s.len() {
        match s[i] {
            b'\\' => i += 1,
            b'{' => depth += 1,
            b'}' => {
                depth = depth.checked_sub(1)?;
                if depth == 0 {
                    return Some(i + 1);
                }
            }
            _ => {}
        }
        i += 1;
    }
    None
}

fn top_level_units(latex: &str) -> Vec<Unit<'_>> {
    let s = latex.as_bytes();
    let mut units = Vec::new();
    let mut i = 0;
    while i < s.len() {
        let c = s[i];
        if c.is_ascii_whitespace() || c == b'~' {
            units.push(Unit::Space(i, i + 1));
            i += 1;
        } else if c == b'\\' && i + 1 < s.len() && s[i + 1].is_ascii_alphabetic() {
            let mut j = i + 1;
            while j < s.len() && s[j].is_ascii_alphabetic() {
                j += 1;
            }
            let name = &latex[i + 1..j];
            if matches!(name, "text" | "textrm" | "textnormal" | "mbox") {
                let mut k = j;
                while k < s.len() && s[k] == b' ' {
                    k += 1;
                }
                if k < s.len() && s[k] == b'{' {
                    if let Some(end) = group_end(s, k) {
                        units.push(Unit::Text(i, end, &latex[k + 1..end - 1]));
                        i = end;
                        continue;
                    }
                }
            }
            if matches!(name, "quad" | "qquad" | "enspace" | "enskip" | "thinspace") {
                units.push(Unit::Space(i, j));
            } else {
                units.push(Unit::Other(i, j));
            }
            i = j;
        } else if c == b'\\' && i + 1 < s.len() {
            let n = latex[i + 1..].chars().next().map_or(1, char::len_utf8);
            if matches!(s[i + 1], b',' | b';' | b':' | b'!' | b' ') {
                units.push(Unit::Space(i, i + 1 + n));
            } else {
                units.push(Unit::Other(i, i + 1 + n));
            }
            i += 1 + n;
        } else if c == b'{' {
            let end = group_end(s, i).unwrap_or(s.len());
            units.push(Unit::Other(i, end));
            i = end;
        } else {
            let n = latex[i..].chars().next().map_or(1, char::len_utf8);
            units.push(Unit::Other(i, i + n));
            i += n;
        }
    }
    units
}

/// Text that has left a formula: `\text` escapes undone (`escape_text` in reverse), `~` a space.
fn unescape_text(text: &str) -> String {
    let mut out = text
        .replace("\\textbackslash{}", "\u{0}")
        .replace("\\textasciicircum{}", "^")
        .replace("\\textasciitilde{}", "~");
    for c in ['{', '}', '$', '&', '#', '_', '%'] {
        out = out.replace(&format!("\\{c}"), &c.to_string());
    }
    out.replace("\\ ", " ").replace('~', " ").replace('\u{0}', "\\")
}

/// A formula's leading and trailing `\text{..}` (with the spacing around them) moved out: (text
/// before, the formula left, text after). A formula of text only is all text (the formula left
/// empty). Kept in the formula: text between two pieces of math, text a script attaches to
/// (`\text{a}^{2}`, `x^\text{a}`), and everything inside groups and environments.
pub fn peel_text(latex: &str) -> (Option<String>, String, Option<String>) {
    let units = top_level_units(latex);
    let span = |u: &Unit| match *u {
        Unit::Text(a, b, _) | Unit::Space(a, b) | Unit::Other(a, b) => (a, b),
    };
    let texts = |range: &[Unit]| {
        let joined: Vec<String> = range
            .iter()
            .filter_map(|u| if let Unit::Text(_, _, t) = u { Some(unescape_text(t).trim().to_string()) } else { None })
            .filter(|t| !t.is_empty())
            .collect();
        if joined.is_empty() { None } else { Some(joined.join(" ")) }
    };
    // leading: texts and spacing up to the first other unit, unless a script follows the last text
    let mut first = units.iter().position(|u| matches!(u, Unit::Other(..))).unwrap_or(units.len());
    if first < units.len() {
        let (a, b) = span(&units[first]);
        if latex[a..b].starts_with(['^', '_', '\'']) {
            first = 0;
        }
    }
    let mut last = units.iter().rposition(|u| matches!(u, Unit::Other(..))).map_or(first, |p| p + 1).max(first);
    if last < units.len() && last > first {
        let (_, b) = span(&units[last - 1]);
        if latex[..b].trim_end().ends_with(['^', '_']) {
            last = units.len();
        }
    }
    let before = texts(&units[..first]);
    let after = texts(&units[last..]);
    if before.is_none() && after.is_none() {
        return (None, latex.trim().to_string(), None);
    }
    let core = if first < last { latex[span(&units[first]).0..span(&units[last - 1]).1].trim().to_string() } else { String::new() };
    (before, core, after)
}

/// CJK scripts and full-width forms: no spaces between them and math or other text.
pub fn is_cjk(c: char) -> bool {
    matches!(c as u32,
        0x2E80..=0x9FFF | 0xA960..=0xA97F | 0xAC00..=0xD7FF | 0xF900..=0xFAFF | 0xFE10..=0xFE1F
        | 0xFE30..=0xFE4F | 0xFF00..=0xFFEF | 0x20000..=0x3FFFF)
}

/// Text before an inline formula ends with a space unless it ends in CJK or an opening bracket.
pub fn space_before_formula(text: &str) -> bool {
    text.chars().next_back().is_some_and(|c| !c.is_whitespace() && !is_cjk(c) && !matches!(c, '(' | '[' | '{' | '/' | '-'))
}

/// Text after an inline formula starts with a space unless it starts with CJK or punctuation that attaches to the
/// left.
pub fn space_after_formula(text: &str) -> bool {
    text.chars()
        .next()
        .is_some_and(|c| !c.is_whitespace() && !is_cjk(c) && !matches!(c, '.' | ',' | ';' | ':' | '!' | '?' | ')' | ']' | '}' | '%' | '\'' | '/' | '-'))
}

pub fn needs_space(left: Option<char>, right: Option<char>) -> bool {
    match (left, right) {
        (Some(l), Some(r)) => !l.is_whitespace() && !r.is_whitespace() && !is_cjk(l) && !is_cjk(r),
        _ => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn block(kind: &str, x1: f64, y1: f64, x2: f64, y2: f64, text: &str) -> Block {
        let source = if kind == "text" { "text_rec" } else { "formula_rec" };
        let mut b = Block::new(kind, layout::xyxy_to_box(x1, y1, x2, y2), text, 0.99, source);
        b.image_size = Some((1000, 600));
        b
    }

    #[test]
    fn text_leaves_formulas() {
        let some = |s: &str| Some(s.to_string());
        assert_eq!(peel_text(r"\text{价} x"), (some("价"), "x".into(), None));
        assert_eq!(peel_text(r"\text{例3 解方程} \quad x ^ { 2 } - 5 x = 0"), (some("例3 解方程"), "x ^ { 2 } - 5 x = 0".into(), None));
        assert_eq!(peel_text(r"x = 1 \text{，}"), (None, "x = 1".into(), some("，")));
        assert_eq!(peel_text(r"\text{only 5\% text}"), (some("only 5% text"), String::new(), None));
        assert_eq!(peel_text(r"\text{a} \text{b} x"), (some("a b"), "x".into(), None));
        // kept: text between math, text with a script, inside groups and environments
        assert_eq!(peel_text(r"\text{面积} S = \pi r ^ { 2 }"), (some("面积"), r"S = \pi r ^ { 2 }".into(), None));
        for kept in [r"a \text{ and } b", r"\text{a} ^ { 2 }", r"x ^ \text{a}", r"{ \text{a} } x", r"\begin{aligned} \text{a} &= b \end{aligned}", r"x = y"] {
            assert_eq!(peel_text(kept), (None, kept.to_string(), None), "{kept}");
        }
    }

    #[test]
    fn display_formulas_stand_on_their_own_lines() {
        let blocks = vec![
            block("text", 10.0, 10.0, 200.0, 40.0, "The energy is"),
            block("embedding", 210.0, 10.0, 300.0, 40.0, "E = h \\nu"),
            block("text", 305.0, 10.0, 400.0, 40.0, ". where"),
            block("isolated", 300.0, 100.0, 700.0, 160.0, "\\text{例3 解方程} x ^ { 2 } = 0"),
            block("text", 10.0, 200.0, 100.0, 230.0, "总"),
            block("embedding", 110.0, 200.0, 200.0, 230.0, "\\text{价} x ="),
            block("text", 210.0, 200.0, 300.0, 230.0, "单价"),
        ];
        let blocks = layout::annotate_blocks(&blocks, Some((1000, 600)));
        assert_eq!(
            markdown(&paragraphs(&blocks), true),
            "The energy is $E = h \\nu$. where\n\n$$\n\\text{例3 解方程} x ^ { 2 } = 0\n$$\n\n总价$x =$单价"
        );
    }

    #[test]
    fn wrapped_lines_join_into_paragraphs() {
        // a paragraph wrapped over two lines, an indented paragraph, a list item, a short last line
        let blocks = vec![
            block("text", 10.0, 10.0, 600.0, 40.0, "The energy of a photon is propor-"),
            block("text", 10.0, 50.0, 590.0, 80.0, "tional to its frequency and the paper"),
            block("text", 10.0, 90.0, 300.0, 120.0, "ends here."),
            block("text", 60.0, 130.0, 600.0, 160.0, "A new paragraph starts with an indent and"),
            block("text", 10.0, 170.0, 600.0, 200.0, "goes on until this line reaches the right edge,"),
            block("text", 60.0, 210.0, 600.0, 240.0, "and an indented line after it is a new paragraph."),
            block("text", 10.0, 250.0, 600.0, 280.0, "(1) first item that is long enough to wrap and"),
            block("text", 50.0, 290.0, 400.0, 320.0, "goes on under its own text."),
            block("text", 10.0, 330.0, 400.0, 360.0, "(2) second item"),
        ];
        let blocks = layout::annotate_blocks(&blocks, Some((1000, 600)));
        assert_eq!(
            markdown(&paragraphs(&blocks), true),
            "The energy of a photon is proportional to its frequency and the paper ends here.\nA new paragraph starts with an indent and goes on until this line reaches the right edge,\nand an indented line after it is a new paragraph.\n(1) first item that is long enough to wrap and goes on under its own text.\n(2) second item"
        );
        assert!(starts_new_item("（2）x") && starts_new_item("1. x") && starts_new_item("① 若") && starts_new_item("一、x") && starts_new_item("(b) x") && !starts_new_item("10 个"));
    }

    #[test]
    fn a_bracket_pair_read_in_two_widths_becomes_one() {
        let mut p = vec![Part::Text("在长于".into()), Part::Inline("\\tau_c".into()), Part::Text("（但可能短于".into()), Part::Inline("\\tau_U".into()), Part::Text(")的时间".into())];
        match_brackets(&mut p);
        assert_eq!(p[2], Part::Text("（但可能短于".into()));
        assert_eq!(p[4], Part::Text("）的时间".into()));
        let mut p = vec![Part::Text("由式（3.29)可知".into())];
        match_brackets(&mut p);
        assert_eq!(p[0], Part::Text("由式(3.29)可知".into()));
        // pairs already of one width stay
        let mut p = vec![Part::Text("（甲）和 (b)".into())];
        match_brackets(&mut p);
        assert_eq!(p[0], Part::Text("（甲）和 (b)".into()));
    }
}
