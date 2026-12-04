//! The OCR result as the apps use it, built in one place for every consumer.
//!
//! First every line is cleaned ([`peel_text`]): text the formula model wrote into a formula at its start
//! or end (`\text{价} =`, `\text{例3 解方程} x^2=0`) is moved out of it, and a formula of text only
//! becomes text. Text between two pieces of math stays `\text{...}`.
//!
//! - `markdown`: the merged text of the cleaned lines, written as upstream's `merge_blocks_text` writes
//!   it (`$...$` inline, `$$\n...\n$$` display); identical to it when nothing was moved. The document
//!   mode inserts it as it is.
//! - `lines`: the rows of the cleaned lines with their kind, as the LaTeX decides it (the formula editor's
//!   rows, background OCR): a display formula is a display row; a line's text with its inline formulas is
//!   an inline row (text as `\text{...}`, how the editor stores an inline row); text before or after a
//!   display formula is an inline row of its own.
//!
//! `\tag` stays on display formulas only: a number the model wrote into an inline formula becomes the
//! text `(n)` after it. With the equation-number switch off the backend removes every `\tag`
//! ([`remove_equation_tags`]).
//! - `formulas`: one LaTeX row per line of the merged text (uncleaned) (formula editor, Anywhere, Office
//!   equations, silent OCR copy, MCP). The lines come from [`layout::merged_text_lines`], the
//!   same grouping `merge_blocks_text` writes, so rows and Markdown lines correspond; the Markdown
//!   is never re-parsed.
//!   - a line of formulas only: their LaTeX, no `$` (two formulas side by side: ` \quad `
//!     between them);
//!   - a line with text: text runs as `\text{...}` (LaTeX specials escaped) around the inline
//!     formulas, spaces inside `\text` where the text needs them (not next to CJK characters or
//!     closing punctuation);
//!   - empty lines dropped.

use serde::Serialize;

use crate::latex::pystr::strip;
use crate::layout::{self, Block, Box4};
use crate::{FormulaResult, MixedResult};

/// One recognised block, in reading order (serde: camelCase).
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OcrBlock {
    /// `text`, `embedding` (inline formula), `isolated` (display formula) or `formula` (whole
    /// image recognised as one formula).
    pub kind: String,
    /// Corners TL, TR, BR, BL in processed-image pixels.
    pub bbox: Box4,
    pub text: String,
    pub score: f64,
    /// `text_rec`, `formula_rec` or `formula_fallback`.
    pub source: String,
    /// `paragraph`, `formula`, `formula_label` or `formula_anchor`.
    pub role: String,
    pub is_formula: bool,
    pub is_display: bool,
    pub line_id: Option<i64>,
    pub reading_order: Option<i64>,
    pub column: Option<i64>,
    pub confidence_flags: Vec<String>,
}

impl OcrBlock {
    pub fn from_block(b: &Block) -> Self {
        OcrBlock {
            kind: b.kind.clone(),
            bbox: b.bbox,
            text: b.text.clone(),
            score: b.score,
            source: b.source.clone(),
            role: b.role.clone(),
            is_formula: is_formula_block(b),
            is_display: b.is_display == Some(true) || b.kind == "isolated",
            line_id: b.line_id,
            reading_order: b.reading_order,
            column: b.column,
            confidence_flags: b.confidence_flags.clone(),
        }
    }
}

/// One row of the page with its kind (serde: camelCase): a display formula, or a line of text with its
/// inline formulas (`\text{...}` around them).
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OcrLine {
    pub latex: String,
    pub display: bool,
}

/// The result of [`crate::service::LocalOcr::recognize`] (serde: camelCase).
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OcrOutput {
    /// The merged text of the cleaned lines (Markdown with `$`/`$$` math, see the module doc).
    pub markdown: String,
    /// The rows of the cleaned lines with their kind (see the module doc).
    pub lines: Vec<OcrLine>,
    /// One LaTeX row per output line (see the module doc).
    pub formulas: Vec<String>,
    pub blocks: Vec<OcrBlock>,
    /// ONNX Runtime provider of the device that ran the request (`CPUExecutionProvider`,
    /// `DmlExecutionProvider`, `CoreMLExecutionProvider`).
    pub provider: String,
    pub elapsed_ms: u64,
    /// Size of the image the pipeline worked on (after decoding), 0 if unknown.
    pub processed_width: u32,
    pub processed_height: u32,
}

impl OcrOutput {
    pub fn from_mixed(result: &MixedResult, elapsed_ms: u64) -> Self {
        let (w, h) = result.blocks.iter().find_map(|b| b.image_size).unwrap_or((0, 0));
        OcrOutput {
            markdown: page_markdown(&result.blocks),
            lines: page_lines(&result.blocks),
            formulas: formula_rows(&result.blocks),
            blocks: result.blocks.iter().map(OcrBlock::from_block).collect(),
            provider: result.provider.clone(),
            elapsed_ms,
            processed_width: w.clamp(0, u32::MAX as i64) as u32,
            processed_height: h.clamp(0, u32::MAX as i64) as u32,
        }
    }
}

impl OcrOutput {
    /// Formula mode: the whole image read as one formula (upstream's formula profile, as
    /// LaTeXSnipper's formula mode does). No Markdown; one entry in `formulas` (multi-line
    /// formulas stay one LaTeX string, e.g. `\begin{aligned}...\end{aligned}`) with equation
    /// numbers at row ends removed (see [`strip_equation_numbers`]); one `formula` block over the
    /// whole image.
    pub fn from_formula(result: &FormulaResult, elapsed_ms: u64) -> Self {
        let (w, h) = result.image_size;
        let latex = strip_equation_numbers(strip(&result.text));
        let bbox = layout::xyxy_to_box(0.0, 0.0, w as f64, h as f64);
        let mut block = Block::new("formula", bbox, latex.clone(), result.score, "formula_rec");
        block.role = "formula".into();
        block.is_display = Some(true);
        OcrOutput {
            markdown: String::new(),
            lines: if latex.is_empty() { Vec::new() } else { vec![OcrLine { latex: latex.clone(), display: true }] },
            formulas: if latex.is_empty() { Vec::new() } else { vec![latex] },
            blocks: vec![OcrBlock::from_block(&block)],
            provider: result.provider.clone(),
            elapsed_ms,
            processed_width: w,
            processed_height: h,
        }
    }
}

/// Removes equation numbers the formula model reads at the end of a row: `(1)`, `(2.7)`, `{3a}`
/// after `\qquad`, `\quad`, `\hspace{..}`, `\eqno`, `\leqno` or `\tag` (at least one of them;
/// `~`, `\,` and spaces may follow), right before a row break `\\`, `\end{..}`, a line end or
/// the end. A plain `f(1)` or a superscript `^{(2)}` is kept.
pub fn strip_equation_numbers(latex: &str) -> String {
    static NUMBER: std::sync::OnceLock<regex::Regex> = std::sync::OnceLock::new();
    let re = NUMBER.get_or_init(|| {
        regex::Regex::new(
            r"(?:\s*(?:\\qquad|\\quad|\\hspace\s*\*?\s*\{[^{}]*\}|\\eqno|\\leqno|\\tag\*?)(?:\s|~|\\[,;: ])*)+(?:\(\s*\d[\d\s.\-]*[a-z]?\s*\)|\{\s*\(?\s*\d[\d\s.\-]*[a-z]?\s*\)?\s*\})[ \t]*(?P<end>\\\\|\\end\s*\{|\n|$)",
        )
        .unwrap()
    });
    re.replace_all(latex, |c: &regex::Captures| {
        let end = &c["end"];
        if end.starts_with("\\\\") { format!(" {end}") } else { end.to_string() }
    })
    .trim()
    .to_string()
}

/// Blocks that hold LaTeX: recognised by the formula model, or typed as a formula by the layout.
pub fn is_formula_block(b: &Block) -> bool {
    matches!(b.source.as_str(), "formula_rec" | "formula_fallback")
        || matches!(b.kind.as_str(), "isolated" | "embedding" | "formula" | "display_formula" | "inline_formula")
}

/// One LaTeX row per line of `merge_blocks_text(blocks)` (see the module doc).
pub fn formula_rows(blocks: &[Block]) -> Vec<String> {
    layout::merged_text_lines(blocks).iter().map(|line| line_row(line)).filter(|row| !row.is_empty()).collect()
}

enum Piece {
    Text(String),
    Formula(String),
}

fn line_row(line: &[&Block]) -> String {
    let mut pieces: Vec<Piece> = Vec::new();
    for b in line {
        let text = strip(&b.text);
        if text.is_empty() {
            continue;
        }
        if is_formula_block(b) {
            pieces.push(Piece::Formula(text.to_string()));
        } else {
            push_text_piece(&mut pieces, text);
        }
    }
    row_latex(&pieces)
}

/// Adjacent text forms one run (joined like `smart_join`, without a space between CJK).
fn push_text_piece(pieces: &mut Vec<Piece>, text: &str) {
    if let Some(Piece::Text(run)) = pieces.last_mut() {
        if needs_space(run.chars().next_back(), text.chars().next()) {
            run.push(' ');
        }
        run.push_str(text);
    } else {
        pieces.push(Piece::Text(text.to_string()));
    }
}

/// One row of text runs and formulas: formulas only, their LaTeX (` \quad ` between them); with text,
/// the text runs as `\text{...}` around the formulas.
fn row_latex(pieces: &[Piece]) -> String {
    if !pieces.iter().any(|p| matches!(p, Piece::Text(_))) {
        let formulas: Vec<&str> = pieces.iter().map(|p| if let Piece::Formula(f) = p { f.as_str() } else { "" }).collect();
        return formulas.join(" \\quad ");
    }

    let mut row = String::new();
    for (i, piece) in pieces.iter().enumerate() {
        match piece {
            Piece::Formula(f) => {
                if matches!(pieces.get(i.wrapping_sub(1)), Some(Piece::Formula(_))) {
                    row.push_str(" \\quad ");
                } else if i > 0 && f.starts_with(['^', '_']) {
                    // `\text{..}^{h}` would attach the script to the text box.
                    row.push_str("{}");
                }
                row.push_str(f);
            }
            Piece::Text(t) => {
                let mut run = String::new();
                if i > 0 && space_after_formula(t) {
                    run.push(' ');
                }
                run.push_str(t);
                if i + 1 < pieces.len() && space_before_formula(t) {
                    run.push(' ');
                }
                row.push_str("\\text{");
                row.push_str(&escape_text(&run));
                row.push('}');
            }
        }
    }
    row
}

/// One part of a cleaned line: a text block, an inline formula or a display formula.
#[derive(Clone, Debug, PartialEq)]
enum Part {
    Text(String),
    Inline(String),
    Display(String),
}

fn is_display_block(b: &Block) -> bool {
    b.is_display == Some(true) || b.kind == "isolated"
}

/// A line of [`layout::merged_text_lines`] as parts, the text inside its formulas moved out
/// ([`peel_text`]). Display and inline formulas as `merge_blocks_text` writes them; other formula
/// blocks count as inline formulas. Text moved out of a formula joins the text beside it (one part,
/// no space between CJK), the other text blocks stay parts of their own (`smart_join` joins them).
fn line_parts(line: &[&Block]) -> Vec<Part> {
    let mut parts = Vec::new();
    // the last part is text moved out of a formula: the next text joins it
    let mut glue = false;
    for b in line {
        let text = strip(&b.text);
        if text.is_empty() {
            continue;
        }
        let display = is_display_block(b);
        if display || b.kind == "embedding" || (is_formula_block(b) && b.kind != "text") {
            let (before, core, after) = peel_text(text);
            let moved = before.is_some();
            if let Some(t) = before {
                join_text(&mut parts, &t);
            }
            glue = moved && core.is_empty();
            // \tag only on a display formula: an inline formula's number is the text after it
            let (core, number) = if display { (core, None) } else { take_tag(&core) };
            if !core.is_empty() {
                parts.push(if display { Part::Display(core) } else { Part::Inline(core) });
            }
            if let Some(n) = number {
                parts.push(Part::Text(format!("({n})")));
                glue = false;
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

/// The cleaned lines as Markdown, written as `layout::merge_blocks_text` writes the blocks (display
/// formulas `$$\n...\n$$` with their line as a paragraph, inline formulas ` $...$ `, `smart_join`).
pub fn page_markdown(blocks: &[Block]) -> String {
    let mut line_texts: Vec<String> = Vec::new();
    for line in layout::merged_text_lines(blocks) {
        let mut parts: Vec<String> = Vec::new();
        let mut has_isolated = false;
        for part in line_parts(&line) {
            match part {
                Part::Text(t) => parts.push(t),
                Part::Inline(f) => parts.push(format!(" ${f}$ ")),
                Part::Display(f) => {
                    has_isolated = true;
                    parts.push(format!("$$\n{f}\n$$"));
                }
            }
        }
        let joined = layout::smart_join(&parts);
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

/// The rows of the cleaned lines with their kind (see the module doc).
pub fn page_lines(blocks: &[Block]) -> Vec<OcrLine> {
    let mut rows = Vec::new();
    for line in layout::merged_text_lines(blocks) {
        let mut run: Vec<Piece> = Vec::new();
        for part in line_parts(&line) {
            match part {
                Part::Display(f) => {
                    push_inline_row(&mut rows, &mut run);
                    rows.push(OcrLine { latex: f, display: true });
                }
                Part::Inline(f) => run.push(Piece::Formula(f)),
                Part::Text(t) => push_text_piece(&mut run, &t),
            }
        }
        push_inline_row(&mut rows, &mut run);
    }
    rows
}

fn push_inline_row(rows: &mut Vec<OcrLine>, run: &mut Vec<Piece>) {
    let latex = row_latex(run);
    if !latex.is_empty() {
        rows.push(OcrLine { latex, display: false });
    }
    run.clear();
}

/// A unit of a formula's top level for [`peel_text`]: `\text{..}` (its content), spacing, or anything
/// else (a command, a group, a character); byte ranges into the formula.
enum Unit<'a> {
    Text(usize, usize, &'a str),
    Space(usize, usize),
    Other(usize, usize),
}

/// The end (exclusive) of the brace group opening at `open`, escapes skipped.
fn group_end(s: &[u8], open: usize) -> Option<usize> {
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

/// The LaTeX with every `\tag{..}` and `\tag*{..}` removed, with the spacing before each (the
/// equation-number switch off).
pub fn remove_equation_tags(latex: &str) -> String {
    let s = latex.as_bytes();
    let mut out = String::with_capacity(latex.len());
    let (mut copied, mut from) = (0usize, 0usize);
    while let Some(found) = latex[from..].find("\\tag") {
        let start = from + found;
        let mut i = start + 4;
        if latex[i..].starts_with('*') {
            i += 1;
        }
        if latex[start + 4..].starts_with(|c: char| c.is_ascii_alphabetic()) {
            from = start + 4;
            continue;
        }
        while i < s.len() && s[i] == b' ' {
            i += 1;
        }
        match (s.get(i), group_end(s, i)) {
            (Some(b'{'), Some(end)) => {
                out.push_str(latex[copied..start].trim_end());
                copied = end;
                from = end;
            }
            _ => from = start + 4,
        }
    }
    out.push_str(&latex[copied..]);
    out
}

/// An inline formula without its `\tag{..}`, and the number it held (its parentheses dropped).
fn take_tag(latex: &str) -> (String, Option<String>) {
    let Some(start) = latex.find("\\tag") else { return (latex.to_string(), None) };
    let s = latex.as_bytes();
    let mut i = start + 4;
    if latex[i..].starts_with('*') {
        i += 1;
    }
    while i < s.len() && s[i] == b' ' {
        i += 1;
    }
    let number = match (s.get(i), group_end(s, i)) {
        (Some(b'{'), Some(end)) => latex[i + 1..end - 1].trim().trim_start_matches('(').trim_end_matches(')').trim().to_string(),
        _ => return (latex.to_string(), None),
    };
    let rest = remove_equation_tags(latex).trim().to_string();
    (rest, if number.is_empty() { None } else { Some(number) })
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

/// Whether a top-level unit of a formula is a relation, an operator or a separator (`=`, `+`, `\times`,
/// `\to`, `\in`, `,`): text next to it is an operand of the formula, not a word around it.
fn is_operator_unit(latex: &str) -> bool {
    if let Some(name) = latex.strip_prefix('\\') {
        return matches!(
            name,
            "times" | "cdot" | "div" | "pm" | "mp" | "le" | "leq" | "ge" | "geq" | "ne" | "neq" | "approx" | "equiv"
                | "sim" | "simeq" | "cong" | "propto" | "to" | "rightarrow" | "leftarrow" | "Rightarrow" | "Leftarrow"
                | "leftrightarrow" | "Leftrightarrow" | "iff" | "implies" | "gets" | "mapsto" | "in" | "notin" | "ni"
                | "subset" | "subseteq" | "supset" | "supseteq" | "cup" | "cap" | "setminus" | "mid" | "colon"
                | "coloneqq" | "doteq" | "ll" | "gg" | "perp" | "parallel" | "wedge" | "vee" | "land" | "lor"
        );
    }
    latex.starts_with(['=', '<', '>', '+', '-', '*', '/', ':', ',', ';', '&', '|'])
}

/// A formula's leading and trailing `\text{..}` (with the spacing around them) moved out: (text
/// before, the formula left, text after). A formula of text only is all text (the formula left
/// empty). Kept in the formula: text between two pieces of math, text that is an operand (the formula
/// left would start or end with a relation or operator: `\text{原式} = \int ..`, `.. \times
/// \text{数量}`), text a script attaches to (`\text{a}^{2}`, `x^\text{a}`), and everything inside groups
/// and environments.
pub(crate) fn peel_text(latex: &str) -> (Option<String>, String, Option<String>) {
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
        if latex[a..].starts_with(['^', '_', '\'']) || is_operator_unit(&latex[a..b]) {
            first = 0;
        }
    }
    let mut last = units.iter().rposition(|u| matches!(u, Unit::Other(..))).map_or(first, |p| p + 1).max(first);
    if last < units.len() && last > first {
        let (a, b) = span(&units[last - 1]);
        if latex[..b].trim_end().ends_with(['^', '_']) || is_operator_unit(&latex[a..b]) {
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

/// Escapes text for `\text{...}`: `\ { } $ & # ^ _ % ~` become `\textbackslash{}`, `\{`, `\}`,
/// `\$`, `\&`, `\#`, `\textasciicircum{}`, `\_`, `\%`, `\textasciitilde{}`.
pub fn escape_text(text: &str) -> String {
    let mut out = String::with_capacity(text.len() + 8);
    for c in text.chars() {
        match c {
            '\\' => out.push_str("\\textbackslash{}"),
            '^' => out.push_str("\\textasciicircum{}"),
            '~' => out.push_str("\\textasciitilde{}"),
            '{' | '}' | '$' | '&' | '#' | '_' | '%' => {
                out.push('\\');
                out.push(c);
            }
            _ => out.push(c),
        }
    }
    out
}

/// CJK scripts and full-width forms: no spaces between them and math or other text.
fn is_cjk(c: char) -> bool {
    matches!(c as u32,
        0x2E80..=0x9FFF | 0xA960..=0xA97F | 0xAC00..=0xD7FF | 0xF900..=0xFAFF | 0xFE10..=0xFE1F
        | 0xFE30..=0xFE4F | 0xFF00..=0xFFEF | 0x20000..=0x3FFFF)
}

fn needs_space(left: Option<char>, right: Option<char>) -> bool {
    match (left, right) {
        (Some(l), Some(r)) => !l.is_whitespace() && !r.is_whitespace() && !is_cjk(l) && !is_cjk(r),
        _ => false,
    }
}

/// Text before an inline formula ends with a space unless it ends in CJK or an opening bracket.
fn space_before_formula(text: &str) -> bool {
    text.chars().next_back().is_some_and(|c| !c.is_whitespace() && !is_cjk(c) && !matches!(c, '(' | '[' | '{' | '/' | '-'))
}

/// Text after an inline formula starts with a space unless it starts with CJK or punctuation
/// that attaches to the left.
fn space_after_formula(text: &str) -> bool {
    text.chars()
        .next()
        .is_some_and(|c| !c.is_whitespace() && !is_cjk(c) && !matches!(c, '.' | ',' | ';' | ':' | '!' | '?' | ')' | ']' | '}' | '%' | '\'' | '/' | '-'))
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::Value;

    fn block(kind: &str, x1: f64, y1: f64, x2: f64, y2: f64, text: &str) -> Block {
        let source = if kind == "text" { "text_rec" } else { "formula_rec" };
        let mut b = Block::new(kind, layout::xyxy_to_box(x1, y1, x2, y2), text, 0.99, source);
        b.image_size = Some((1000, 600));
        b
    }

    #[test]
    fn equation_numbers_at_row_ends_go() {
        assert_eq!(strip_equation_numbers(r"E = m g h \qquad \qquad ( 1. 3 )"), r"E = m g h");
        assert_eq!(
            strip_equation_numbers("\\begin{aligned}\na &= b \\qquad ( 1 ) \\\\\n&= c \\eqno ( 2 )\n\\end{aligned}"),
            "\\begin{aligned}\na &= b \\\\\n&= c\n\\end{aligned}"
        );
        assert_eq!(strip_equation_numbers(r"x = 1 \hspace { 2 c m } ( 2 )"), "x = 1");
        assert_eq!(strip_equation_numbers(r"F = m a \tag{4.2}"), "F = m a");
        // kept: arguments, superscripts, numbers without spacing before them
        assert_eq!(strip_equation_numbers(r"f ( 1 ) = f ^ { ( 2 ) }"), r"f ( 1 ) = f ^ { ( 2 ) }");
        assert_eq!(strip_equation_numbers(r"a \quad b ( 1 )"), r"a \quad b ( 1 )");
    }

    #[test]
    fn escapes_every_special() {
        assert_eq!(
            escape_text(r"a\b{c}$d&e#f^g_h%i~j"),
            r"a\textbackslash{}b\{c\}\$d\&e\#f\textasciicircum{}g\_h\%i\textasciitilde{}j"
        );
    }

    #[test]
    fn text_and_inline_formulas() {
        let blocks = vec![
            block("text", 10.0, 10.0, 200.0, 40.0, "The energy is"),
            block("embedding", 210.0, 10.0, 300.0, 40.0, "E = h \\nu"),
            block("text", 305.0, 10.0, 400.0, 40.0, ". where"),
            block("embedding", 410.0, 10.0, 430.0, 40.0, "^ { h }"),
            block("text", 440.0, 10.0, 600.0, 40.0, "costs 5% & more"),
            block("isolated", 300.0, 100.0, 700.0, 160.0, "K = \\frac { 1 } { 2 } m v ^ { 2 }"),
            block("embedding", 10.0, 200.0, 100.0, 230.0, "a"),
            block("embedding", 200.0, 200.0, 300.0, 230.0, "b"),
        ];
        let blocks = layout::annotate_blocks(&blocks, Some((1000, 600)));
        assert_eq!(
            formula_rows(&blocks),
            vec![
                r"\text{The energy is }E = h \nu\text{. where }{}^ { h }\text{ costs 5\% \& more}".to_string(),
                r"K = \frac { 1 } { 2 } m v ^ { 2 }".to_string(),
                r"a \quad b".to_string(),
            ]
        );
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
        // text that is an operand stays (the formula left would start or end with a relation or operator)
        for kept in [r"\text{原式} = \int _ { 0 } ^ { 1 } x \, d x", r"\text{总价} = \text{单价} \times \text{数量}", r"\text{a} \in B", r"x \to \text{b}"] {
            assert_eq!(peel_text(kept), (None, kept.to_string(), None), "{kept}");
        }
        for kept in [r"a \text{ and } b", r"\text{a} ^ { 2 }", r"x ^ \text{a}", r"{ \text{a} } x", r"\begin{aligned} \text{a} &= b \end{aligned}", r"x = y"] {
            assert_eq!(peel_text(kept), (None, kept.to_string(), None), "{kept}");
        }
    }

    #[test]
    fn equation_tags_go_and_stay_on_displays() {
        assert_eq!(remove_equation_tags("E = m c ^ { 2 }\n\\tag{1.2}"), "E = m c ^ { 2 }");
        assert_eq!(remove_equation_tags(r"a = b \tag* { 3 } \\ c = d \tag{4}"), r"a = b \\ c = d");
        assert_eq!(remove_equation_tags(r"\tagline x"), r"\tagline x");
        assert_eq!(take_tag(r"x = 1 \tag{(2)}"), ("x = 1".to_string(), Some("2".to_string())));
        let blocks = vec![
            block("text", 10.0, 10.0, 200.0, 40.0, "so"),
            block("embedding", 210.0, 10.0, 300.0, 40.0, "x = 1 \\tag{2}"),
            block("isolated", 300.0, 100.0, 700.0, 160.0, "E = m c ^ { 2 }\n\\tag{3}"),
        ];
        let blocks = layout::annotate_blocks(&blocks, Some((1000, 600)));
        let rows: Vec<(String, bool)> = page_lines(&blocks).into_iter().map(|l| (l.latex, l.display)).collect();
        assert_eq!(
            rows,
            vec![(r"\text{so }x = 1\text{ (2)}".to_string(), false), ("E = m c ^ { 2 }\n\\tag{3}".to_string(), true)]
        );
    }

    #[test]
    fn rows_have_the_kind_the_latex_has() {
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
        let rows: Vec<(String, bool)> = page_lines(&blocks).into_iter().map(|l| (l.latex, l.display)).collect();
        assert_eq!(
            rows,
            vec![
                (r"\text{The energy is }E = h \nu\text{. where}".to_string(), false),
                (r"\text{例3 解方程}".to_string(), false),
                (r"x ^ { 2 } = 0".to_string(), true),
                (r"\text{总价}x =\text{单价}".to_string(), false),
            ]
        );
        assert_eq!(
            page_markdown(&blocks),
            "The energy is $E = h \\nu$ . where\n\n例3 解方程$$\nx ^ { 2 } = 0\n$$\n\n总价 $x =$ 单价"
        );
    }

    #[test]
    fn cjk_text_gets_no_spaces() {
        let blocks = vec![
            block("text", 10.0, 10.0, 200.0, 40.0, "由方程"),
            block("embedding", 210.0, 10.0, 300.0, 40.0, "p V = n R T"),
            block("text", 305.0, 10.0, 400.0, 40.0, "可知，"),
        ];
        let blocks = layout::annotate_blocks(&blocks, Some((1000, 600)));
        assert_eq!(formula_rows(&blocks), vec![r"\text{由方程}p V = n R T\text{可知，}".to_string()]);
    }

    fn load_golden(name: &str) -> Option<(String, Vec<Block>)> {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data/golden-mixed").join(format!("{name}.json"));
        let v: Value = serde_json::from_slice(&std::fs::read(path).ok()?).ok()?;
        let r = &v["result"];
        let f = |x: &Value| x.as_f64().unwrap();
        let opt_i = |x: &Value| x.as_i64();
        let blocks = r["blocks"]
            .as_array()?
            .iter()
            .map(|b| {
                let pts = b["box"].as_array().unwrap();
                let mut bbox = [[0.0; 2]; 4];
                for (i, p) in pts.iter().enumerate() {
                    bbox[i] = [f(&p[0]), f(&p[1])];
                }
                let mut blk = Block::new(b["kind"].as_str().unwrap(), bbox, b["text"].as_str().unwrap(), f(&b["score"]), b["source"].as_str().unwrap_or(""));
                blk.image_size = b["image_size"].as_array().map(|s| (s[0].as_i64().unwrap(), s[1].as_i64().unwrap()));
                blk.line_id = opt_i(&b["line_id"]);
                blk.reading_order = opt_i(&b["reading_order"]);
                blk.is_display = b["is_display"].as_bool();
                blk.role = b["role"].as_str().unwrap_or("").to_string();
                blk.column = opt_i(&b["column"]);
                blk.confidence_flags = b["confidence_flags"].as_array().map(|a| a.iter().map(|s| s.as_str().unwrap().to_string()).collect()).unwrap_or_default();
                blk
            })
            .collect();
        Some((r["text"].as_str()?.to_string(), blocks))
    }

    /// The blocks of upstream's mixed results (`tests/data/golden-mixed`): one row per non-empty line of
    /// our Markdown outside `$$` (our merge writes equation numbers as `\tag`, so its text is not
    /// upstream's).
    #[test]
    fn golden_rows_follow_markdown_lines() {
        let names = ["m01-english", "m02-chinese", "m03-numbered", "m04-heading-list", "m05-two-column", "m06-page-number", "m07-dark-mixed", "f01-quadratic", "f10-system"];
        for name in names {
            let (_, blocks) = load_golden(name).unwrap_or_else(|| panic!("tests/data/golden-mixed/{name}.json"));
            let text = layout::merge_blocks_text(&blocks);
            // these pages have no text at a formula's edge: the cleaned Markdown is the merged text
            assert_eq!(page_markdown(&blocks), text, "{name}: cleaned markdown");
            let rows = formula_rows(&blocks);
            // A `$$` block (with whatever shares its line) is one line; the other lines one each.
            let mut expected = 0;
            let mut in_display = false;
            for l in text.lines() {
                if in_display {
                    in_display = !l.starts_with("$$");
                } else if !l.trim().is_empty() {
                    expected += 1;
                    in_display = l.ends_with("$$");
                }
            }
            assert_eq!(rows.len(), expected, "{name}: {rows:#?}\n{text}");
            assert!(rows.iter().all(|r| !r.contains('$') || r.contains("\\$")), "{name}: {rows:?}");
        }
        let (_, blocks) = load_golden("m01-english").unwrap();
        assert_eq!(
            formula_rows(&blocks),
            vec![
                r"\text{The energy of a photon is }E = h \nu\text{. where }{}^ { h }\text{ is Planck's constant and }\nu\text{ is the frequency.}",
                r"\text{For a particle of mass }m\text{ moving with speed }\boldsymbol { v }\text{, the kinetic energy is}",
                r"K = \frac { 1 } { 2 } m v ^ { 2 }.",
                r"\text{Combining these gives the de Broglie relation }\lambda = h / p.",
            ]
        );
        let (_, blocks) = load_golden("m02-chinese").unwrap();
        assert_eq!(formula_rows(&blocks)[0], r"\text{由理想气体状态方程}p V = n R T\text{可知，当温度}{}^ { T }\text{保持不变时，压强与体积成反比。对于范德瓦尔}");
        let (_, blocks) = load_golden("f01-quadratic").unwrap();
        assert_eq!(formula_rows(&blocks), vec![blocks[0].text.clone()]);
    }
}
