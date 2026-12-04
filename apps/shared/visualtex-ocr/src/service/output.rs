//! The OCR result as the apps use it: the engine's page ([`crate::page`]) as Markdown and as rows, both
//! from the same paragraphs.
//!
//! - `markdown`: the paragraphs as Markdown ([`page::markdown`]); document mode inserts it.
//! - `lines`: the paragraphs as rows with their kind (formula mode, background OCR): a display formula is a
//!   display row; a paragraph's text with its inline formulas is an inline row, its LaTeX the text as
//!   `\text{...}` around the math (how the formula editor stores an inline row) and its parts kept for
//!   writing it as text; text before or after a display formula is an inline row of its own.
//! - `formulas`: the rows' LaTeX (Anywhere, Office equations, MCP).
//!
//! With `keep_equation_numbers` off no `\tag` is written. Online results have no structure: the backend
//! removes their `\tag`s with [`remove_equation_tags`].

use serde::Serialize;

use crate::layout::{Block, Box4};
use crate::page::{self, group_end, is_cjk, is_formula_block, needs_space, Part};
use crate::MixedResult;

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

/// One part of an inline row: text (with the spaces it needs beside the math), or an inline formula's LaTeX
/// (serde: `{"text": ".."}` / `{"math": ".."}`).
#[derive(Clone, Debug, PartialEq, Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum OcrPart {
    Text(String),
    Math(String),
}

/// One row of the page with its kind (serde: camelCase): a display formula, or a paragraph's text with its
/// inline formulas.
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OcrLine {
    pub latex: String,
    pub display: bool,
    /// The row as text and math (a display row: its LaTeX as one math part).
    pub parts: Vec<OcrPart>,
}

/// The result of [`crate::service::LocalOcr::recognize`] (serde: camelCase).
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OcrOutput {
    /// The page as Markdown with `$`/`$$` math (see the module doc).
    pub markdown: String,
    /// The page's rows with their kind (see the module doc).
    pub lines: Vec<OcrLine>,
    /// The rows' LaTeX.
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
    pub fn from_mixed(result: &MixedResult, keep_equation_numbers: bool, elapsed_ms: u64) -> Self {
        let (w, h) = result.blocks.iter().find_map(|b| b.image_size).unwrap_or((0, 0));
        let paragraphs = page::paragraphs(&result.blocks);
        let lines = rows(&paragraphs, keep_equation_numbers);
        OcrOutput {
            markdown: page::markdown(&paragraphs, keep_equation_numbers),
            formulas: lines.iter().map(|line| line.latex.clone()).collect(),
            lines,
            blocks: result.blocks.iter().map(OcrBlock::from_block).collect(),
            provider: result.provider.clone(),
            elapsed_ms,
            processed_width: w.clamp(0, u32::MAX as i64) as u32,
            processed_height: h.clamp(0, u32::MAX as i64) as u32,
        }
    }
}

/// The paragraphs as rows (see the module doc).
fn rows(paragraphs: &[Vec<Part>], keep_numbers: bool) -> Vec<OcrLine> {
    let mut rows = Vec::new();
    for paragraph in paragraphs {
        let mut run: Vec<OcrPart> = Vec::new();
        for part in paragraph {
            match part {
                Part::Display(latex, number) => {
                    push_inline_row(&mut rows, &mut run);
                    let latex = page::display_latex(latex, number.as_deref(), keep_numbers);
                    rows.push(OcrLine { parts: vec![OcrPart::Math(latex.clone())], latex, display: true });
                }
                Part::Inline(f) => run.push(OcrPart::Math(f.clone())),
                Part::Text(t) => push_text(&mut run, t),
            }
        }
        push_inline_row(&mut rows, &mut run);
    }
    rows
}

/// Adjacent text forms one part (a space only where `needs_space` wants one).
fn push_text(run: &mut Vec<OcrPart>, text: &str) {
    if let Some(OcrPart::Text(last)) = run.last_mut() {
        if needs_space(last.chars().next_back(), text.chars().next()) {
            last.push(' ');
        }
        last.push_str(text);
    } else {
        run.push(OcrPart::Text(text.to_string()));
    }
}

fn push_inline_row(rows: &mut Vec<OcrLine>, run: &mut Vec<OcrPart>) {
    space_text(run);
    let latex = row_latex(run);
    if !latex.is_empty() {
        rows.push(OcrLine { latex, display: false, parts: std::mem::take(run) });
    }
    run.clear();
}

/// Text beside an inline formula gets the space it needs there: after a formula unless it starts with CJK or
/// closing punctuation, before one unless it ends with CJK or an opening bracket.
fn space_text(parts: &mut [OcrPart]) {
    for i in 0..parts.len() {
        let after_math = i > 0 && matches!(parts[i - 1], OcrPart::Math(_));
        let before_math = matches!(parts.get(i + 1), Some(OcrPart::Math(_)));
        if let OcrPart::Text(t) = &mut parts[i] {
            if after_math && space_after_formula(t) {
                t.insert(0, ' ');
            }
            if before_math && space_before_formula(t) {
                t.push(' ');
            }
        }
    }
}

/// An inline row's LaTeX: formulas only, their LaTeX (` \quad ` between them); with text, the text as
/// `\text{...}` around the formulas.
fn row_latex(parts: &[OcrPart]) -> String {
    if !parts.iter().any(|p| matches!(p, OcrPart::Text(_))) {
        let formulas: Vec<&str> = parts.iter().map(|p| if let OcrPart::Math(f) = p { f.as_str() } else { "" }).collect();
        return formulas.join(" \\quad ");
    }
    let mut row = String::new();
    for (i, part) in parts.iter().enumerate() {
        match part {
            OcrPart::Math(f) => {
                if matches!(parts.get(i.wrapping_sub(1)), Some(OcrPart::Math(_))) {
                    row.push_str(" \\quad ");
                } else if i > 0 && f.starts_with(['^', '_']) {
                    // `\text{..}^{h}` would attach the script to the text box.
                    row.push_str("{}");
                }
                row.push_str(f);
            }
            OcrPart::Text(t) => {
                row.push_str("\\text{");
                row.push_str(&escape_text(t));
                row.push('}');
            }
        }
    }
    row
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
    use crate::layout;
    use serde_json::Value;

    fn block(kind: &str, x1: f64, y1: f64, x2: f64, y2: f64, text: &str) -> Block {
        let source = if kind == "text" { "text_rec" } else { "formula_rec" };
        let mut b = Block::new(kind, layout::xyxy_to_box(x1, y1, x2, y2), text, 0.99, source);
        b.image_size = Some((1000, 600));
        b
    }

    fn page_rows(blocks: &[Block], keep_numbers: bool) -> Vec<(String, bool)> {
        rows(&page::paragraphs(blocks), keep_numbers).into_iter().map(|l| (l.latex, l.display)).collect()
    }

    #[test]
    fn escapes_every_special() {
        assert_eq!(
            escape_text(r"a\b{c}$d&e#f^g_h%i~j"),
            r"a\textbackslash{}b\{c\}\$d\&e\#f\textasciicircum{}g\_h\%i\textasciitilde{}j"
        );
    }

    #[test]
    fn rows_have_the_kind_the_latex_has() {
        let blocks = vec![
            block("text", 10.0, 10.0, 200.0, 40.0, "The energy is"),
            block("embedding", 210.0, 10.0, 300.0, 40.0, "E = h \\nu"),
            block("text", 305.0, 10.0, 400.0, 40.0, ". where"),
            block("embedding", 410.0, 10.0, 430.0, 40.0, "^ { h }"),
            block("text", 440.0, 10.0, 600.0, 40.0, "costs 5% & more"),
            block("isolated", 300.0, 100.0, 700.0, 160.0, "\\text{例3 解方程} x ^ { 2 } = 0"),
            block("embedding", 10.0, 200.0, 100.0, 230.0, "a"),
            block("embedding", 200.0, 200.0, 300.0, 230.0, "b"),
        ];
        let blocks = layout::annotate_blocks(&blocks, Some((1000, 600)));
        assert_eq!(
            page_rows(&blocks, true),
            vec![
                (r"\text{The energy is }E = h \nu\text{. where }{}^ { h }\text{ costs 5\% \& more}".to_string(), false),
                (r"\text{例3 解方程} x ^ { 2 } = 0".to_string(), true),
                (r"a \quad b".to_string(), false),
            ]
        );
        let first = &rows(&page::paragraphs(&blocks), true)[0];
        assert_eq!(first.parts[..3], [OcrPart::Text("The energy is ".into()), OcrPart::Math("E = h \\nu".into()), OcrPart::Text(". where ".into())]);
    }

    #[test]
    fn cjk_text_gets_no_spaces() {
        let blocks = vec![
            block("text", 10.0, 10.0, 200.0, 40.0, "由方程"),
            block("embedding", 210.0, 10.0, 300.0, 40.0, "p V = n R T"),
            block("text", 305.0, 10.0, 400.0, 40.0, "可知，"),
        ];
        let blocks = layout::annotate_blocks(&blocks, Some((1000, 600)));
        assert_eq!(page_rows(&blocks, true), vec![(r"\text{由方程}p V = n R T\text{可知，}".to_string(), false)]);
    }

    #[test]
    fn equation_numbers_are_written_only_when_kept() {
        let blocks = vec![
            block("text", 10.0, 10.0, 200.0, 40.0, "so"),
            block("isolated", 300.0, 100.0, 700.0, 160.0, "E = m c ^ { 2 }\n\\tag{1.2}"),
        ];
        let blocks = layout::annotate_blocks(&blocks, Some((1000, 600)));
        let paragraphs = page::paragraphs(&blocks);
        assert_eq!(page_rows(&blocks, true)[1].0, "E = m c ^ { 2 }\n\\tag{1.2}");
        assert_eq!(page_rows(&blocks, false)[1].0, "E = m c ^ { 2 }");
        assert_eq!(page::markdown(&paragraphs, true), "so\n\n$$\nE = m c ^ { 2 }\n\\tag{1.2}\n$$");
        assert_eq!(page::markdown(&paragraphs, false), "so\n\n$$\nE = m c ^ { 2 }\n$$");
    }

    #[test]
    fn equation_tags_go() {
        assert_eq!(remove_equation_tags("E = m c ^ { 2 }\n\\tag{1.2}"), "E = m c ^ { 2 }");
        assert_eq!(remove_equation_tags(r"a = b \tag* { 3 } \\ c = d \tag{4}"), r"a = b \\ c = d");
        assert_eq!(remove_equation_tags(r"\tagline x"), r"\tagline x");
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

    /// The blocks of upstream's mixed results (`tests/data/golden-mixed`): on these pages no text sits at a
    /// formula's edge, so the Markdown is the printed lines' blocks with their `$` marks; every row is
    /// non-empty and has no `$`, and there is a display row per display formula.
    #[test]
    fn golden_pages() {
        let names = ["m01-english", "m02-chinese", "m03-numbered", "m04-heading-list", "m05-two-column", "m06-page-number", "m07-dark-mixed", "f01-quadratic", "f10-system"];
        for name in names {
            let (_, blocks) = load_golden(name).unwrap_or_else(|| panic!("tests/data/golden-mixed/{name}.json"));
            let lines = layout::merged_text_lines(&blocks);
            let plain: String = lines
                .iter()
                .flatten()
                .map(|b| {
                    let t = b.text.trim();
                    if b.is_display == Some(true) || b.kind == "isolated" {
                        format!("$${t}$$")
                    } else if b.kind == "embedding" {
                        format!("${t}$")
                    } else {
                        t.to_string()
                    }
                })
                .collect();
            let squeeze = |s: &str| s.split_whitespace().collect::<String>();
            let paragraphs = page::paragraphs(&blocks);
            assert_eq!(squeeze(&page::markdown(&paragraphs, true)), squeeze(&plain), "{name}: markdown");
            let rows = rows(&paragraphs, true);
            let displays = lines.iter().flatten().filter(|b| b.is_display == Some(true) || b.kind == "isolated").count();
            assert_eq!(rows.iter().filter(|r| r.display).count(), displays, "{name}: {rows:#?}");
            assert!(rows.iter().all(|r| !r.latex.is_empty() && (!r.latex.contains('$') || r.latex.contains("\\$"))), "{name}: {rows:?}");
        }
        let (_, blocks) = load_golden("f01-quadratic").unwrap();
        assert_eq!(page_rows(&blocks, true), vec![(blocks[0].text.trim().to_string(), true)]);
    }
}
