//! The OCR types both backends have word for word: the request and result types, the event bus the Office editor
//! polls and small helpers. Each backend includes this file as its ocr::common module and re-exports it, so `super`
//! is that backend's ocr module (its imports).

use super::*;

pub(crate) const MAX_IMAGE_BYTES: usize = 20 * 1024 * 1024;
pub(crate) const OCR_CANCELLED: &str = "OCR_CANCELLED";
/// The one local model (the MathCraft int8 pack in mixed mode); the frontend's LOCAL_OCR_MODEL.id.
pub(crate) const LOCAL_OCR_MODEL: &str = "mathcraft-int8";
pub(crate) const MAX_OCR_EVENTS: usize = 256;

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct OcrEventRecord {
    pub(crate) id: u64,
    pub(crate) event: String,
    pub(crate) payload: Value,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct OcrEventEnvelope {
    pub(crate) cursor: u64,
    pub(crate) events: Vec<OcrEventRecord>,
}

#[derive(Clone, Default)]
pub(crate) struct OcrEventBus {
    pub(crate) next_id: Arc<AtomicU64>,
    pub(crate) events: Arc<Mutex<VecDeque<OcrEventRecord>>>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct OcrImageRequest {
    pub(crate) bytes: Vec<u8>,
    pub(crate) extension: String,
    /// "mathcraft-int8" from the frontend; only used to label online progress events.
    #[serde(default = "local_ocr_model")]
    pub(crate) model: String,
}

pub(crate) fn local_ocr_model() -> String {
    LOCAL_OCR_MODEL.to_string()
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub(crate) struct OcrFormulaResult {
    pub(crate) latex: String,
}

/// One row of a local result with its kind, as its LaTeX decides it: `"display"` (a display formula) or
/// `"inline"` (a paragraph's text with its inline formulas, the text as `\text{..}`), and the row as text and
/// math parts (background OCR's copy).
#[derive(Debug, Clone, Serialize, Deserialize)]
pub(crate) struct OcrLineResult {
    pub(crate) latex: String,
    pub(crate) mode: String,
    pub(crate) parts: Vec<OcrPart>,
}

pub(crate) use visualtex_ocr::service::OcrPart;

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct OcrRecognitionResult {
    pub(crate) provider: String,
    pub(crate) model: String,
    pub(crate) elapsed_ms: u64,
    pub(crate) processed_width: u32,
    pub(crate) processed_height: u32,
    /// One LaTeX row a line (text as \text{...}).
    pub(crate) formulas: Vec<OcrFormulaResult>,
    /// Local results: the page as Markdown (what document mode inserts); online results: none.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub(crate) markdown: Option<String>,
    /// Local results: the rows with their kind (formula mode, background OCR); online results: none.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub(crate) lines: Option<Vec<OcrLineResult>>,
    /// Local results: the engine's layout blocks; online results: none.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub(crate) blocks: Option<Vec<Value>>,
}

impl OcrRecognitionResult {
    /// An online provider's result: formulas only.
    pub(crate) fn online(
        provider: &str,
        model: String,
        elapsed_ms: u64,
        processed_width: u32,
        processed_height: u32,
        formulas: Vec<String>,
    ) -> Self {
        Self {
            provider: provider.to_string(),
            model,
            elapsed_ms,
            processed_width,
            processed_height,
            formulas: formulas.into_iter().map(|latex| OcrFormulaResult { latex }).collect(),
            markdown: None,
            lines: None,
            blocks: None,
        }
    }

    /// The formulas as one text: one row a line (MCP, copying).
    pub(crate) fn latex_lines(&self) -> String {
        self.formulas
            .iter()
            .map(|formula| formula.latex.trim())
            .filter(|latex| !latex.is_empty())
            .collect::<Vec<_>>()
            .join("\n")
    }
}

/// Background OCR's copy of a local result's rows: an inline row as its text parts with the math wrapped
/// inline (`\(..\)` for `inline-paren`, `$$..$$` for `inline-text-double-dollar`, else `$..$`), each run of
/// display rows in the copy format by `display` (the backend's formatter). The raw format, and rows
/// without an inline one, are all `display`'s.
pub(crate) fn format_ocr_lines_for_copy(
    lines: &[OcrLineResult],
    format: &str,
    display: impl Fn(&[String], &str) -> String,
) -> String {
    let rows: Vec<&OcrLineResult> = lines.iter().filter(|line| !line.latex.trim().is_empty()).collect();
    if format == "raw" || rows.iter().all(|line| line.mode != "inline") {
        let all: Vec<String> = rows.iter().map(|line| line.latex.trim().to_string()).collect();
        return display(&all, format);
    }
    let (open, close) = match format {
        "inline-paren" => ("\\(", "\\)"),
        "inline-text-double-dollar" => ("$$", "$$"),
        _ => ("$", "$"),
    };
    let mut blocks: Vec<(String, bool)> = Vec::new();
    let mut group: Vec<String> = Vec::new();
    for line in rows {
        if line.mode != "inline" {
            group.push(line.latex.trim().to_string());
            continue;
        }
        if !group.is_empty() {
            blocks.push((display(&group, format), true));
            group.clear();
        }
        let text: String = line
            .parts
            .iter()
            .map(|part| match part {
                OcrPart::Text(text) => text.clone(),
                OcrPart::Math(math) => format!("{open}{}{close}", math.trim()),
            })
            .collect();
        blocks.push((text.trim().to_string(), false));
    }
    if !group.is_empty() {
        blocks.push((display(&group, format), true));
    }
    let mut out = String::new();
    for (i, (text, is_display)) in blocks.iter().enumerate() {
        if i > 0 {
            // consecutive text lines stay one paragraph; a display block is a paragraph of its own
            out.push_str(if *is_display || blocks[i - 1].1 { "\n\n" } else { "\n" });
        }
        out.push_str(text);
    }
    out
}

impl OcrEventBus {
    pub(crate) fn publish<T: Serialize>(&self, event: &str, payload: &T) {
        let Ok(payload) = serde_json::to_value(payload) else {
            return;
        };
        let id = self.next_id.fetch_add(1, Ordering::SeqCst) + 1;
        if let Ok(mut events) = self.events.lock() {
            events.push_back(OcrEventRecord {
                id,
                event: event.to_string(),
                payload,
            });
            while events.len() > MAX_OCR_EVENTS {
                events.pop_front();
            }
        }
    }

    pub(crate) fn poll(&self, cursor: u64, event: Option<&str>) -> OcrEventEnvelope {
        let events = self
            .events
            .lock()
            .map(|events| {
                events
                    .iter()
                    .filter(|item| item.id > cursor)
                    .filter(|item| event.is_none_or(|name| item.event == name))
                    .cloned()
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default();
        OcrEventEnvelope {
            cursor: self.next_id.load(Ordering::SeqCst),
            events,
        }
    }
}

pub(crate) async fn wait_for_ocr_cancellation(generation: Arc<AtomicU64>, expected: u64) {
    loop {
        if generation.load(Ordering::SeqCst) != expected {
            return;
        }
        tokio::time::sleep(Duration::from_millis(80)).await;
    }
}

#[cfg(test)]
mod common_tests {
    use super::*;

    #[test]
    fn ocr_event_bus_supports_cursor_filtering_and_bounded_history() {
        let events = OcrEventBus::default();
        let baseline = events.poll(u64::MAX, None);
        assert_eq!(baseline.cursor, 0);
        assert!(baseline.events.is_empty());

        events.publish(
            "ocr-model-download-progress",
            &serde_json::json!({ "state": "downloading", "percent": 5 }),
        );
        events.publish(
            "ocr-recognition-progress",
            &serde_json::json!({ "stage": "detect", "model": LOCAL_OCR_MODEL }),
        );

        let download_only = events.poll(0, Some("ocr-model-download-progress"));
        assert_eq!(download_only.cursor, 2);
        assert_eq!(download_only.events.len(), 1);
        assert_eq!(download_only.events[0].event, "ocr-model-download-progress");

        let incremental = events.poll(1, None);
        assert_eq!(incremental.events.len(), 1);
        assert_eq!(incremental.events[0].id, 2);

        for index in 0..(MAX_OCR_EVENTS + 20) {
            events.publish("ocr-recognition-progress", &serde_json::json!({ "index": index }));
        }
        let bounded = events.poll(0, None);
        assert_eq!(bounded.events.len(), MAX_OCR_EVENTS);
        assert_eq!(bounded.cursor, (MAX_OCR_EVENTS + 22) as u64);
        assert!(bounded.events.first().is_some_and(|event| event.id > 1));
    }

    #[test]
    fn online_results_omit_markdown_and_blocks() {
        let result = OcrRecognitionResult::online("mathpix", "v3".into(), 5, 10, 20, vec!["x=1".into(), " ".into(), "y".into()]);
        let value = serde_json::to_value(&result).unwrap();
        assert!(value.get("markdown").is_none());
        assert!(value.get("blocks").is_none());
        assert!(value.get("backgroundInverted").is_none());
        assert_eq!(value["formulas"][0]["latex"], "x=1");
        assert_eq!(result.latex_lines(), "x=1\ny");
    }

    #[test]
    fn background_ocr_copies_text_outside_the_math() {
        let text = |t: &str| OcrPart::Text(t.into());
        let math = |m: &str| OcrPart::Math(m.into());
        let inline = |latex: &str, parts: Vec<OcrPart>| OcrLineResult { latex: latex.into(), mode: "inline".into(), parts };
        let display_row = |latex: &str| OcrLineResult { latex: latex.into(), mode: "display".into(), parts: vec![math(latex)] };
        let display = |rows: &[String], format: &str| {
            rows.iter().map(|row| format!("[{format}:{row}]")).collect::<Vec<_>>().join("\n")
        };
        let lines = vec![
            inline(r"\text{Speed }v=t\text{, where}", vec![text("Speed "), math("v=t"), text(", where")]),
            inline(
                r"\text{and }{}^{h}\text{ is }\begin{cases} a & \text{if } b \end{cases}",
                vec![text("and "), math("^{h}"), text(" is "), math(r"\begin{cases} a & \text{if } b \end{cases}")],
            ),
            display_row("x=1"),
            display_row("y=2"),
            inline(r"\text{then}", vec![text("then")]),
        ];
        assert_eq!(
            format_ocr_lines_for_copy(&lines, "mixed-inline-display", display),
            "Speed $v=t$, where\nand $^{h}$ is $\\begin{cases} a & \\text{if } b \\end{cases}$\n\n[mixed-inline-display:x=1]\n[mixed-inline-display:y=2]\n\nthen"
        );
        assert_eq!(format_ocr_lines_for_copy(&lines[..1], "inline-paren", display), "Speed \\(v=t\\), where");
        // raw, and rows without an inline one: all the backend's format
        assert_eq!(format_ocr_lines_for_copy(&lines[..1], "raw", display), r"[raw:\text{Speed }v=t\text{, where}]");
        assert_eq!(format_ocr_lines_for_copy(&lines[2..4], "align", display), "[align:x=1]\n[align:y=2]");
    }

    #[test]
    fn requests_without_a_model_are_local() {
        let request: OcrImageRequest = serde_json::from_str(r#"{"bytes":[1],"extension":"png"}"#).unwrap();
        assert_eq!(request.model, LOCAL_OCR_MODEL);
    }
}
