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
    /// What the local engine reads the image as: `"formula"` (default: the formula editor,
    /// Anywhere, Office equations, silent OCR, MCP) or `"document"` (document mode: text and
    /// formulas as Markdown). Online providers ignore it.
    #[serde(default)]
    pub(crate) mode: OcrMode,
}

pub(crate) use visualtex_ocr::service::OcrMode;

pub(crate) fn local_ocr_model() -> String {
    LOCAL_OCR_MODEL.to_string()
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub(crate) struct OcrFormulaResult {
    pub(crate) latex: String,
}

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
    fn requests_without_a_model_are_local() {
        let request: OcrImageRequest = serde_json::from_str(r#"{"bytes":[1],"extension":"png"}"#).unwrap();
        assert_eq!(request.model, LOCAL_OCR_MODEL);
    }
}
