//! OCR for the Office editor: the local engine and the remote providers through the shared OCR state.

use super::*;

#[derive(Debug, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct OcrStatusQuery {
    pub(super) force_refresh: Option<bool>,
}

#[derive(Debug, Default, Deserialize)]
pub(super) struct OcrEventsQuery {
    pub(super) cursor: Option<u64>,
    pub(super) event: Option<String>,
}

pub(super) fn ocr_error_response(error: String) -> Response {
    let status = if error.contains("OCR_CANCELLED") {
        StatusCode::CONFLICT
    } else if error.contains("OCR_MODEL_MISSING")
        || error.contains("OCR_ENGINE_UNAVAILABLE")
        || error.contains("not installed")
    {
        StatusCode::SERVICE_UNAVAILABLE
    } else {
        StatusCode::BAD_REQUEST
    };
    (status, Json(serde_json::json!({ "error": error }))).into_response()
}

pub(super) fn ocr_app(context: &ServerContext) -> Result<tauri::AppHandle, Box<Response>> {
    context.companion.app.clone().ok_or_else(|| {
        Box::new(
            (
                StatusCode::SERVICE_UNAVAILABLE,
                Json(serde_json::json!({
                    "error": "The VisualTeX OCR service is unavailable in this runtime"
                })),
            )
                .into_response(),
        )
    })
}

pub(super) async fn get_ocr_status(
    State(context): State<ServerContext>,
    Query(query): Query<OcrStatusQuery>,
) -> Response {
    let app = match ocr_app(&context) {
        Ok(app) => app,
        Err(response) => return *response,
    };
    match context
        .companion
        .ocr
        .runtime_status(app, query.force_refresh.unwrap_or(false))
        .await
    {
        Ok(status) => Json(status).into_response(),
        Err(error) => ocr_error_response(error),
    }
}

pub(super) async fn get_ocr_provider_configuration(
    State(context): State<ServerContext>,
) -> Response {
    let app = match ocr_app(&context) {
        Ok(app) => app,
        Err(response) => return *response,
    };
    match context.companion.ocr.provider_configuration(&app) {
        Ok(configuration) => Json(configuration).into_response(),
        Err(error) => ocr_error_response(error),
    }
}

pub(super) async fn put_ocr_provider_configuration(
    State(context): State<ServerContext>,
    Json(configuration): Json<crate::ocr::provider::OcrProviderConfigurationUpdate>,
) -> Response {
    let app = match ocr_app(&context) {
        Ok(app) => app,
        Err(response) => return *response,
    };
    match context
        .companion
        .ocr
        .save_provider_configuration(&app, configuration)
    {
        Ok(configuration) => Json(configuration).into_response(),
        Err(error) => ocr_error_response(error),
    }
}

pub(super) fn ocr_header(headers: &HeaderMap, name: &'static str) -> Option<String> {
    headers
        .get(name)
        .and_then(|value| value.to_str().ok())
        .map(str::trim)
        .filter(|value| !value.is_empty())
        .map(str::to_string)
}

pub(super) async fn recognize_ocr(
    State(context): State<ServerContext>,
    headers: HeaderMap,
    body: Bytes,
) -> Response {
    let content_type = headers
        .get(header::CONTENT_TYPE)
        .and_then(|value| value.to_str().ok())
        .unwrap_or_default();
    if !content_type
        .to_ascii_lowercase()
        .starts_with("application/octet-stream")
    {
        return (
            StatusCode::UNSUPPORTED_MEDIA_TYPE,
            Json(serde_json::json!({
                "error": "OCR recognition requires application/octet-stream"
            })),
        )
            .into_response();
    }
    if body.is_empty() {
        return (
            StatusCode::BAD_REQUEST,
            Json(serde_json::json!({ "error": "The OCR image is empty" })),
        )
            .into_response();
    }
    if body.len() > crate::ocr::MAX_IMAGE_BYTES {
        return (
            StatusCode::PAYLOAD_TOO_LARGE,
            Json(serde_json::json!({
                "error": "The OCR image is larger than the 20 MB limit"
            })),
        )
            .into_response();
    }

    // the editor names the local model ("mathcraft-int8"); the active provider decides where it goes
    let model = ocr_header(&headers, "x-visualtex-ocr-model")
        .unwrap_or_else(crate::ocr::local_ocr_model);
    let extension =
        ocr_header(&headers, "x-visualtex-ocr-extension").unwrap_or_else(|| "png".to_string());
    if model.len() > 80 || extension.len() > 12 {
        return (
            StatusCode::BAD_REQUEST,
            Json(serde_json::json!({ "error": "Invalid OCR request headers" })),
        )
            .into_response();
    }

    let app = match ocr_app(&context) {
        Ok(app) => app,
        Err(response) => return *response,
    };
    // the Office editors read one formula; "document" reads a page (text and formulas)
    let mode = match ocr_header(&headers, "x-visualtex-ocr-mode").as_deref() {
        Some("document") => crate::ocr::OcrMode::Document,
        _ => crate::ocr::OcrMode::Formula,
    };
    let request = crate::ocr::OcrImageRequest {
        bytes: body.to_vec(),
        extension,
        model,
        mode,
    };
    match context.companion.ocr.recognize(app, request).await {
        Ok(result) => Json(result).into_response(),
        Err(error) => ocr_error_response(error),
    }
}

/// The capture request body (older editors send a `captureMode`, which is ignored).
#[derive(Debug, Default, Deserialize)]
pub(super) struct OcrCaptureRequest {}

/// Quick OCR from the Office editor: the editor window steps aside while the
/// user takes a screenshot (VisualTeX's own region screenshot),
/// then comes back to the front. 204 when the screenshot was cancelled.
#[cfg(target_os = "windows")]
pub(super) async fn capture_ocr_screenshot(
    State(context): State<ServerContext>,
    Json(_request): Json<OcrCaptureRequest>,
) -> Response {
    let app = match ocr_app(&context) {
        Ok(app) => app,
        Err(response) => return *response,
    };
    let editor = app.get_webview_window(OFFICE_EDITOR_WINDOW_LABEL);
    // the screenshot freezes the screen at once: the editor must already be gone (as the main app's)
    let capture = tauri::async_runtime::spawn_blocking({
        let editor = editor.clone();
        move || {
            if let Some(window) = editor.as_ref() {
                let _ = crate::windows_quick_ocr::hide_for_capture(window);
            }
            crate::windows_quick_ocr::capture_windows_quick_ocr_image()
        }
    })
    .await;
    if let Some(window) = editor.as_ref() {
        crate::windows_quick_ocr::restore_after_capture(window);
        let _ = bring_session_window_to_front(window, None);
    }
    match capture {
        Err(error) => ocr_error_response(format!("Screenshot task failed: {error}")),
        Ok(Err(error)) => ocr_error_response(error),
        Ok(Ok(None)) => StatusCode::NO_CONTENT.into_response(),
        Ok(Ok(Some(capture))) => Json(capture).into_response(),
    }
}

#[cfg(not(target_os = "windows"))]
pub(super) async fn capture_ocr_screenshot(
    State(_context): State<ServerContext>,
    Json(_request): Json<OcrCaptureRequest>,
) -> Response {
    (
        StatusCode::NOT_IMPLEMENTED,
        Json(serde_json::json!({ "error": "Quick OCR screenshots are available on Windows only" })),
    )
        .into_response()
}

pub(super) async fn cancel_ocr(State(context): State<ServerContext>) -> Response {
    let app = match ocr_app(&context) {
        Ok(app) => app,
        Err(response) => return *response,
    };
    match context.companion.ocr.cancel(&app) {
        Ok(()) => StatusCode::NO_CONTENT.into_response(),
        Err(error) => ocr_error_response(error),
    }
}

pub(super) async fn warmup_ocr(
    State(context): State<ServerContext>,
    headers: HeaderMap,
) -> Response {
    // X-VisualTeX-Ocr-Model ("mathcraft-int8") is accepted and ignored: there is one local model
    if ocr_header(&headers, "x-visualtex-ocr-model").is_some_and(|model| model.len() > 80) {
        return (
            StatusCode::BAD_REQUEST,
            Json(serde_json::json!({ "error": "Invalid OCR model" })),
        )
            .into_response();
    }
    let app = match ocr_app(&context) {
        Ok(app) => app,
        Err(response) => return *response,
    };
    match context.companion.ocr.warmup(app).await {
        Ok(()) => StatusCode::NO_CONTENT.into_response(),
        Err(error) => ocr_error_response(error),
    }
}

pub(super) async fn get_ocr_events(
    State(context): State<ServerContext>,
    Query(query): Query<OcrEventsQuery>,
) -> Response {
    if query.event.as_ref().is_some_and(|event| event.len() > 64) {
        return (
            StatusCode::BAD_REQUEST,
            Json(serde_json::json!({ "error": "Invalid OCR event filter" })),
        )
            .into_response();
    }
    Json(
        context
            .companion
            .ocr
            .poll_events(query.cursor.unwrap_or(u64::MAX), query.event.as_deref()),
    )
    .into_response()
}
