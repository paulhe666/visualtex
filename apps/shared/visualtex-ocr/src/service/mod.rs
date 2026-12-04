//! The app-facing layer (feature `service`): everything both VisualTeX apps need around the
//! engine, platform-neutral, so the Windows and macOS backends only wire commands and paths.
//!
//! - [`LocalOcr`] ([`local`]): one [`crate::Engine`] owned by a worker thread; serialised requests,
//!   stage progress, cancellation, warm-up, device choice with automatic CPU fallback, status.
//! - [`OcrOutput`] ([`output`]): the one result conversion every consumer uses: `markdown`
//!   (upstream's merged text) and `formulas` (one LaTeX row per output line).
//! - Model pack ([`pack`]): `pack.json`, [`install_pack`], [`verify`], [`remove`].
//! - [`remove_legacy_ocr_data`] ([`legacy`]): deletes the old Python/Paddle OCR roots.
//! - [`download_pack`] ([`download`], feature `download`): resumable HTTP download of the pack.
//!
//! Errors are [`ServiceError`]: a stable [`ErrorCode`] for the app to translate plus an English
//! message. A cancelled request displays as exactly `OCR_CANCELLED` (the apps' existing contract).

pub mod legacy;
pub mod local;
pub mod output;
pub mod pack;

#[cfg(feature = "download")]
pub mod download;

use std::fmt;

pub use legacy::{macos_legacy_candidates, read_legacy_storage_config, remove_legacy_ocr_data, windows_legacy_candidates, RemovedPath};
pub use local::{device_label, LocalOcr, LocalOcrOptions, OcrMode, OcrStatus};
pub use output::{formula_rows, remove_equation_tags, strip_equation_numbers, OcrBlock, OcrLine, OcrOutput};
pub use pack::{
    install_pack, remove, verify, PackFile, PackInfo, PackManifest, PackModel, PackStatus, PACK_FILE_NAME, PACK_INSTALL_DIR, PACK_SHA256, PACK_SIZE,
    PACK_URL,
};

#[cfg(feature = "download")]
pub use download::{download_pack, download_pack_with_client, DownloadCancel, DownloadProgress, DownloadState};

/// Stable error codes (serialised as the strings returned by [`ErrorCode::as_str`]).
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, serde::Serialize)]
pub enum ErrorCode {
    /// The request was cancelled. Display text is exactly `OCR_CANCELLED`.
    #[serde(rename = "OCR_CANCELLED")]
    Cancelled,
    /// The model pack is not installed or damaged (the message lists the files).
    #[serde(rename = "OCR_MODELS_MISSING")]
    ModelsMissing,
    /// The image cannot be decoded or is not supported.
    #[serde(rename = "OCR_INVALID_IMAGE")]
    InvalidImage,
    /// ONNX Runtime or the pipeline failed.
    #[serde(rename = "OCR_ENGINE_FAILED")]
    Engine,
    /// The worker thread is gone (it panicked or was shut down).
    #[serde(rename = "OCR_WORKER_STOPPED")]
    WorkerStopped,
    /// The model pack file is not a valid VisualTeX OCR pack.
    #[serde(rename = "OCR_PACK_INVALID")]
    PackInvalid,
    /// A file system operation failed.
    #[serde(rename = "OCR_IO")]
    Io,
    /// The download failed (network, HTTP status, size).
    #[serde(rename = "OCR_DOWNLOAD_FAILED")]
    Download,
    /// The downloaded file's SHA-256 is wrong.
    #[serde(rename = "OCR_CHECKSUM_MISMATCH")]
    Checksum,
}

impl ErrorCode {
    pub fn as_str(self) -> &'static str {
        match self {
            ErrorCode::Cancelled => "OCR_CANCELLED",
            ErrorCode::ModelsMissing => "OCR_MODELS_MISSING",
            ErrorCode::InvalidImage => "OCR_INVALID_IMAGE",
            ErrorCode::Engine => "OCR_ENGINE_FAILED",
            ErrorCode::WorkerStopped => "OCR_WORKER_STOPPED",
            ErrorCode::PackInvalid => "OCR_PACK_INVALID",
            ErrorCode::Io => "OCR_IO",
            ErrorCode::Download => "OCR_DOWNLOAD_FAILED",
            ErrorCode::Checksum => "OCR_CHECKSUM_MISMATCH",
        }
    }
}

/// An error of the service layer: a code for the app and an English message.
#[derive(Clone, Debug, PartialEq, Eq, serde::Serialize)]
pub struct ServiceError {
    pub code: ErrorCode,
    pub message: String,
}

pub type ServiceResult<T> = std::result::Result<T, ServiceError>;

impl ServiceError {
    pub fn new(code: ErrorCode, message: impl Into<String>) -> Self {
        ServiceError { code, message: message.into() }
    }

    pub fn cancelled() -> Self {
        ServiceError::new(ErrorCode::Cancelled, "OCR_CANCELLED")
    }

    pub fn is_cancelled(&self) -> bool {
        self.code == ErrorCode::Cancelled
    }

    pub(crate) fn io(what: impl fmt::Display, error: impl fmt::Display) -> Self {
        ServiceError::new(ErrorCode::Io, format!("{what}: {error}"))
    }

    pub(crate) fn pack(message: impl Into<String>) -> Self {
        ServiceError::new(ErrorCode::PackInvalid, message)
    }
}

impl fmt::Display for ServiceError {
    /// `OCR_CANCELLED` for cancellation, the message otherwise.
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        if self.code == ErrorCode::Cancelled {
            f.write_str(ErrorCode::Cancelled.as_str())
        } else {
            f.write_str(&self.message)
        }
    }
}

impl std::error::Error for ServiceError {}

impl From<crate::Error> for ServiceError {
    fn from(e: crate::Error) -> Self {
        use crate::Error;
        let code = match &e {
            Error::Cancelled => return ServiceError::cancelled(),
            Error::Decode(_) | Error::UnsupportedImage(_) | Error::InvalidInput(_) => ErrorCode::InvalidImage,
            Error::Model(_) | Error::Ort(_) | Error::Io(_) => ErrorCode::Engine,
        };
        ServiceError::new(code, e.to_string())
    }
}

/// Loads ONNX Runtime from `path` (feature `load-dynamic`; e.g. `<exe dir>/onnxruntime.dll`). Call it
/// once at start-up before any OCR; later calls are no-ops. Without it ort loads
/// `ORT_DYLIB_PATH` or the default library name on first use and panics when that fails (the
/// worker turns the panic into `OCR_ENGINE_FAILED`, but this gives the clear error).
#[cfg(feature = "load-dynamic")]
pub fn load_onnxruntime(path: &std::path::Path) -> ServiceResult<()> {
    ort::init_from(path)
        .map(drop)
        .map_err(|e| ServiceError::new(ErrorCode::Engine, format!("ONNX Runtime could not be loaded from {}: {e}", path.display())))
}

/// Lower-case hex of a digest.
pub(crate) fn hex(bytes: &[u8]) -> String {
    bytes.iter().map(|b| format!("{b:02x}")).collect()
}
