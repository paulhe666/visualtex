//! Crate error type. Upstream raises Python exceptions; here every fallible stage returns
//! `Result<T, Error>` so the app can turn failures into its own messages.

use std::fmt;

#[derive(Debug)]
pub enum Error {
    Io(std::io::Error),
    /// The file could not be decoded as an image.
    Decode(String),
    /// The image decodes but uses a layout upstream cannot handle either (for example a 4-channel
    /// array passed to `load_image_rgb`, which raises `ValueError` upstream).
    UnsupportedImage(String),
    /// Arguments that upstream would reject (for example a resize to a zero-sized image, which
    /// makes `cv2.resize` raise).
    InvalidInput(String),
    /// ONNX Runtime errors.
    Ort(ort::Error),
    /// Missing or corrupt model files.
    Model(String),
    /// The caller's stage callback asked to stop ([`crate::Engine::recognize_mixed_with`]).
    Cancelled,
}

pub type Result<T> = std::result::Result<T, Error>;

impl fmt::Display for Error {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Error::Io(e) => write!(f, "I/O error: {e}"),
            Error::Decode(m) => write!(f, "image decode error: {m}"),
            Error::UnsupportedImage(m) => write!(f, "unsupported image: {m}"),
            Error::InvalidInput(m) => write!(f, "invalid input: {m}"),
            Error::Ort(e) => write!(f, "ONNX Runtime error: {e}"),
            Error::Model(m) => write!(f, "model error: {m}"),
            Error::Cancelled => write!(f, "cancelled"),
        }
    }
}

impl std::error::Error for Error {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Error::Io(e) => Some(e),
            Error::Ort(e) => Some(e),
            _ => None,
        }
    }
}

impl From<std::io::Error> for Error {
    fn from(e: std::io::Error) -> Self {
        Error::Io(e)
    }
}

impl From<ort::Error> for Error {
    fn from(e: ort::Error) -> Self {
        Error::Ort(e)
    }
}

/// Session-builder errors carry the builder back so a caller could retry; this crate only reports them.
impl From<ort::Error<ort::session::builder::SessionBuilder>> for Error {
    fn from(e: ort::Error<ort::session::builder::SessionBuilder>) -> Self {
        Error::Model(format!("ONNX Runtime session options: {e}"))
    }
}
