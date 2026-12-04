//! VisualTeX's OCR engine: the MathCraft OCR models (`mathcraft_ocr` 0.3.4, commit 046063f, int8)
//! on ONNX Runtime, with the pipeline ported from upstream and VisualTeX's own rules. One
//! algorithm for every capture: the mixed reading ([`Engine::recognize_mixed`]).
//!
//! Images are `ndarray::Array3<u8>` in height x width x channels order, the same layout as the
//! numpy arrays upstream passes around. See `README.md` for the module map and parity status.

pub mod error;

// Stage A (foundation): decoding, colour handling and bit-exact pixel operations.
pub mod image_io;
pub mod imgops;
pub mod polarity;
pub mod resize;

// Later stages; each module documents the spec section it implements.
pub mod engine;
pub mod formula_det;
pub mod formula_lines;
pub mod formula_rec;
pub mod latex;
pub mod layout;
pub mod models;
pub mod runtime;
pub mod text_det;
pub mod text_rec;
pub mod tokenizer;

/// VisualTeX: clean-ups of formula readings (see `rules.rs`).
pub mod rules;
/// VisualTeX: Chinese inside formulas (see `cjk.rs`).
pub mod cjk;
/// VisualTeX: pieces of neighbouring text cut off at the edges of a capture (see `edges.rs`).
pub mod edges;
pub mod flatten;
pub mod prep;
pub mod rows;
/// VisualTeX: captures with two polarities (a dark box on a light page, a light image in a dark app).
pub mod regions;
pub mod ink;
pub mod equation_numbers;
/// VisualTeX: the page as Markdown, lines cleaned and joined into paragraphs (see `page.rs`).
pub mod page;
/// The mixed reading, stage by stage (see `pipeline/mod.rs`).
mod pipeline;

// The app-facing layer (worker thread, result conversion, model pack, legacy clean-up, download).
#[cfg(feature = "service")]
pub mod service;

pub use engine::{Device, Engine, EngineOptions, Gpu, ImageInput, MixedResult, Stage, WarmupReport};
pub use error::{Error, Result};
pub use layout::{Block, Region};
pub use models::{verify_model_dir, ModelReport, ModelStatus};
