//! The mixed reading, the one algorithm for every capture, stage by stage in the order [`Ocr::read`]
//! runs them:
//!
//! 1. prepare: two polarities in one capture ([`crate::regions`]: crop to an inset canvas, invert dark
//!    regions), polarity, the image preparation of [`crate::prep`] (dark captures, uneven paper, ruled
//!    lines), text cut off at the capture edges cleared ([`crate::edges`]);
//! 2. detect: formula boxes, uninformative ones dropped;
//! 3. [`display`]: one display formula, or a page;
//! 4. [`whole`]: a one-display capture read as one formula with its equation number;
//! 5. [`formulas`] (with [`chinese`]): the formula boxes of a page read;
//! 6. [`text`]: the text lines around the formulas;
//! 7. layout ([`crate::layout`]): equation numbers bound to their displays, formula/text conflicts
//!    resolved, reading order, Markdown.

mod chinese;
mod display;
mod formulas;
mod text;
mod whole;

use ndarray::Array3;

use crate::engine::{MixedResult, Stage};
use crate::formula_det::{FormulaBox, FormulaDetector};
use crate::formula_rec::FormulaRecognizer;
use crate::latex;
use crate::layout::{self, Block, Box4, InformativeParams, Region};
use crate::polarity::normalize_formula_polarity;
use crate::text_det::TextDetector;
use crate::text_rec::TextRecognizer;
use crate::{equation_numbers, Result};

/// The four models, created by [`crate::Engine::warmup`].
#[derive(Default)]
pub(crate) struct Models {
    pub formula_det: Option<FormulaDetector>,
    pub formula_rec: Option<FormulaRecognizer>,
    pub text_det: Option<TextDetector>,
    pub text_rec: Option<TextRecognizer>,
}

/// One reading: the models, the score below which a text line is dropped, and the page's text readings kept
/// between its two text passes.
pub(crate) struct Ocr<'a> {
    pub m: &'a mut Models,
    pub min_text_score: f64,
    pub text: text::TextCache,
}

impl Ocr<'_> {
    /// The mixed reading of a loaded image; `enter` is called before each stage (see [`Stage`]).
    pub(crate) fn read(&mut self, rgb: Array3<u8>, enter: &dyn Fn(Stage) -> Result<()>, provider: String) -> Result<MixedResult> {
        // 1. prepare (a capture with two polarities first: crop to an inset canvas, invert dark regions)
        let mut rgb = rgb;
        crate::regions::crop_to_content(&mut rgb);
        crate::regions::invert_dark_regions(&mut rgb);
        let mut rgb = normalize_formula_polarity(rgb.view());
        crate::prep::prepare(&mut rgb);
        crate::edges::clear_edge_fragments(&mut rgb, self.m.text_rec.as_mut());
        let (height, width, _) = rgb.dim();
        let size = Some((width as i64, height as i64));

        // 2. detect
        enter(Stage::Detect)?;
        let detected = self.m.formula_det.as_mut().unwrap().detect(&rgb)?;
        let formula_boxes: Vec<FormulaBox> = crate::formula_det::merge_contained(
            detected.into_iter().filter(|f| layout::is_informative_box(rgb.view(), &f.box_, &InformativeParams::FORMULA)).collect(),
        );

        // 3. one display formula, or a page (the text read here is kept for the page)
        let mut one_display = display::is_formula_dominant_image(rgb.view(), &formula_boxes)?;
        let mut early_text: Option<(Vec<Box4>, Vec<Block>)> = None;
        if !one_display && !formula_boxes.is_empty() {
            let boxes: Vec<Box4> = formula_boxes.iter().map(|f| f.box_).collect();
            let texts = self.mixed_text_ocr(rgb.view(), &boxes)?;
            one_display = !display::has_prose_line(&texts, &formula_boxes);
            early_text = Some((boxes, texts));
        }

        // 4. one display formula: read whole, with its number
        if one_display {
            enter(Stage::RecognizeFormulas)?;
            let (text, score) = self.read_numbered_formula(&rgb)?;
            enter(Stage::Layout)?;
            let mut block = Block::new("formula", whole::full_image_box(width, height), text, score, "formula_rec");
            block.confidence_flags = latex::latex_quality_flags(&block.text).into_iter().map(String::from).collect();
            let blocks = layout::annotate_blocks(&[block], size);
            return Ok(MixedResult { text: crate::page::markdown(&crate::page::paragraphs(&blocks), true), regions: Vec::new(), blocks, provider });
        }

        // 5. a page: display lines become display boxes, then every formula box is read
        enter(Stage::RecognizeFormulas)?;
        let formula_boxes = match early_text.as_ref() {
            Some((_, texts)) => display::group_display_lines(formula_boxes, texts),
            None => formula_boxes,
        };
        let mut formula_blocks = self.read_formula_boxes(&rgb, &formula_boxes)?;

        // 6. text lines (the early reading when the formula boxes did not change; else its unchanged pieces)
        let all_formula_boxes: Vec<Box4> = formula_boxes.iter().map(|f| f.box_).collect();
        enter(Stage::RecognizeText)?;
        let mut text_blocks = match early_text {
            Some((boxes, t)) if boxes == all_formula_boxes => t,
            _ => self.mixed_text_ocr(rgb.view(), &all_formula_boxes)?,
        };

        // 7. layout
        text_blocks = equation_numbers::bind_equation_numbers(&mut formula_blocks, text_blocks);
        let mut blocks: Vec<Block> = text_blocks.iter().cloned().chain(formula_blocks).collect();
        if blocks.is_empty() {
            let (text, score) = self.formula_rgb(rgb.view())?;
            let mut block = Block::new("formula", whole::full_image_box(width, height), text, score, "formula_fallback");
            block.confidence_flags = latex::latex_quality_flags(&block.text).into_iter().map(String::from).collect();
            blocks.push(block);
        }
        enter(Stage::Layout)?;
        let blocks = layout::resolve_formula_text_conflicts(&blocks, size);
        let ordered = layout::annotate_blocks(&blocks, size);
        let regions = text_blocks.iter().map(|b| Region { bbox: b.bbox, text: b.text.clone(), score: b.score }).collect();
        Ok(MixedResult { text: crate::page::markdown(&crate::page::paragraphs(&ordered), true), regions, blocks: ordered, provider })
    }
}
