//! Stage 5: the formula boxes of a page read in one batch: Chinese runs painted as placeholders and
//! put back as `\text{}` (a box whose reading does not fit is read again with the next shape, at last
//! plainly), each reading tidied, a lone script made its letter, every reading made compilable, and a
//! display box holding its equation number read again with the number as `\tag{..}`.

use ndarray::{Array3, ArrayView3};

use super::Ocr;
use crate::formula_det::{FormulaBox, FormulaKind};
use crate::formula_lines;
use crate::latex;
use crate::layout::{self, Block};
use crate::polarity::normalize_formula_polarity;
use crate::resize::get_crop_image;
use crate::{cjk, equation_numbers, Error, Result};

impl Ocr<'_> {
    /// One block per formula box, in box order.
    pub(super) fn read_formula_boxes(&mut self, rgb: &Array3<u8>, formula_boxes: &[FormulaBox]) -> Result<Vec<Block>> {
        let (height, width, _) = rgb.dim();
        let mut chinese: Vec<Vec<cjk::Region>> = Vec::with_capacity(formula_boxes.len());
        for f in formula_boxes {
            chinese.push(self.chinese_regions_in_box(rgb.view(), f)?);
        }
        let mut pending: Vec<usize> = (0..formula_boxes.len()).filter(|&i| !chinese[i].is_empty()).collect();
        // each box's regions painted with alternating shapes (see [`cjk::assign`])
        let paint_round = |boxes: &[usize], round: usize| {
            let all: Vec<cjk::Region> = boxes.iter().flat_map(|&i| chinese[i].iter().cloned()).collect();
            let glyphs: Vec<cjk::Glyph> = boxes.iter().flat_map(|&i| cjk::assign(chinese[i].len(), round)).collect();
            cjk::paint_with(rgb.view(), &all, &glyphs)
        };
        let starred = (!pending.is_empty()).then(|| paint_round(&pending, 0));
        // a box cut from the page (never turned: a fraction alone is taller than wide)
        let crop = |page: ArrayView3<u8>, f: &FormulaBox| get_crop_image(page, layout::box_to_points(&f.box_), false);
        let crops: Vec<Array3<u8>> = formula_boxes
            .iter()
            .enumerate()
            .map(|(i, f)| crop(if chinese[i].is_empty() { rgb.view() } else { starred.as_ref().unwrap().view() }, f))
            .collect::<Result<_>>()?;
        let mut results = self.read_crops(&crops)?;
        // Chinese inside formula boxes: the placeholder tokens become \text{}; a box whose reading
        // does not fit is read again with the next glyph, at last plainly
        for round in 0..cjk::ROUNDS {
            if pending.is_empty() {
                break;
            }
            if round > 0 {
                let painted = paint_round(&pending, round);
                let again: Vec<Array3<u8>> = pending.iter().map(|&i| crop(painted.view(), &formula_boxes[i])).collect::<Result<_>>()?;
                let read = self.read_crops(&again)?;
                for (&i, r) in pending.iter().zip(read) {
                    results[i] = r;
                }
            }
            pending.retain(|&i| match cjk::substitute_with(&results[i].0, &chinese[i], &cjk::assign(chinese[i].len(), round)) {
                Some(text) => {
                    results[i].0 = text;
                    false
                }
                None => true,
            });
        }
        if !pending.is_empty() {
            let plain: Vec<Array3<u8>> = pending.iter().map(|&i| crop(rgb.view(), &formula_boxes[i])).collect::<Result<_>>()?;
            let read = self.read_crops(&plain)?;
            for (&i, r) in pending.iter().zip(read) {
                results[i] = r;
            }
        }
        let mut formula_blocks = Vec::with_capacity(formula_boxes.len());
        for (f, (text, score)) in formula_boxes.iter().zip(results) {
            // Python `min(formula_box.score, formula_score)` returns the first on ties.
            let score = if score < f.score { score } else { f.score };
            let text = crate::rules::tidy_latex(&text);
            // a lone italic letter read as a bare script (`^ { h }`): the letter
            let text = match (f.kind == FormulaKind::Embedding).then(|| crate::rules::lone_script_argument(&text)).flatten() {
                Some(letter) => letter,
                None => text,
            };
            let mut block = Block::new(&f.kind.label(), f.box_, text, score, "formula_rec");
            block.confidence_flags = latex::latex_quality_flags(&block.text).into_iter().map(String::from).collect();
            formula_blocks.push(block);
        }

        // VisualTeX: every formula compiles; a display box holding its equation number is read again
        // without it, the number as `\tag{..}`
        for block in formula_blocks.iter_mut() {
            block.text = formula_lines::make_compilable(&block.text);
            if block.kind != "isolated" {
                continue;
            }
            let [x1, y1, x2, y2] = layout::box_to_xyxy(&block.bbox);
            let (x1, y1) = (x1.max(0.0) as usize, y1.max(0.0) as usize);
            let (x2, y2) = ((x2.max(0.0) as usize).min(width), (y2.max(0.0) as usize).min(height));
            if x2 <= x1 + 8 || y2 <= y1 + 8 {
                continue;
            }
            let crop = rgb.slice(ndarray::s![y1..y2, x1..x2, ..]).to_owned();
            if equation_numbers::separate_equation_number(normalize_formula_polarity(crop.view()).view()).is_some() {
                let (text, _) = self.read_numbered_formula(&crop)?;
                if equation_numbers::split_equation_number(&text).1.is_some() {
                    block.text = text;
                }
            }
        }
        Ok(formula_blocks)
    }

    /// The formula crops read together (see [`formula_lines::read_formulas`]).
    fn read_crops(&mut self, crops: &[Array3<u8>]) -> Result<Vec<(String, f64)>> {
        let views: Vec<ArrayView3<u8>> = crops.iter().map(|c| c.view()).collect();
        let rec = self.m.formula_rec.as_mut().ok_or_else(|| Error::Model("formula recogniser not loaded".into()))?;
        formula_lines::read_formulas(&views, rec, &latex::severe_latex_quality_flags)
    }
}
