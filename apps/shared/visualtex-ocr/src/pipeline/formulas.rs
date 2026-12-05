//! Stage 5: the formula boxes of a page read in one batch: a display box holding its equation number has the
//! number cut off and read first and is read without it, the number as `\tag{..}`; Chinese runs painted as
//! placeholders and put back as `\text{}` (a box whose reading does not fit is read again with the next shape, at
//! last plainly), each reading tidied, a lone script made its letter, every reading made compilable.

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
    pub(super) fn read_formula_boxes(&mut self, rgb: &Array3<u8>, boxes: &[FormulaBox]) -> Result<Vec<Block>> {
        let (height, width, _) = rgb.dim();
        // a display box holding its equation number (upstream 0.3.5's cut): the numbers are read first, together;
        // a box whose number reads as one is read without it (narrowed to its formula), the number kept for `\tag`
        let mut formula_boxes: Vec<FormulaBox> = boxes.to_vec();
        let mut numbers: Vec<Option<String>> = vec![None; boxes.len()];
        let mut labels: Vec<(usize, usize, Array3<u8>)> = Vec::new();
        for (i, f) in boxes.iter().enumerate() {
            if f.kind != FormulaKind::Isolated {
                continue;
            }
            let [x1, y1, x2, y2] = layout::box_to_xyxy(&f.box_);
            let (x1, y1) = (x1.max(0.0) as usize, y1.max(0.0) as usize);
            let (x2, y2) = ((x2.max(0.0) as usize).min(width), (y2.max(0.0) as usize).min(height));
            if x2 <= x1 + 8 || y2 <= y1 + 8 {
                continue;
            }
            let crop = rgb.slice(ndarray::s![y1..y2, x1..x2, ..]);
            if let Some((body_width, label)) = equation_numbers::separate_equation_number(normalize_formula_polarity(crop).view()) {
                labels.push((i, x1 + body_width, label));
            }
        }
        let read = self.read_equation_numbers(&labels.iter().map(|(_, _, l)| l.view()).collect::<Vec<_>>())?;
        for ((i, body_right, _), number) in labels.iter().zip(read) {
            if let Some(number) = number {
                let [x1, y1, _, y2] = formula_boxes[*i].xyxy();
                formula_boxes[*i].box_ = layout::xyxy_to_box(x1, y1, *body_right as f64, y2);
                numbers[*i] = Some(number);
            }
        }
        let formula_boxes = &formula_boxes[..];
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
        // each block keeps its whole box (with the number)
        for (f, (text, score)) in boxes.iter().zip(results) {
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

        // VisualTeX: every formula compiles; a display read without its number gets it as `\tag{..}`
        for (block, number) in formula_blocks.iter_mut().zip(numbers) {
            block.text = formula_lines::make_compilable(&block.text);
            if let Some(number) = number.filter(|_| !block.text.trim().is_empty()) {
                block.text = equation_numbers::with_equation_number(&block.text, &number);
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
