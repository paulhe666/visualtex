//! Stage 6: the text lines of a page, detected on the page and read on the page with the formulas
//! painted white (upstream `_mixed_text_ocr`), small pages detected enlarged.

use ndarray::{Array3, ArrayView3};

use super::Ocr;
use crate::image_io;
use crate::latex::pystr;
use crate::layout::{self, Block, Box4, InformativeParams};
use crate::text_det::{self, points_to_box};
use crate::text_rec;
use crate::Result;

impl Ocr<'_> {
    /// VisualTeX: text detection on a small page (longest side under 960 px, which the detector
    /// never scales) runs on the page enlarged to 960 px (at most 2x, when that is at least 1.25x),
    /// the boxes scaled back. At screen resolution (100 % scaling) neighbouring lines otherwise
    /// merge into one detected region and the second line's text is lost.
    pub(super) fn detect_text_small_aware(&mut self, bgr: &Array3<u8>) -> Result<Vec<text_det::TextBox>> {
        let (h, w, _) = bgr.dim();
        let longest = h.max(w);
        let scale = if longest > 0 { (960.0 / longest as f64).min(2.0) } else { 1.0 };
        if scale < 1.25 {
            return self.m.text_det.as_mut().unwrap().detect(bgr);
        }
        let (sw, sh) = ((w as f64 * scale).round() as usize, (h as f64 * scale).round() as usize);
        let big = crate::resize::cv_resize_linear(bgr.view(), sw, sh)?;
        let mut boxes = self.m.text_det.as_mut().unwrap().detect(&big)?;
        let (fx, fy) = (w as f32 / sw as f32, h as f32 / sh as f32);
        for b in &mut boxes {
            for p in &mut b.points {
                p[0] = (p[0] * fx).clamp(0.0, (w - 1) as f32);
                p[1] = (p[1] * fy).clamp(0.0, (h - 1) as f32);
            }
        }
        Ok(boxes)
    }

    /// `_mixed_text_ocr`: text lines detected on the unmasked page, split around the formula
    /// boxes, recognised from the page with the formulas painted white.
    pub(super) fn mixed_text_ocr(&mut self, rgb: ArrayView3<u8>, formula_boxes: &[Box4]) -> Result<Vec<Block>> {
        let (height, width, _) = rgb.dim();
        let bgr = image_io::rgb_to_bgr(rgb);
        let masked = layout::mask_boxes(rgb, formula_boxes, layout::formula_mask_margin(width, height));
        let masked_bgr = image_io::rgb_to_bgr(masked.view());

        let detected = self.detect_text_small_aware(&bgr)?;
        let mut segments: Vec<Box4> = Vec::new();
        for det in &detected {
            let text_box = points_to_box(&det.points);
            if !layout::is_informative_box(bgr.view(), &text_box, &InformativeParams::TEXT) {
                continue;
            }
            segments.extend(
                layout::split_text_box_around_formulas(&text_box, formula_boxes)
                    .into_iter()
                    .filter(|p| layout::is_informative_box(masked_bgr.view(), p, &InformativeParams::TEXT)),
            );
        }
        if segments.is_empty() {
            return Ok(Vec::new());
        }
        let crops: Vec<Array3<u8>> = segments.iter().map(|seg| text_rec::crop_text_box(masked_bgr.view(), seg)).collect::<Result<_>>()?;
        let results = self.m.text_rec.as_mut().unwrap().recognize(&crops)?;
        let min_score = self.min_text_score;
        Ok(segments
            .iter()
            .zip(results)
            .filter_map(|(seg, (text, score))| {
                let cleaned = pystr::strip(&text);
                // Upstream skips `score < min_text_score` (so a NaN score would be kept).
                (!cleaned.is_empty() && !(score < min_score)).then(|| Block::new("text", *seg, cleaned, score, "text_rec"))
            })
            .collect())
    }
}
