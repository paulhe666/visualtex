//! Chinese runs inside a formula (see [`crate::cjk`]): the text detector's boxes, a cheap test that
//! any of them reads as Chinese, then the runs found from the boxes and single glyph-size pieces.

use ndarray::ArrayView3;

use super::Ocr;
use crate::formula_det::FormulaBox;
use crate::image_io;
use crate::layout;
use crate::text_det::points_to_box;
use crate::{cjk, Error, Result};

impl Ocr<'_> {
    /// VisualTeX: Chinese runs in `rgb` (see [`cjk`]), from the text detector's boxes and glyph-size
    /// candidates.
    pub(super) fn chinese_regions(&mut self, rgb: ArrayView3<u8>) -> Result<Vec<cjk::Region>> {
        let (h, w, _) = rgb.dim();
        let bgr = image_io::rgb_to_bgr(rgb);
        let det = self.detect_text_small_aware(&bgr)?;
        let boxes: Vec<(usize, usize, usize, usize)> = det
            .iter()
            .map(|b| {
                let [x1, y1, x2, y2] = layout::box_to_xyxy(&points_to_box(&b.points));
                (x1.floor().max(0.0) as usize, y1.floor().max(0.0) as usize, (x2.ceil().max(0.0) as usize).min(w), (y2.ceil().max(0.0) as usize).min(h))
            })
            .collect();
        // a cheap test first: the detector's boxes read whole; no Chinese in them, no Chinese pass
        let rec = self.m.text_rec.as_mut().ok_or_else(|| Error::Model("text recogniser not loaded".into()))?;
        if !cjk::any_chinese(rgb, &boxes, rec)? {
            return Ok(Vec::new());
        }
        // single glyph-size pieces (see [`cjk::glyph_candidates`]): a lone Chinese character in a script
        // gets no text box of its own
        let single = cjk::glyph_candidates(rgb);
        cjk::find_regions(rgb, &boxes, &single, rec)
    }

    /// VisualTeX: the Chinese runs inside a formula box, in page pixels.
    pub(super) fn chinese_regions_in_box(&mut self, rgb: ArrayView3<u8>, f: &FormulaBox) -> Result<Vec<cjk::Region>> {
        let (h, w, _) = rgb.dim();
        let [x1, y1, x2, y2] = f.xyxy();
        let (x1, y1) = (x1.floor().max(0.0) as usize, y1.floor().max(0.0) as usize);
        let (x2, y2) = ((x2.ceil().max(0.0) as usize).min(w), (y2.ceil().max(0.0) as usize).min(h));
        if x2 < x1 + 4 || y2 < y1 + 4 {
            return Ok(Vec::new());
        }
        let crop = rgb.slice(ndarray::s![y1..y2, x1..x2, ..]).to_owned();
        Ok(self
            .chinese_regions(crop.view())?
            .into_iter()
            .map(|mut r| {
                r.x1 += x1;
                r.x2 += x1;
                r.y1 += y1;
                r.y2 += y1;
                r
            })
            .collect())
    }
}
