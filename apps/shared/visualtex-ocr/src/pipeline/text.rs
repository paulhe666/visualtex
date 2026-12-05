//! Stage 6: the text lines of a page, detected on the page and read on the page with the formulas
//! painted white (upstream `_mixed_text_ocr`), small pages detected enlarged; a piece between formulas that
//! reads alone as one character is read in its line.

use ndarray::{Array3, ArrayView3};

use super::Ocr;
use crate::image_io;
use crate::latex::pystr;
use crate::layout::{self, Block, Box4, InformativeParams};
use crate::text_det::{self, points_to_box};
use crate::text_rec::{self, RecChar};
use crate::Result;

/// The text readings of one page, kept between the two text passes of a reading (the page is the same, only the
/// formula boxes may change): the detected lines, and every piece's and line's reading with the crop it was read
/// from, so a piece whose crop did not change is not read again.
#[derive(Default)]
pub(crate) struct TextCache {
    detected: Option<Vec<text_det::TextBox>>,
    pieces: Vec<(Box4, Array3<u8>, String, f64)>,
    lines: Vec<(Box4, Array3<u8>, Vec<RecChar>)>,
}

impl TextCache {
    /// The page's text lines, once detected.
    pub(super) fn detected(&self) -> Option<&[text_det::TextBox]> {
        self.detected.as_deref()
    }

    fn piece(&self, b: &Box4, crop: &Array3<u8>) -> Option<(String, f64)> {
        self.pieces.iter().find(|(k, c, _, _)| layout::box_to_xyxy(k) == layout::box_to_xyxy(b) && c == crop).map(|(_, _, t, s)| (t.clone(), *s))
    }

    fn line(&self, b: &Box4, crop: &Array3<u8>) -> Option<Vec<RecChar>> {
        self.lines.iter().find(|(k, c, _)| layout::box_to_xyxy(k) == layout::box_to_xyxy(b) && c == crop).map(|(_, _, r)| r.clone())
    }
}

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
    /// boxes, recognised from the page with the formulas painted white. VisualTeX: a short piece between formulas
    /// (no wider than the line is high) that reads alone as one character or nothing (、 between two formulas, 。
    /// after one: `,`, `o`, or dropped as too small) takes its text from its line read whole, where the mark has
    /// the line around it, when that reading passes the score a piece needs. Every other piece is read as
    /// upstream reads it (a whole line read with the formulas white loses characters of longer text).
    pub(super) fn mixed_text_ocr(&mut self, rgb: ArrayView3<u8>, formula_boxes: &[Box4]) -> Result<Vec<Block>> {
        let (height, width, _) = rgb.dim();
        let bgr = image_io::rgb_to_bgr(rgb);
        let masked = layout::mask_boxes(rgb, formula_boxes, layout::formula_mask_margin(width, height));
        let masked_bgr = image_io::rgb_to_bgr(masked.view());

        // the page does not change between the two passes: its lines are detected once
        let detected = match self.text.detected.clone() {
            Some(detected) => detected,
            None => {
                let detected = self.detect_text_small_aware(&bgr)?;
                self.text.detected = Some(detected.clone());
                detected
            }
        };
        let mut segments: Vec<Box4> = Vec::new();
        // lines crossed by formulas with their one-character pieces
        let mut lone: Vec<(Box4, Vec<Box4>)> = Vec::new();
        for det in &detected {
            let text_box = points_to_box(&det.points);
            if !layout::is_informative_box(bgr.view(), &text_box, &InformativeParams::TEXT) {
                continue;
            }
            let pieces = layout::split_text_box_around_formulas(&text_box, formula_boxes);
            let crossed = !(pieces.len() == 1 && layout::box_to_xyxy(&pieces[0]) == layout::box_to_xyxy(&text_box));
            let [_, top, _, bottom] = layout::box_to_xyxy(&text_box);
            let small: Vec<Box4> = pieces
                .iter()
                .filter(|p| {
                    let [left, _, right, _] = layout::box_to_xyxy(p);
                    right - left <= bottom - top
                })
                .copied()
                .collect();
            if crossed && !small.is_empty() {
                lone.push((text_box, small));
            }
            segments.extend(pieces.into_iter().filter(|p| layout::is_informative_box(masked_bgr.view(), p, &InformativeParams::TEXT)));
        }
        let crops: Vec<Array3<u8>> = segments.iter().map(|seg| text_rec::crop_text_box(masked_bgr.view(), seg)).collect::<Result<_>>()?;
        // a piece read in the first pass from the same crop keeps that reading; the others are read together
        let known: Vec<Option<(String, f64)>> = segments.iter().zip(&crops).map(|(seg, crop)| self.text.piece(seg, crop)).collect();
        let missing: Vec<Array3<u8>> = crops.iter().zip(&known).filter(|(_, k)| k.is_none()).map(|(c, _)| c.clone()).collect();
        let mut read = self.m.text_rec.as_mut().unwrap().recognize(&missing)?.into_iter();
        let mut results: Vec<(Box4, String, f64)> = Vec::with_capacity(segments.len());
        for ((seg, crop), known) in segments.iter().zip(&crops).zip(known) {
            let (text, score) = match known {
                Some(reading) => reading,
                None => {
                    let reading = read.next().expect("one reading per missing piece");
                    self.text.pieces.push((*seg, crop.clone(), reading.0.clone(), reading.1));
                    reading
                }
            };
            results.push((*seg, text, score));
        }
        let min_score = self.min_text_score;
        if !lone.is_empty() {
            let crops: Vec<Array3<u8>> = lone.iter().map(|(line, _)| text_rec::crop_text_box(masked_bgr.view(), line)).collect::<Result<_>>()?;
            let known: Vec<Option<Vec<RecChar>>> = lone.iter().zip(&crops).map(|((line, _), crop)| self.text.line(line, crop)).collect();
            let missing: Vec<Array3<u8>> = crops.iter().zip(&known).filter(|(_, k)| k.is_none()).map(|(c, _)| c.clone()).collect();
            let mut fresh = self.m.text_rec.as_mut().unwrap().recognize_chars(&missing)?.into_iter();
            let mut read = Vec::with_capacity(lone.len());
            for (((line, _), crop), known) in lone.iter().zip(&crops).zip(known) {
                read.push(match known {
                    Some(chars) => chars,
                    None => {
                        let chars = fresh.next().expect("one reading per missing line");
                        self.text.lines.push((*line, crop.clone(), chars.clone()));
                        chars
                    }
                });
            }
            for (((line, small), chars), crop) in lone.iter().zip(read).zip(&crops) {
                let [x1, _, x2, _] = layout::box_to_xyxy(line);
                let scale = (x2 - x1) / crop.dim().1.max(1) as f64;
                for piece in small {
                    // only a piece read alone as one character or nothing lacks its context
                    let own = results.iter().find(|r| layout::box_to_xyxy(&r.0) == layout::box_to_xyxy(piece));
                    if own.is_some_and(|r| pystr::strip(&r.1).chars().count() > 1) {
                        continue;
                    }
                    let [p1, _, p2, _] = layout::box_to_xyxy(piece);
                    let inside: Vec<&RecChar> = chars.iter().filter(|c| (p1..p2).contains(&(x1 + c.x * scale))).collect();
                    if inside.iter().all(|c| c.text.trim().is_empty()) {
                        continue;
                    }
                    let text: String = inside.iter().map(|c| c.text.as_str()).collect();
                    let score = text_rec::ctc_score(&inside.iter().map(|c| c.conf).collect::<Vec<_>>());
                    // the line's reading replaces the piece's only when it passes the same score
                    if score < min_score {
                        continue;
                    }
                    match results.iter_mut().find(|r| layout::box_to_xyxy(&r.0) == layout::box_to_xyxy(piece)) {
                        Some(r) => (r.1, r.2) = (text, score),
                        None => results.push((*piece, text, score)),
                    }
                }
            }
        }
        Ok(results
            .into_iter()
            .filter_map(|(seg, text, score)| {
                let cleaned = pystr::strip(&text);
                // Upstream skips `score < min_text_score` (so a NaN score would be kept).
                (!cleaned.is_empty() && !(score < min_score)).then(|| Block::new("text", seg, cleaned, score, "text_rec"))
            })
            .collect())
    }
}
