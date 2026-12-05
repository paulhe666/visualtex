//! VisualTeX: uneven light and coloured paper flattened out of a capture before anything reads it
//! (OCRopus `nlbin`'s flattening, Leptonica's background normalisation): the paper's own colour is
//! estimated per channel around each place as the 80th percentile of a 48 px window (16 px blocks
//! and their neighbours; ink is the darker minority), interpolated between block centres,
//! and every pixel is divided by it. A capture on white paper comes out unchanged; a shaded corner,
//! a gradient, a highlighter stroke or cream paper come out white with the ink as it was. Only for
//! light paper (a dark-mode capture is turned light first by the polarity step).

use ndarray::Array3;

const BLOCK: usize = 16;
const WIDEN: usize = 1;
/// The largest step of the paper between neighbouring blocks that still counts as light and shade.
const MAX_STEP: i32 = 30;
/// Ink this light or lighter (the darkest 1 %) is stretched down to black.
const STRETCH_FROM: usize = 40;

/// The paper's level around each place of one channel: per 16 px block, the 80th percentile of
/// the block and its neighbours (ink is the darker minority of a 48 px window), read between block
/// centres bilinearly.
pub(crate) struct Paper {
    bh: usize,
    bw: usize,
    pub(crate) blocks: Vec<u8>,
}

impl Paper {
    /// `None` for an image smaller than two blocks (its paper is taken as white).
    pub(crate) fn of(h: usize, w: usize, value: impl Fn(usize, usize) -> u8) -> Option<Paper> {
        if h < 2 * BLOCK || w < 2 * BLOCK {
            return None;
        }
        let (bh, bw) = (h.div_ceil(BLOCK), w.div_ceil(BLOCK));
        let mut hist = vec![[0u32; 256]; bh * bw];
        for y in 0..h {
            for x in 0..w {
                hist[(y / BLOCK) * bw + x / BLOCK][value(y, x) as usize] += 1;
            }
        }
        let mut blocks = vec![0u8; bh * bw];
        for by in 0..bh {
            for bx in 0..bw {
                let mut sum = [0u32; 256];
                for yy in by.saturating_sub(WIDEN)..(by + WIDEN + 1).min(bh) {
                    for xx in bx.saturating_sub(WIDEN)..(bx + WIDEN + 1).min(bw) {
                        for (s, &c) in sum.iter_mut().zip(hist[yy * bw + xx].iter()) {
                            *s += c;
                        }
                    }
                }
                let total: u32 = sum.iter().sum();
                let (mut acc, mut v) = (0u32, 255usize);
                for (i, &c) in sum.iter().enumerate() {
                    acc += c;
                    if acc as f64 >= 0.8 * total as f64 {
                        v = i;
                        break;
                    }
                }
                blocks[by * bw + bx] = v as u8;
            }
        }
        Some(Paper { bh, bw, blocks })
    }

    pub(crate) fn white(&self) -> bool {
        self.blocks.iter().all(|&v| v == 255)
    }

    /// The paper level at pixel (y, x).
    pub(crate) fn at(&self, y: usize, x: usize) -> f32 {
        let b = |by: usize, bx: usize| self.blocks[by.min(self.bh - 1) * self.bw + bx.min(self.bw - 1)] as f32;
        let fy = ((y as f32 + 0.5) / BLOCK as f32 - 0.5).max(0.0);
        let (y0, ty) = (fy.floor() as usize, fy.fract());
        let fx = ((x as f32 + 0.5) / BLOCK as f32 - 0.5).max(0.0);
        let (x0, tx) = (fx.floor() as usize, fx.fract());
        (b(y0, x0) * (1.0 - tx) + b(y0, x0 + 1) * tx) * (1.0 - ty) + (b(y0 + 1, x0) * (1.0 - tx) + b(y0 + 1, x0 + 1) * tx) * ty
    }

    /// Whether the paper changes smoothly (light and shade): no step between neighbouring blocks
    /// above [`MAX_STEP`].
    fn smooth(&self) -> bool {
        let (bh, bw) = (self.bh, self.bw);
        (0..bh).all(|by| {
            (0..bw).all(|bx| {
                let v = self.blocks[by * bw + bx] as i32;
                let right = if bx + 1 < bw { (v - self.blocks[by * bw + bx + 1] as i32).abs() } else { 0 };
                let down = if by + 1 < bh { (v - self.blocks[(by + 1) * bw + bx] as i32).abs() } else { 0 };
                right.max(down) <= MAX_STEP
            })
        })
    }
}

/// Flattens `rgb` in place; returns whether any pixel changed.
pub fn flatten_background(rgb: &mut Array3<u8>) -> bool {
    let (h, w, _) = rgb.dim();
    let mean = rgb.iter().map(|&v| v as f64).sum::<f64>() / (h * w * 3).max(1) as f64;
    if mean < 128.0 {
        return false;
    }
    let mut changed = false;
    let mut maps = Vec::with_capacity(3);
    for k in 0..3 {
        let Some(p) = Paper::of(h, w, |y, x| rgb[[y, x, k]]) else { return false };
        maps.push(p);
    }
    // Paper changes smoothly under light and shade; a sharp step between neighbouring blocks is
    // a coloured area with edges (a highlighter stroke, a picture), which division would leave
    // as a halo: then nothing is flattened (the ink is still found against the paper around it,
    // see [`crate::prep::ink`]).
    if !maps.iter().all(Paper::smooth) {
        return false;
    }
    for (k, paper) in maps.iter().enumerate() {
        if paper.white() {
            continue;
        }
        for y in 0..h {
            for x in 0..w {
                let bg = paper.at(y, x);
                if bg >= 254.5 {
                    continue;
                }
                let v = rgb[[y, x, k]] as f32;
                let out = (v * 255.0 / bg.max(1.0)).round().min(255.0) as u8;
                if out != rgb[[y, x, k]] {
                    rgb[[y, x, k]] = out;
                    changed = true;
                }
            }
        }
    }
    // faint ink (grey on grey paper keeps its contrast through the division, but stays grey):
    // the darkest 1 % of the pixels is taken down to black
    if changed {
        let mut hist = [0usize; 256];
        for y in 0..h {
            for x in 0..w {
                let g = (0.299 * rgb[[y, x, 0]] as f32 + 0.587 * rgb[[y, x, 1]] as f32 + 0.114 * rgb[[y, x, 2]] as f32) as usize;
                hist[g.min(255)] += 1;
            }
        }
        let (mut acc, mut lo) = (0usize, 0usize);
        for (i, &c) in hist.iter().enumerate() {
            acc += c;
            if acc * 100 >= h * w {
                lo = i;
                break;
            }
        }
        if (STRETCH_FROM..200).contains(&lo) {
            let lo = lo as f32;
            rgb.mapv_inplace(|v| (((v as f32 - lo) * 255.0 / (255.0 - lo)).max(0.0)).round() as u8);
        }
    }
    changed
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn white_paper_is_left_alone() {
        let mut img = Array3::<u8>::from_elem((64, 64, 3), 255);
        for x in 10..50 {
            img[[30, x, 0]] = 0;
            img[[30, x, 1]] = 0;
            img[[30, x, 2]] = 0;
        }
        let before = img.clone();
        assert!(!flatten_background(&mut img));
        assert_eq!(img, before);
    }

    #[test]
    fn a_gradient_becomes_white_and_ink_stays_dark() {
        let mut img = Array3::<u8>::from_shape_fn((64, 128, 3), |(_, x, _)| (255.0 - 0.6 * x as f32) as u8);
        for x in 100..120 {
            for k in 0..3 {
                img[[32, x, k]] = 20;
            }
        }
        assert!(flatten_background(&mut img));
        assert!(img[[10, 110, 0]] >= 235, "paper {}", img[[10, 110, 0]]);
        assert!(img[[32, 110, 0]] <= 40, "ink {}", img[[32, 110, 0]]);
    }
}
