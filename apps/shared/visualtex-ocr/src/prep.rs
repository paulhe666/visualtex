//! VisualTeX: one image-preparation stage before anything reads a capture, and one definition of
//! ink for every step that looks at pixels (Chinese runs, edge fragments, display extension).
//!
//! 1. Polarity: a dark-mode capture is turned light (upstream `normalize_formula_polarity`).
//! 2. Background: uneven light, shade and tinted paper are divided out ([`crate::flatten`],
//!    OCRopus `nlbin` flattening), faint ink stretched to black.
//! 3. Ruled lines: the faint lines of squared or ruled paper (rows or columns light grey across the
//!    whole capture, repeated) are painted with the paper; ink crossing them stays (line removal as
//!    in Leptonica's `pixRemoveLines`).
//!    No deskew: Postl's projection method (Leptonica's `pixFindSkew`) cannot tell a formula held at
//!    2.5 degrees from a straight one with fractions and scripts (score ratios overlap: tilted 1.01 to
//!    1.2, straight up to 1.17), and tilt costs the recogniser little (5 of 672 dirty captures).
//! 4. Ink: a pixel is ink when its grey level is below 200/255 of the paper around it (the
//!    paper level of [`crate::flatten`]'s estimate). On white paper that is grey below 200, the
//!    rule every step used before; on paper that stays tinted or shaded (a highlighter stroke is
//!    not divided out) it follows the paper.

use ndarray::{Array2, Array3, ArrayView3};

use crate::flatten::Paper;

/// Steps 1 to 3 on `rgb` in place.
pub fn prepare(rgb: &mut Array3<u8>) {
    crate::polarity::normalize_formula_polarity_inplace(rgb);
    crate::flatten::flatten_background(rgb);
    remove_ruled_lines(rgb);
}

fn gray(rgb: &Array3<u8>, y: usize, x: usize) -> f64 {
    0.299 * rgb[[y, x, 0]] as f64 + 0.587 * rgb[[y, x, 1]] as f64 + 0.114 * rgb[[y, x, 2]] as f64
}

/// Step 3. A ruled line: a run of at most 3 rows (columns) in which 90 % of the pixels are marked
/// (grey below 245) and most of them faint (grey 140 or more: ink is darker); only when the capture
/// has two such lines or more (ruled or squared paper repeats; a lone full-width stroke is a
/// formula's bar). Returns whether anything was painted.
pub fn remove_ruled_lines(rgb: &mut Array3<u8>) -> bool {
    let (h, w, _) = rgb.dim();
    if h < 8 || w < 8 {
        return false;
    }
    let mean = rgb.iter().map(|&v| v as f64).sum::<f64>() / (h * w * 3) as f64;
    if mean < 128.0 {
        return false;
    }
    let line_rows = |n: usize, len: usize, at: &dyn Fn(usize, usize) -> f64| -> Vec<usize> {
        let mut flags = vec![false; n];
        let mut dark = vec![false; n];
        for i in 0..n {
            let (mut marked, mut faint) = (0usize, 0usize);
            for j in 0..len {
                let g = at(i, j);
                if g < 245.0 {
                    marked += 1;
                    if g >= 140.0 {
                        faint += 1;
                    }
                }
            }
            flags[i] = marked * 10 >= len * 9 && faint * 2 >= marked;
            dark[i] = marked * 10 >= len * 9 && faint * 2 < marked;
        }
        // the light rim beside a dark full-length stroke (a determinant's bar) is not a ruled line
        for i in 0..n {
            if flags[i] && ((i > 0 && dark[i - 1]) || (i + 1 < n && dark[i + 1])) {
                flags[i] = false;
            }
        }
        // runs of at most 3
        let mut out = Vec::new();
        let mut i = 0;
        let mut runs = 0;
        while i < n {
            if flags[i] {
                let s0 = i;
                while i < n && flags[i] {
                    i += 1;
                }
                if i - s0 <= 3 {
                    out.extend(s0..i);
                    runs += 1;
                }
            } else {
                i += 1;
            }
        }
        if runs >= 2 { out } else { Vec::new() }
    };
    let snapshot = rgb.clone();
    let rows = line_rows(h, w, &|y, x| gray(&snapshot, y, x));
    let cols = line_rows(w, h, &|x, y| gray(&snapshot, y, x));
    if rows.is_empty() && cols.is_empty() {
        return false;
    }
    for &y in &rows {
        for x in 0..w {
            if gray(&snapshot, y, x) >= 140.0 {
                for k in 0..3 {
                    rgb[[y, x, k]] = 255;
                }
            }
        }
    }
    for &x in &cols {
        for y in 0..h {
            if gray(&snapshot, y, x) >= 140.0 {
                for k in 0..3 {
                    rgb[[y, x, k]] = 255;
                }
            }
        }
    }
    true
}

/// Step 4: the ink pixels of `rgb` (a dark image is read inverted).
pub fn ink(rgb: ArrayView3<u8>) -> Array2<bool> {
    let (h, w, _) = rgb.dim();
    if h == 0 || w == 0 {
        return Array2::from_elem((h, w), false);
    }
    let mut gray = Array2::from_shape_fn((h, w), |(y, x)| {
        0.299 * rgb[[y, x, 0]] as f64 + 0.587 * rgb[[y, x, 1]] as f64 + 0.114 * rgb[[y, x, 2]] as f64
    });
    let mean = gray.iter().sum::<f64>() / (h * w) as f64;
    if mean < 128.0 {
        gray.mapv_inplace(|v| 255.0 - v);
    }
    let g8 = gray.mapv(|v| v.round().clamp(0.0, 255.0) as u8);
    let paper = Paper::of(h, w, |y, x| g8[[y, x]]);
    Array2::from_shape_fn((h, w), |(y, x)| {
        let p = paper.as_ref().map_or(255.0, |p| p.at(y, x) as f64);
        gray[[y, x]] * 255.0 < 200.0 * p
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn black_on_white_and_white_on_black() {
        let mut img = Array3::<u8>::from_elem((40, 40, 3), 255);
        for y in 18..22 {
            for x in 5..35 {
                for k in 0..3 {
                    img[[y, x, k]] = 0;
                }
            }
        }
        let a = ink(img.view());
        assert!(a[[20, 20]] && !a[[5, 5]]);
        let inv = img.mapv(|v| 255 - v);
        let b = ink(inv.view());
        assert_eq!(a, b);
    }

    #[test]
    fn ink_on_shaded_paper() {
        // paper falling from 255 to 120, ink 60 below the paper around it
        let img = Array3::<u8>::from_shape_fn((40, 120, 3), |(y, x, _)| {
            let paper = 255.0 - 135.0 * x as f64 / 119.0;
            (if (18..22).contains(&y) { paper - 60.0 } else { paper }) as u8
        });
        let a = ink(img.view());
        assert!(a[[20, 100]], "ink in the shade");
        assert!(!a[[5, 100]], "shaded paper is not ink");
    }
}
