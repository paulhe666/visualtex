//! Polarity normalisation: upstream `image.normalize_formula_polarity` (spec section 2.3).
//!
//! Inverts light ink on a mostly uniform dark background (`255 - rgb`) and leaves everything else
//! alone. The numeric steps follow numpy 2 semantics exactly, because the decision is a set of
//! threshold tests and a last-bit difference could flip it:
//! - `gray = rgb.astype(float32).mean(axis=2)`: the three channels are summed in float32 (exact,
//!   the values are small integers) and divided by 3 in float32.
//! - `np.median` of float32 data returns float32; for an even count it is `(a + b) / 2` with the
//!   addition rounded to float32.
//! - `gray - background` uses the float32 dtype of the array (NEP 50 treats the Python float as a
//!   weak scalar), and so does the comparison `gray >= background + 60`: the Python sum is formed
//!   in float64 and then rounded to float32 for the comparison.
//! - `np.mean(bool_mask)` is `count / n` in float64.

use ndarray::{Array3, ArrayView3};

/// Result of the polarity decision. Upstream returns the input object itself when nothing changes,
/// and later code relies only on the pixel values, so callers can keep their array on `Unchanged`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Polarity {
    Unchanged,
    Inverted,
}

/// Decide whether upstream would invert this RGB (or any 3-channel) uint8 image.
pub fn formula_polarity(rgb: ArrayView3<u8>) -> Polarity {
    let (h, w, c) = rgb.dim();
    let n = h * w;
    if n * c == 0 {
        return Polarity::Unchanged;
    }
    let rgb = rgb.as_standard_layout();
    let data = rgb.as_slice().expect("standard layout");

    // Fast exit (commit 8bd6c51): cv2.inRange(rgb, (100,100,100), (255,255,255)) counts pixels whose
    // every channel is >= 100; a strict majority proves the median mean is >= 100 as well.
    // inRange takes its bounds per channel, so this assumes three channels like upstream does.
    let bright = data.chunks_exact(c).filter(|p| p.iter().all(|&v| v >= 100)).count();
    if bright * 2 > n {
        return Polarity::Unchanged;
    }

    let gray: Vec<f32> = data
        .chunks_exact(c)
        .map(|p| {
            // numpy reduces a 3-element axis left to right in float32.
            let mut s = 0.0f32;
            for &v in p {
                s += v as f32;
            }
            s / c as f32
        })
        .collect();
    let background = median_f32(&gray) as f64;
    if background >= 100.0 {
        return Polarity::Unchanged;
    }
    let bg32 = background as f32;
    let fg_threshold = (background + 60.0) as f32;
    let mut bg_count = 0usize;
    let mut fg_count = 0usize;
    for &g in &gray {
        if (g - bg32).abs() <= 20.0 {
            bg_count += 1;
        }
        if g >= fg_threshold {
            fg_count += 1;
        }
    }
    let background_fraction = bg_count as f64 / n as f64;
    let foreground_fraction = fg_count as f64 / n as f64;
    if background_fraction >= 0.65 && (0.003..=0.30).contains(&foreground_fraction) {
        Polarity::Inverted
    } else {
        Polarity::Unchanged
    }
}

/// Upstream `normalize_formula_polarity`, returning a new array (a copy when unchanged).
pub fn normalize_formula_polarity(rgb: ArrayView3<u8>) -> Array3<u8> {
    match formula_polarity(rgb) {
        Polarity::Unchanged => rgb.to_owned(),
        Polarity::Inverted => rgb.mapv(|v| 255 - v),
    }
}

/// In-place variant that avoids the copy when the image is unchanged.
pub fn normalize_formula_polarity_inplace(rgb: &mut Array3<u8>) -> Polarity {
    let p = formula_polarity(rgb.view());
    if p == Polarity::Inverted {
        rgb.mapv_inplace(|v| 255 - v);
    }
    p
}

/// numpy `median` for float32 data (no NaNs): the middle element, or the float32 mean of the two
/// middle elements for an even count.
pub fn median_f32(values: &[f32]) -> f32 {
    let n = values.len();
    assert!(n > 0, "median of an empty array");
    let mut v = values.to_vec();
    let cmp = |a: &f32, b: &f32| a.partial_cmp(b).expect("no NaN");
    let k = n / 2;
    let (_, &mut upper, _) = v.select_nth_unstable_by(k, cmp);
    if n % 2 == 1 {
        return upper;
    }
    // The lower middle is the largest element of the left partition.
    let lower = v[..k].iter().copied().fold(f32::NEG_INFINITY, f32::max);
    (lower + upper) / 2.0
}
