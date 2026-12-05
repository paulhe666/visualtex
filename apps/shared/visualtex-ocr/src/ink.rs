//! Foreground (ink) masks and projection bands: upstream 0.3.5 `ink.py` (commit 52185f8).
//!
//! The mask finds ink against the local background when the page is not plain (a dark corner, a
//! frame, a gradient: grey closing with a rectangle about a fifth of the image), otherwise against
//! one threshold below the paper colour. Components touching the perimeter but not the interior are
//! dropped when three corners are dark (rotation wedges), and a thin border is always cleared.

use std::collections::VecDeque;

use ndarray::{Array2, ArrayView3};

/// Upstream `ink_mask(rgb)`: `true` where a pixel is ink.
pub fn ink_mask(rgb: ArrayView3<u8>) -> Array2<bool> {
    let (h, w, _) = rgb.dim();
    if h == 0 || w == 0 {
        return Array2::from_elem((h, w), false);
    }
    let gray = Array2::from_shape_fn((h, w), |(y, x)| {
        0.299f32 * rgb[[y, x, 0]] as f32 + 0.587f32 * rgb[[y, x, 1]] as f32 + 0.114f32 * rgb[[y, x, 2]] as f32
    });
    let all: Vec<f32> = gray.iter().copied().collect();
    let samples: Vec<f32> = (0..h).step_by(3).flat_map(|y| (0..w).step_by(3).map(move |x| (y, x))).map(|(y, x)| gray[[y, x]]).collect();
    let background = percentile(&all, 95.0);
    let mut mask = if percentile(&samples, 45.0) < background - 22.0 {
        // a dark corner or region: compare with the neighbouring background, not one threshold
        let side = 9.max(33.min((h.min(w) / 5) | 1));
        let local = close_rect(&gray, side);
        Array2::from_shape_fn((h, w), |(y, x)| {
            let l = local[[y, x]];
            l - gray[[y, x]] > 10f32.max(l * (28.0 / 255.0))
        })
    } else {
        let threshold = (background - 28.0).max(80.0).min(245.0) as f32;
        gray.mapv(|g| g < threshold)
    };
    let cs = 4.max(h.min(w) / 30);
    let corner = |ys: std::ops::Range<usize>, xs: std::ops::Range<usize>| -> f64 {
        let (mut n, mut k) = (0usize, 0usize);
        for y in ys {
            for x in xs.clone() {
                n += mask[[y, x]] as usize;
                k += 1;
            }
        }
        if k == 0 { 0.0 } else { n as f64 / k as f64 }
    };
    let (ch, cw) = (cs.min(h), cs.min(w));
    let dark = [corner(0..ch, 0..cw), corner(0..ch, w - cw..w), corner(h - ch..h, 0..cw), corner(h - ch..h, w - cw..w)]
        .iter()
        .filter(|&&m| m >= 0.25)
        .count();
    if dark >= 3 {
        exclude_perimeter_components(&mut mask);
    }
    let border = 1.max(h.min(w) / 80);
    for y in 0..h {
        for x in 0..w {
            if y < border || y + border >= h || x < border || x + border >= w {
                mask[[y, x]] = false;
            }
        }
    }
    mask
}

/// numpy `percentile(values, q)`, linear method (in float64; the masks only compare against it).
pub fn percentile(values: &[f32], q: f64) -> f64 {
    let mut v: Vec<f32> = values.to_vec();
    v.sort_by(|a, b| a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal));
    let n = v.len();
    if n == 0 {
        return 0.0;
    }
    let idx = (n - 1) as f64 * q / 100.0;
    let lo = idx.floor() as usize;
    let hi = (lo + 1).min(n - 1);
    let t = idx - lo as f64;
    v[lo] as f64 + (v[hi] as f64 - v[lo] as f64) * t
}

/// cv2 `morphologyEx(MORPH_CLOSE)` with a `side` x `side` rectangle: dilate (max) then erode (min),
/// each over the window part inside the image.
fn close_rect(gray: &Array2<f32>, side: usize) -> Array2<f32> {
    let r = side / 2;
    let dil = filter_rect(gray, r, f32::max, f32::NEG_INFINITY);
    filter_rect(&dil, r, f32::min, f32::INFINITY)
}

fn filter_rect(a: &Array2<f32>, r: usize, f: fn(f32, f32) -> f32, init: f32) -> Array2<f32> {
    let (h, w) = a.dim();
    let mut rows = Array2::from_elem((h, w), init);
    for y in 0..h {
        for x in 0..w {
            let mut v = init;
            for xx in x.saturating_sub(r)..(x + r + 1).min(w) {
                v = f(v, a[[y, xx]]);
            }
            rows[[y, x]] = v;
        }
    }
    let mut out = Array2::from_elem((h, w), init);
    for y in 0..h {
        for x in 0..w {
            let mut v = init;
            for yy in y.saturating_sub(r)..(y + r + 1).min(h) {
                v = f(v, rows[[yy, x]]);
            }
            out[[y, x]] = v;
        }
    }
    out
}

/// Upstream `_exclude_perimeter_components`: drop 8-connected components that touch the image edge
/// but do not reach the interior (the middle three fifths in each direction).
fn exclude_perimeter_components(mask: &mut Array2<bool>) {
    let (h, w) = mask.dim();
    let (labels, _) = label8(mask);
    let (ey, ex) = (1.max(h / 5), 1.max(w / 5));
    let mut edge = std::collections::HashSet::new();
    for x in 0..w {
        edge.insert(labels[[0, x]]);
        edge.insert(labels[[h - 1, x]]);
    }
    for y in 0..h {
        edge.insert(labels[[y, 0]]);
        edge.insert(labels[[y, w - 1]]);
    }
    let mut interior = std::collections::HashSet::new();
    for y in ey..h.saturating_sub(ey) {
        for x in ex..w.saturating_sub(ex) {
            interior.insert(labels[[y, x]]);
        }
    }
    for y in 0..h {
        for x in 0..w {
            let l = labels[[y, x]];
            if l != 0 && edge.contains(&l) && !interior.contains(&l) {
                mask[[y, x]] = false;
            }
        }
    }
}

/// 8-connected component labels (0 = background) and the number of components.
pub fn label8(mask: &Array2<bool>) -> (Array2<u32>, u32) {
    let (h, w) = mask.dim();
    let mut labels = Array2::<u32>::zeros((h, w));
    let mut next = 0u32;
    let mut queue = VecDeque::new();
    for y in 0..h {
        for x in 0..w {
            if !mask[[y, x]] || labels[[y, x]] != 0 {
                continue;
            }
            next += 1;
            labels[[y, x]] = next;
            queue.push_back((y, x));
            while let Some((cy, cx)) = queue.pop_front() {
                for dy in -1i64..=1 {
                    for dx in -1i64..=1 {
                        let (ny, nx) = (cy as i64 + dy, cx as i64 + dx);
                        if ny < 0 || nx < 0 || ny >= h as i64 || nx >= w as i64 {
                            continue;
                        }
                        let (ny, nx) = (ny as usize, nx as usize);
                        if mask[[ny, nx]] && labels[[ny, nx]] == 0 {
                            labels[[ny, nx]] = next;
                            queue.push_back((ny, nx));
                        }
                    }
                }
            }
        }
    }
    (labels, next)
}

/// Upstream `row_bands`: runs of `true` as inclusive (start, end) pairs.
pub fn row_bands(has_ink: &[bool]) -> Vec<(usize, usize)> {
    let mut bands = Vec::new();
    let mut start = None;
    for (i, &v) in has_ink.iter().enumerate() {
        match (v, start) {
            (true, None) => start = Some(i),
            (false, Some(s)) => {
                bands.push((s, i - 1));
                start = None;
            }
            _ => {}
        }
    }
    if let Some(s) = start {
        bands.push((s, has_ink.len() - 1));
    }
    bands
}
