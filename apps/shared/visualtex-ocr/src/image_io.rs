//! Image loading: any file the `image` crate decodes (PNG, JPEG, BMP, TIFF, WebP, GIF; the first
//! frame), as H x W x 3 RGB. A transparent image is put on a background first (upstream
//! `to_ocr_rgb`): its opaque edge colour when one colour holds most of the edge, otherwise black or
//! white, whichever contrasts with the visible pixels. No EXIF orientation, no colour management.

use std::path::Path;

use ndarray::{Array3, ArrayView3, ArrayViewD};

use crate::error::{Error, Result};

/// The ITU-R 601-2 luma (Pillow's `convert("L")`).
#[inline]
pub fn pil_luma(r: u8, g: u8, b: u8) -> u8 {
    ((r as u32 * 19595 + g as u32 * 38470 + b as u32 * 7471 + 0x8000) >> 16) as u8
}

/// An encoded image as RGB, transparency composited (see the module doc).
pub fn load_image_rgb_bytes(bytes: &[u8]) -> Result<Array3<u8>> {
    let img = image::load_from_memory(bytes).map_err(|e| Error::Decode(e.to_string()))?;
    let (w, h) = (img.width() as usize, img.height() as usize);
    if !img.color().has_alpha() || w == 0 || h == 0 {
        return Ok(Array3::from_shape_vec((h, w, 3), img.to_rgb8().into_raw()).expect("shape"));
    }
    Ok(composite(&img.to_rgba8().into_raw(), w, h))
}

/// RGBA on its background (upstream `to_ocr_rgb`).
fn composite(rgba: &[u8], w: usize, h: usize) -> Array3<u8> {
    let shape = (h, w, 3);
    let (mut amin, mut amax) = (255u8, 0u8);
    for p in rgba.chunks_exact(4) {
        amin = amin.min(p[3]);
        amax = amax.max(p[3]);
    }
    if amin == 255 {
        let rgb: Vec<u8> = rgba.chunks_exact(4).flat_map(|p| [p[0], p[1], p[2]]).collect();
        return Array3::from_shape_vec(shape, rgb).expect("shape");
    }
    if amax == 0 {
        return Array3::from_elem(shape, 255u8);
    }
    let color = edge_background(rgba, w, h).unwrap_or_else(|| {
        // the mean luma of the visible pixels: dark ink gets white, light ink black
        let (mut sum, mut count) = (0u64, 0u64);
        for p in rgba.chunks_exact(4) {
            if p[3] != 0 {
                sum += pil_luma(p[0], p[1], p[2]) as u64;
                count += 1;
            }
        }
        let level = if sum as f64 / count as f64 >= 128.0 { 0 } else { 255 };
        [level; 3]
    });
    // straight alpha blend, rounded
    let mut out = Vec::with_capacity(w * h * 3);
    for p in rgba.chunks_exact(4) {
        let a = p[3] as u32;
        for c in 0..3 {
            let t = color[c] as u32 * (255 - a) + p[c] as u32 * a + 128;
            out.push((((t >> 8) + t) >> 8) as u8);
        }
    }
    Array3::from_shape_vec(shape, out).expect("shape")
}

/// Upstream `_edge_background`: 60 perimeter samples (15 per side, corners never sampled); the
/// most common RGB among samples with alpha exactly 255 wins if it covers more than half of all 60.
fn edge_background(rgba: &[u8], w: usize, h: usize) -> Option<[u8; 3]> {
    let (right, bottom) = (w - 1, h - 1);
    let px = |x: usize, y: usize| -> [u8; 4] {
        let o = (y * w + x) * 4;
        [rgba[o], rgba[o + 1], rgba[o + 2], rgba[o + 3]]
    };
    // first-insertion order breaks ties
    let mut counts: Vec<([u8; 3], usize)> = Vec::new();
    let mut total = 0usize;
    for index in 1..16 {
        let (x, y) = (index * right / 16, index * bottom / 16);
        for p in [px(x, 0), px(x, bottom), px(0, y), px(right, y)] {
            total += 1;
            if p[3] != 255 {
                continue;
            }
            let rgb = [p[0], p[1], p[2]];
            match counts.iter_mut().find(|(c, _)| *c == rgb) {
                Some((_, n)) => *n += 1,
                None => counts.push((rgb, 1)),
            }
        }
    }
    let mut best: Option<([u8; 3], usize)> = None;
    for &(c, n) in &counts {
        if best.map_or(true, |(_, bn)| n > bn) {
            best = Some((c, n));
        }
    }
    match best {
        Some((c, n)) if n * 2 > total => Some(c),
        _ => None,
    }
}

/// [`load_image_rgb_bytes`] for a file.
pub fn load_image_rgb_path(path: impl AsRef<Path>) -> Result<Array3<u8>> {
    load_image_rgb_bytes(&std::fs::read(path)?)
}

/// An in-memory array as RGB: 2-D is stacked to three equal channels, H x W x 1 is repeated,
/// H x W x 3 is used as is, anything else is rejected.
pub fn load_image_rgb_array(arr: ArrayViewD<u8>) -> Result<Array3<u8>> {
    let shape = arr.shape().to_vec();
    match shape.as_slice() {
        &[h, w] => {
            let a = arr.into_dimensionality::<ndarray::Ix2>().expect("2-D");
            Ok(Array3::from_shape_fn((h, w, 3), |(y, x, _)| a[[y, x]]))
        }
        &[h, w, 1] | &[h, w, 3] => {
            let a = arr.into_dimensionality::<ndarray::Ix3>().expect("3-D");
            let c = shape[2];
            Ok(Array3::from_shape_fn((h, w, 3), |(y, x, k)| a[[y, x, if c == 1 { 0 } else { k }]]))
        }
        _ => Err(Error::UnsupportedImage(format!("unsupported image shape: {shape:?}"))),
    }
}

/// RGB to BGR (and back).
pub fn rgb_to_bgr(img: ArrayView3<u8>) -> Array3<u8> {
    let mut out = img.to_owned();
    out.invert_axis(ndarray::Axis(2));
    out.as_standard_layout().into_owned()
}
