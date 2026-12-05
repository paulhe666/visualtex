//! Bit-exact resamplers (spec section 10 item 3, Appendix A, sections 3-5):
//!
//! - [`pil_resize_bicubic`]: Pillow 12 `Image.resize(size, BICUBIC)` with `reducing_gap=None`, the
//!   formula recogniser's 384x384 stretch (transformers `ViTImageProcessor`).
//! - [`cv_resize_linear`]: OpenCV 4.x `cv2.resize(..., INTER_LINEAR)` for uint8, used by the formula
//!   detector letterbox, DB text detection and text recognition.
//! - [`get_perspective_transform`], [`warp_perspective_cubic_replicate`], [`rot90_ccw`] and
//!   [`get_rotate_crop_image`]: rapidocr's crop helper, used for every text and formula crop.
//!
//! All of them work on H x W x C uint8 arrays. The integer pipelines are copied from the C sources
//! (Pillow `src/libImaging/Resample.c`; OpenCV `modules/imgproc/src/resize.cpp`, `imgwarp.cpp`,
//! `modules/core/src/lapack.cpp`, `matrix_decomp.cpp`) including the order of floating-point
//! operations wherever a float feeds a rounding step, because a different order can move a
//! coefficient by one unit and change output pixels.

use ndarray::{Array3, ArrayView3};

use crate::error::{Error, Result};

fn dims(src: &ArrayView3<u8>) -> (usize, usize, usize) {
    src.dim()
}

/// C `(int)x`: truncation toward zero, which is what Pillow's "rounding" casts really do.
#[inline]
fn c_int(x: f64) -> i32 {
    x as i32
}

/// OpenCV `cvRound` / `saturate_cast<int>` on x86: round half to even.
#[inline]
fn cv_round_f64(x: f64) -> i32 {
    x.round_ties_even() as i32
}

#[inline]
fn cv_round_f32(x: f32) -> i32 {
    x.round_ties_even() as i32
}

#[inline]
fn sat_i16(x: i32) -> i16 {
    x.clamp(i16::MIN as i32, i16::MAX as i32) as i16
}

// ------------------------------------------------------------------------------------------------
// Pillow BICUBIC
// ------------------------------------------------------------------------------------------------

const PIL_PRECISION_BITS: u32 = 32 - 8 - 2;

fn pil_bicubic_filter(x: f64) -> f64 {
    const A: f64 = -0.5;
    let x = x.abs();
    if x < 1.0 {
        ((A + 2.0) * x - (A + 3.0)) * x * x + 1.0
    } else if x < 2.0 {
        (((x - 5.0) * x + 8.0) * x - 4.0) * A
    } else {
        0.0
    }
}

/// Pillow `precompute_coeffs` + `normalize_coeffs_8bpc` for BICUBIC (support 2). Returns
/// `(ksize, bounds[(xmin, count)], fixed-point coefficients)`.
fn pil_coeffs(in_size: usize, in0: f32, in1: f32, out_size: usize) -> (usize, Vec<(usize, usize)>, Vec<i32>) {
    // `(double)(in1 - in0)`: the box difference is a float subtraction.
    let scale = (in1 - in0) as f64 / out_size as f64;
    let filterscale = if scale < 1.0 { 1.0 } else { scale };
    let support = 2.0 * filterscale;
    let ksize = support.ceil() as usize * 2 + 1;
    let inv_filterscale = 1.0 / filterscale;
    let mut bounds = Vec::with_capacity(out_size);
    let mut kk = vec![0i32; out_size * ksize];
    let mut k = vec![0f64; ksize];
    for xx in 0..out_size {
        let center = in0 as f64 + (xx as f64 + 0.5) * scale;
        let mut xmin = c_int(center - support + 0.5);
        if xmin < 0 {
            xmin = 0;
        }
        let mut xmax = c_int(center + support + 0.5);
        if xmax > in_size as i32 {
            xmax = in_size as i32;
        }
        xmax -= xmin;
        let xmax = xmax.max(0) as usize;
        let mut ww = 0.0f64;
        for x in 0..xmax {
            let w = pil_bicubic_filter(((x as i32 + xmin) as f64 - center + 0.5) * inv_filterscale);
            k[x] = w;
            ww += w;
        }
        for x in 0..ksize {
            let v = if x < xmax {
                if ww != 0.0 { k[x] / ww } else { k[x] }
            } else {
                0.0
            };
            let one = (1u32 << PIL_PRECISION_BITS) as f64;
            kk[xx * ksize + x] = if v < 0.0 { (-0.5 + v * one) as i32 } else { (0.5 + v * one) as i32 };
        }
        bounds.push((xmin as usize, xmax));
    }
    (ksize, bounds, kk)
}

#[inline]
fn pil_clip8(ss: i32) -> u8 {
    (ss >> PIL_PRECISION_BITS).clamp(0, 255) as u8
}

/// One Pillow `ImagingResampleInner` call: box is `[x0, y0, x1, y1]` in source pixels (floats).
fn pil_resample_inner(src: &[u8], in_w: usize, in_h: usize, cn: usize, out_w: usize, out_h: usize, bx: [f32; 4]) -> Vec<u8> {
    let need_h = out_w != in_w || bx[0] != 0.0 || bx[2] != out_w as f32;
    let need_v = out_h != in_h || bx[1] != 0.0 || bx[3] != out_h as f32;
    let (ksize_v, bounds_v, kk_v) = pil_coeffs(in_h, bx[1], bx[3], out_h);
    let ybox_first = bounds_v[0].0;
    let ybox_last = bounds_v[out_h - 1].0 + bounds_v[out_h - 1].1;

    // Horizontal pass into an 8-bit temporary that holds only the rows the vertical pass reads.
    let mut cur: std::borrow::Cow<'_, [u8]> = std::borrow::Cow::Borrowed(src);
    let (mut cur_w, mut row_off) = (in_w, 0usize);
    if need_h {
        let (ksize_h, bounds_h, kk_h) = pil_coeffs(in_w, bx[0], bx[2], out_w);
        let th = ybox_last - ybox_first;
        let mut tmp = vec![0u8; out_w * th * cn];
        for yy in 0..th {
            let line = &src[(yy + ybox_first) * in_w * cn..];
            for xx in 0..out_w {
                let (xmin, xmax) = bounds_h[xx];
                let k = &kk_h[xx * ksize_h..];
                for c in 0..cn {
                    let mut ss: i32 = 1 << (PIL_PRECISION_BITS - 1);
                    for x in 0..xmax {
                        ss = ss.wrapping_add(line[(x + xmin) * cn + c] as i32 * k[x]);
                    }
                    tmp[(yy * out_w + xx) * cn + c] = pil_clip8(ss);
                }
            }
        }
        cur = std::borrow::Cow::Owned(tmp);
        cur_w = out_w;
        row_off = ybox_first;
    }
    if need_v {
        let mut out = vec![0u8; cur_w * out_h * cn];
        for yy in 0..out_h {
            let (ymin, ymax) = bounds_v[yy];
            let ymin = ymin - row_off;
            let k = &kk_v[yy * ksize_v..];
            for xx in 0..cur_w {
                for c in 0..cn {
                    let mut ss: i32 = 1 << (PIL_PRECISION_BITS - 1);
                    for y in 0..ymax {
                        ss = ss.wrapping_add(cur[((y + ymin) * cur_w + xx) * cn + c] as i32 * k[y]);
                    }
                    out[(yy * cur_w + xx) * cn + c] = pil_clip8(ss);
                }
            }
        }
        return out;
    }
    cur.into_owned()
}

/// Pillow `Image.resize((out_w, out_h), Image.BICUBIC)` on an 8-bit image (L, RGB or any
/// per-channel-independent layout; RGBA would need Pillow's premultiplication, which no stage
/// uses). Horizontal pass first into an 8-bit intermediate, then vertical, each with 22-bit
/// fixed-point coefficients, except for images more than 100 times taller than wide, where Pillow
/// 12 runs the vertical pass first.
pub fn pil_resize_bicubic(src: ArrayView3<u8>, out_w: usize, out_h: usize) -> Result<Array3<u8>> {
    let (in_h, in_w, cn) = dims(&src);
    if out_w == 0 || out_h == 0 || in_w == 0 || in_h == 0 {
        return Err(Error::InvalidInput(format!("Pillow resize {in_w}x{in_h} -> {out_w}x{out_h}")));
    }
    let s = src.as_standard_layout();
    let data = s.as_slice().expect("standard layout");
    if (out_w, out_h) == (in_w, in_h) {
        return Ok(s.into_owned());
    }
    let out = if in_h > in_w * 100 && out_h < in_h {
        let tmp = pil_resample_inner(data, in_w, in_h, cn, in_w, out_h, [0.0, 0.0, in_w as f32, in_h as f32]);
        pil_resample_inner(&tmp, in_w, out_h, cn, out_w, out_h, [0.0, 0.0, in_w as f32, out_h as f32])
    } else {
        pil_resample_inner(data, in_w, in_h, cn, out_w, out_h, [0.0, 0.0, in_w as f32, in_h as f32])
    };
    Ok(Array3::from_shape_vec((out_h, out_w, cn), out).expect("shape"))
}

// ------------------------------------------------------------------------------------------------
// OpenCV INTER_LINEAR (uint8)
// ------------------------------------------------------------------------------------------------

const INTER_RESIZE_COEF_BITS: i32 = 11;
const INTER_RESIZE_COEF_SCALE: i32 = 1 << INTER_RESIZE_COEF_BITS;

/// OpenCV `cv2.resize(src, (out_w, out_h), interpolation=cv2.INTER_LINEAR)` for uint8 images.
///
/// OpenCV 4.x takes three different routes for 8-bit INTER_LINEAR (IPP is skipped because its
/// 8u linear resize is flagged "not exact"):
/// - same size: a copy;
/// - exact 2x downscale on both axes: INTER_AREA's fast path, `(a + b + c + d + 2) >> 2` for 1, 3
///   or 4 channels (other channel counts use `cvRound(sum * 0.25f)`);
/// - otherwise the generic separable path: half-pixel centres computed in double and rounded to
///   float, 11-bit coefficients, a 32-bit horizontal buffer and the `>> 4`, `>> 16`, `+2 >> 2`
///   vertical rounding of `VResizeLinear<uchar>`.
pub fn cv_resize_linear(src: ArrayView3<u8>, out_w: usize, out_h: usize) -> Result<Array3<u8>> {
    let (in_h, in_w, cn) = dims(&src);
    if out_w == 0 || out_h == 0 || in_w == 0 || in_h == 0 {
        // cv2.resize raises for an empty source or destination.
        return Err(Error::InvalidInput(format!("cv2.resize {in_w}x{in_h} -> {out_w}x{out_h}")));
    }
    let s = src.as_standard_layout();
    let data = s.as_slice().expect("standard layout");
    if (out_w, out_h) == (in_w, in_h) {
        return Ok(s.into_owned());
    }
    let inv_scale_x = out_w as f64 / in_w as f64;
    let inv_scale_y = out_h as f64 / in_h as f64;
    let scale_x = 1.0 / inv_scale_x;
    let scale_y = 1.0 / inv_scale_y;
    let iscale_x = cv_round_f64(scale_x);
    let iscale_y = cv_round_f64(scale_y);
    let is_area_fast = (scale_x - iscale_x as f64).abs() < f64::EPSILON && (scale_y - iscale_y as f64).abs() < f64::EPSILON;
    let mut out = vec![0u8; out_w * out_h * cn];
    if is_area_fast && iscale_x == 2 && iscale_y == 2 {
        let row = in_w * cn;
        for dy in 0..out_h {
            let s0 = &data[2 * dy * row..];
            let s1 = &data[(2 * dy + 1) * row..];
            for dx in 0..out_w {
                for c in 0..cn {
                    let i = 2 * dx * cn + c;
                    let sum = s0[i] as i32 + s0[i + cn] as i32 + s1[i] as i32 + s1[i + cn] as i32;
                    out[(dy * out_w + dx) * cn + c] = if matches!(cn, 1 | 3 | 4) {
                        ((sum + 2) >> 2) as u8
                    } else {
                        cv_round_f32(sum as f32 * 0.25).clamp(0, 255) as u8
                    };
                }
            }
        }
        return Ok(Array3::from_shape_vec((out_h, out_w, cn), out).expect("shape"));
    }

    // Horizontal tables.
    let mut xofs = vec![0usize; out_w];
    let mut ialpha = vec![[0i32; 2]; out_w];
    let mut xmax = out_w;
    for dx in 0..out_w {
        let mut fx = ((dx as f64 + 0.5) * scale_x - 0.5) as f32;
        let mut sx = fx.floor() as i32;
        fx -= sx as f32;
        if sx < 0 {
            fx = 0.0;
            sx = 0;
        }
        if sx + 1 >= in_w as i32 {
            xmax = xmax.min(dx);
            if sx >= in_w as i32 - 1 {
                fx = 0.0;
                sx = in_w as i32 - 1;
            }
        }
        xofs[dx] = sx as usize;
        ialpha[dx] = [
            sat_i16(cv_round_f32((1.0 - fx) * INTER_RESIZE_COEF_SCALE as f32)) as i32,
            sat_i16(cv_round_f32(fx * INTER_RESIZE_COEF_SCALE as f32)) as i32,
        ];
    }
    // Vertical tables. Rows outside the image are clamped later, the weights are not.
    let mut yofs = vec![0i32; out_h];
    let mut ibeta = vec![[0i32; 2]; out_h];
    for dy in 0..out_h {
        let mut fy = ((dy as f64 + 0.5) * scale_y - 0.5) as f32;
        let sy = fy.floor() as i32;
        fy -= sy as f32;
        yofs[dy] = sy;
        ibeta[dy] = [
            sat_i16(cv_round_f32((1.0 - fy) * INTER_RESIZE_COEF_SCALE as f32)) as i32,
            sat_i16(cv_round_f32(fy * INTER_RESIZE_COEF_SCALE as f32)) as i32,
        ];
    }

    let hresize = |sy: usize, buf: &mut [i32]| {
        let srow = &data[sy * in_w * cn..(sy + 1) * in_w * cn];
        for dx in 0..out_w {
            let sx = xofs[dx] * cn;
            if dx < xmax {
                let [a0, a1] = ialpha[dx];
                for c in 0..cn {
                    buf[dx * cn + c] = srow[sx + c] as i32 * a0 + srow[sx + cn + c] as i32 * a1;
                }
            } else {
                for c in 0..cn {
                    buf[dx * cn + c] = srow[sx + c] as i32 * INTER_RESIZE_COEF_SCALE;
                }
            }
        }
    };
    let clip_row = |y: i32| y.clamp(0, in_h as i32 - 1) as usize;
    let width = out_w * cn;
    let mut rows = [vec![0i32; width], vec![0i32; width]];
    let mut prev = [usize::MAX; 2];
    for dy in 0..out_h {
        let sy0 = clip_row(yofs[dy]);
        let sy1 = clip_row(yofs[dy] + 1);
        // Reuse buffered rows the way the OpenCV invoker does; this only saves work, the values
        // are the same either way.
        if prev[0] != sy0 {
            if prev[1] == sy0 {
                rows.swap(0, 1);
                prev.swap(0, 1);
            } else {
                hresize(sy0, &mut rows[0]);
                prev[0] = sy0;
            }
        }
        if prev[1] != sy1 {
            if sy1 == sy0 {
                let r0 = rows[0].clone();
                rows[1].copy_from_slice(&r0);
            } else {
                hresize(sy1, &mut rows[1]);
            }
            prev[1] = sy1;
        }
        let [b0, b1] = ibeta[dy];
        let dst = &mut out[dy * width..(dy + 1) * width];
        for x in 0..width {
            let v = ((b0 * (rows[0][x] >> 4)) >> 16) + ((b1 * (rows[1][x] >> 4)) >> 16) + 2;
            // The SIMD path packs with unsigned saturation; the value only leaves 0..=255 if the
            // rounded weights do not sum to 2048, which does not happen for real scales.
            dst[x] = (v >> 2).clamp(0, 255) as u8;
        }
    }
    Ok(Array3::from_shape_vec((out_h, out_w, cn), out).expect("shape"))
}

// ------------------------------------------------------------------------------------------------
// OpenCV getPerspectiveTransform / warpPerspective (INTER_CUBIC, BORDER_REPLICATE)
// ------------------------------------------------------------------------------------------------

/// OpenCV `hal::LU64f` (`LUImpl` with partial pivoting, eps = 100 * DBL_EPSILON), solving in place.
fn lu_solve(a: &mut [[f64; 8]; 8], b: &mut [f64; 8]) -> bool {
    let m = 8;
    let eps = f64::EPSILON * 100.0;
    for i in 0..m {
        let mut k = i;
        for j in i + 1..m {
            if a[j][i].abs() > a[k][i].abs() {
                k = j;
            }
        }
        if a[k][i].abs() < eps {
            return false;
        }
        if k != i {
            a.swap(i, k);
            b.swap(i, k);
        }
        let d = -1.0 / a[i][i];
        for j in i + 1..m {
            let alpha = a[j][i] * d;
            for kk in i + 1..m {
                a[j][kk] += alpha * a[i][kk];
            }
            b[j] += alpha * b[i];
        }
    }
    for i in (0..m).rev() {
        let mut s = b[i];
        for kk in i + 1..m {
            s -= a[i][kk] * b[kk];
        }
        b[i] = s / a[i][i];
    }
    true
}

/// OpenCV `cv::getPerspectiveTransform(src, dst)` with the default `DECOMP_LU`. Returns the 3x3
/// matrix row-major. The `-x*u` products are float32 multiplications because OpenCV takes
/// `Point2f` inputs.
///
/// OpenCV falls back to an SVD solution when the LU solve fails or leaves a residual >= 1e-8;
/// that branch is not reproduced and returns an error (it needs degenerate quadrilaterals, which
/// the pipeline's axis-aligned boxes never are).
pub fn get_perspective_transform(src: [[f32; 2]; 4], dst: [[f32; 2]; 4]) -> Result<[f64; 9]> {
    let mut a = [[0f64; 8]; 8];
    let mut b = [0f64; 8];
    for i in 0..4 {
        let (sx, sy) = (src[i][0], src[i][1]);
        let (dx, dy) = (dst[i][0], dst[i][1]);
        a[i][0] = sx as f64;
        a[i + 4][3] = sx as f64;
        a[i][1] = sy as f64;
        a[i + 4][4] = sy as f64;
        a[i][2] = 1.0;
        a[i + 4][5] = 1.0;
        a[i][6] = (-sx * dx) as f64;
        a[i][7] = (-sy * dx) as f64;
        a[i + 4][6] = (-sx * dy) as f64;
        a[i + 4][7] = (-sy * dy) as f64;
        b[i] = dx as f64;
        b[i + 4] = dy as f64;
    }
    let a0 = a;
    let b0 = b;
    if !lu_solve(&mut a, &mut b) {
        return Err(Error::InvalidInput("getPerspectiveTransform: singular system (OpenCV would use SVD)".into()));
    }
    let mut res = 0.0f64;
    for i in 0..8 {
        let mut s = 0.0;
        for j in 0..8 {
            s += a0[i][j] * b[j];
        }
        res += (s - b0[i]) * (s - b0[i]);
    }
    if res.sqrt() >= 1e-8 {
        return Err(Error::InvalidInput("getPerspectiveTransform: residual >= 1e-8 (OpenCV would use SVD)".into()));
    }
    Ok([b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7], 1.0])
}

/// OpenCV `cv::invert(M, DECOMP_LU)` for a 3x3 double matrix: the closed-form adjugate branch.
fn invert3(m: &[f64; 9]) -> [f64; 9] {
    let s = |r: usize, c: usize| m[r * 3 + c];
    let det = s(0, 0) * (s(1, 1) * s(2, 2) - s(1, 2) * s(2, 1)) - s(0, 1) * (s(1, 0) * s(2, 2) - s(1, 2) * s(2, 0))
        + s(0, 2) * (s(1, 0) * s(2, 1) - s(1, 1) * s(2, 0));
    if det == 0.0 {
        // OpenCV leaves a zero matrix when the determinant is zero.
        return [0.0; 9];
    }
    let d = 1.0 / det;
    [
        (s(1, 1) * s(2, 2) - s(1, 2) * s(2, 1)) * d,
        (s(0, 2) * s(2, 1) - s(0, 1) * s(2, 2)) * d,
        (s(0, 1) * s(1, 2) - s(0, 2) * s(1, 1)) * d,
        (s(1, 2) * s(2, 0) - s(1, 0) * s(2, 2)) * d,
        (s(0, 0) * s(2, 2) - s(0, 2) * s(2, 0)) * d,
        (s(0, 2) * s(1, 0) - s(0, 0) * s(1, 2)) * d,
        (s(1, 0) * s(2, 1) - s(1, 1) * s(2, 0)) * d,
        (s(0, 1) * s(2, 0) - s(0, 0) * s(2, 1)) * d,
        (s(0, 0) * s(1, 1) - s(0, 1) * s(1, 0)) * d,
    ]
}

const INTER_BITS: i32 = 5;
const INTER_TAB_SIZE: i32 = 1 << INTER_BITS;
const INTER_REMAP_COEF_BITS: i32 = 15;
const INTER_REMAP_COEF_SCALE: i32 = 1 << INTER_REMAP_COEF_BITS;

/// OpenCV `interpolateCubic` (A = -0.75), evaluated in float32 in the same order as the C++.
fn interpolate_cubic(x: f32) -> [f32; 4] {
    const A: f32 = -0.75;
    let c0 = ((A * (x + 1.0) - 5.0 * A) * (x + 1.0) + 8.0 * A) * (x + 1.0) - 4.0 * A;
    let c1 = ((A + 2.0) * x - (A + 3.0)) * x * x + 1.0;
    let c2 = ((A + 2.0) * (1.0 - x) - (A + 3.0)) * (1.0 - x) * (1.0 - x) + 1.0;
    let c3 = 1.0 - c0 - c1 - c2;
    [c0, c1, c2, c3]
}

/// OpenCV `initInterTab2D(INTER_CUBIC, fixpt=true)`: 32x32 fractional positions, each a 4x4 kernel
/// in 15-bit fixed point, with the sum forced to 32768 by adjusting the largest or smallest of the
/// four central taps.
fn bicubic_tab() -> &'static [[i16; 16]; 1024] {
    use std::sync::OnceLock;
    static TAB: OnceLock<Box<[[i16; 16]; 1024]>> = OnceLock::new();
    TAB.get_or_init(|| {
        let scale = 1.0f32 / INTER_TAB_SIZE as f32;
        let tab1: Vec<[f32; 4]> = (0..INTER_TAB_SIZE).map(|i| interpolate_cubic(i as f32 * scale)).collect();
        let mut tab = Box::new([[0i16; 16]; 1024]);
        for i in 0..INTER_TAB_SIZE as usize {
            for j in 0..INTER_TAB_SIZE as usize {
                let itab = &mut tab[i * INTER_TAB_SIZE as usize + j];
                let mut isum = 0i32;
                for k1 in 0..4 {
                    let vy = tab1[i][k1];
                    for k2 in 0..4 {
                        let v = vy * tab1[j][k2];
                        let q = sat_i16(cv_round_f32(v * INTER_REMAP_COEF_SCALE as f32));
                        itab[k1 * 4 + k2] = q;
                        isum += q as i32;
                    }
                }
                if isum != INTER_REMAP_COEF_SCALE {
                    let diff = isum - INTER_REMAP_COEF_SCALE;
                    let (mut mk1, mut mk2, mut big1, mut big2) = (2usize, 2usize, 2usize, 2usize);
                    for k1 in 2..4 {
                        for k2 in 2..4 {
                            if itab[k1 * 4 + k2] < itab[mk1 * 4 + mk2] {
                                mk1 = k1;
                                mk2 = k2;
                            } else if itab[k1 * 4 + k2] > itab[big1 * 4 + big2] {
                                big1 = k1;
                                big2 = k2;
                            }
                        }
                    }
                    if diff < 0 {
                        itab[big1 * 4 + big2] = (itab[big1 * 4 + big2] as i32 - diff) as i16;
                    } else {
                        itab[mk1 * 4 + mk2] = (itab[mk1 * 4 + mk2] as i32 - diff) as i16;
                    }
                }
            }
        }
        tab
    })
}

/// OpenCV `cv2.warpPerspective(src, M, (out_w, out_h), flags=cv2.INTER_CUBIC,
/// borderMode=cv2.BORDER_REPLICATE)` for uint8 images, `M` being the forward matrix (OpenCV inverts
/// it with the 3x3 closed form). Source coordinates are computed per 32x32-ish block exactly as
/// `WarpPerspectiveInvoker` does (the block's first column anchors the double-precision row
/// origin), quantised to 1/32 pixel with round-half-even, and filtered with the 15-bit bicubic
/// table. Neither IPP nor the newer warp kernels handle INTER_CUBIC, so this is the path OpenCV
/// 4.x really runs.
pub fn warp_perspective_cubic_replicate(src: ArrayView3<u8>, m: &[f64; 9], out_w: usize, out_h: usize) -> Result<Array3<u8>> {
    let (in_h, in_w, _) = dims(&src);
    if in_w == 0 || in_h == 0 {
        return Err(Error::InvalidInput("warpPerspective on an empty image".into()));
    }
    if out_w == 0 || out_h == 0 {
        // OpenCV would silently use the source size instead; callers must not rely on that.
        return Err(Error::InvalidInput(format!("warpPerspective to {out_w}x{out_h}")));
    }
    let mi = invert3(m);
    if [mi[1], mi[3], mi[6], mi[7]].iter().all(|v| v.abs() < 1e-12) {
        Ok(warp_axis_aligned(src, &mi, out_w, out_h))
    } else {
        Ok(warp_general(src, &mi, out_w, out_h))
    }
}

/// VisualTeX: the warp of an axis-aligned box (the inverse map's off-diagonal and projective terms zero; the solve
/// leaves them at about 1e-17, which moves a source position by far less than its 1/32-pixel rounding). A column's
/// source x is then the same in every row and a row's source y the same in every column: each is computed once,
/// with the per-pixel loop's arithmetic.
fn warp_axis_aligned(src: ArrayView3<u8>, mi: &[f64; 9], out_w: usize, out_h: usize) -> Array3<u8> {
    let (in_h, in_w, cn) = dims(&src);
    let s = src.as_standard_layout();
    let data = s.as_slice().expect("standard layout");
    let tab = bicubic_tab();
    let w = if mi[8] != 0.0 { INTER_TAB_SIZE as f64 / mi[8] } else { 0.0 };
    let fixed = |f: f64| cv_round_f64((f * w).clamp(i32::MIN as f64, i32::MAX as f64));
    // the columns in the general loop's blocks: (four source columns, fractional index)
    const BLOCK_SZ: usize = 32;
    let bh0 = (BLOCK_SZ / 2).min(out_h);
    let bw0 = (BLOCK_SZ * BLOCK_SZ / bh0).min(out_w);
    let mut cols: Vec<([usize; 4], usize)> = Vec::with_capacity(out_w);
    let mut xb = 0usize;
    while xb < out_w {
        let bw = bw0.min(out_w - xb);
        let x0 = mi[0] * xb as f64 + mi[2];
        for x1 in 0..bw {
            let xi = fixed(x0 + mi[0] * x1 as f64);
            let sx = sat_i16(xi >> INTER_BITS) as i32 - 1;
            let xs = [0, 1, 2, 3].map(|k| (sx + k).clamp(0, in_w as i32 - 1) as usize);
            cols.push((xs, (xi & (INTER_TAB_SIZE - 1)) as usize));
        }
        xb += bw;
    }
    let mut out = vec![0u8; out_w * out_h * cn];
    for y in 0..out_h {
        let yi = fixed(mi[4] * y as f64 + mi[5]);
        let sy = sat_i16(yi >> INTER_BITS) as i32 - 1;
        let rows = [0, 1, 2, 3].map(|k| (sy + k).clamp(0, in_h as i32 - 1) as usize * in_w * cn);
        let yf = (yi & (INTER_TAB_SIZE - 1)) as usize * INTER_TAB_SIZE as usize;
        for (x, (xs, xf)) in cols.iter().enumerate() {
            let wt = &tab[yf + xf];
            let o = (y * out_w + x) * cn;
            for c in 0..cn {
                let mut sum = 0i32;
                for i in 0..4 {
                    for j in 0..4 {
                        sum += data[rows[i] + xs[j] * cn + c] as i32 * wt[i * 4 + j] as i32;
                    }
                }
                out[o + c] = ((sum + (1 << (INTER_REMAP_COEF_BITS - 1))) >> INTER_REMAP_COEF_BITS).clamp(0, 255) as u8;
            }
        }
    }
    Array3::from_shape_vec((out_h, out_w, cn), out).expect("shape")
}

/// The warp of any quadrilateral (OpenCV's per-pixel loop in blocks).
fn warp_general(src: ArrayView3<u8>, mi: &[f64; 9], out_w: usize, out_h: usize) -> Array3<u8> {
    let (in_h, in_w, cn) = dims(&src);
    let s = src.as_standard_layout();
    let data = s.as_slice().expect("standard layout");
    let tab = bicubic_tab();

    const BLOCK_SZ: usize = 32;
    let bh0 = (BLOCK_SZ / 2).min(out_h);
    let bw0 = (BLOCK_SZ * BLOCK_SZ / bh0).min(out_w);

    let mut out = vec![0u8; out_w * out_h * cn];
    let clampx = |v: i32| v.clamp(0, in_w as i32 - 1) as usize;
    let clampy = |v: i32| v.clamp(0, in_h as i32 - 1) as usize;
    for y in 0..out_h {
        let mut xb = 0usize;
        while xb < out_w {
            let bw = bw0.min(out_w - xb);
            let x0 = mi[0] * xb as f64 + mi[1] * y as f64 + mi[2];
            let y0 = mi[3] * xb as f64 + mi[4] * y as f64 + mi[5];
            let w0 = mi[6] * xb as f64 + mi[7] * y as f64 + mi[8];
            for x1 in 0..bw {
                let x1f = x1 as f64;
                let mut w = w0 + mi[6] * x1f;
                w = if w != 0.0 { INTER_TAB_SIZE as f64 / w } else { 0.0 };
                let fx = ((x0 + mi[0] * x1f) * w).clamp(i32::MIN as f64, i32::MAX as f64);
                let fy = ((y0 + mi[3] * x1f) * w).clamp(i32::MIN as f64, i32::MAX as f64);
                let xi = cv_round_f64(fx);
                let yi = cv_round_f64(fy);
                let sx = sat_i16(xi >> INTER_BITS) as i32 - 1;
                let sy = sat_i16(yi >> INTER_BITS) as i32 - 1;
                let a = ((yi & (INTER_TAB_SIZE - 1)) * INTER_TAB_SIZE + (xi & (INTER_TAB_SIZE - 1))) as usize;
                let wt = &tab[a];
                let xs = [clampx(sx), clampx(sx + 1), clampx(sx + 2), clampx(sx + 3)];
                let o = (y * out_w + xb + x1) * cn;
                for c in 0..cn {
                    let mut sum = 0i32;
                    for i in 0..4 {
                        let row = &data[clampy(sy + i as i32) * in_w * cn..];
                        for j in 0..4 {
                            sum += row[xs[j] * cn + c] as i32 * wt[i * 4 + j] as i32;
                        }
                    }
                    out[o + c] = ((sum + (1 << (INTER_REMAP_COEF_BITS - 1))) >> INTER_REMAP_COEF_BITS).clamp(0, 255) as u8;
                }
            }
            xb += bw;
        }
    }
    Array3::from_shape_vec((out_h, out_w, cn), out).expect("shape")
}

/// `np.rot90(img)`: 90 degrees counter-clockwise, `out[i][j] = in[j][w-1-i]`.
pub fn rot90_ccw(src: ArrayView3<u8>) -> Array3<u8> {
    let (h, w, c) = src.dim();
    Array3::from_shape_fn((w, h, c), |(i, j, k)| src[[j, w - 1 - i, k]])
}

/// rapidocr `get_rotate_crop_image(img, points)`: points are float32 TL, TR, BR, BL. The crop size
/// is `int(max(norm(p0-p1), norm(p2-p3)))` by `int(max(norm(p0-p3), norm(p1-p2)))` with float32
/// norms, the quad is warped onto `[0,cw]x[0,ch]` (note `cw`, not `cw-1`) with INTER_CUBIC and
/// BORDER_REPLICATE, and crops at least 1.5 times taller than wide are rotated 90 degrees CCW.
///
/// numpy computes the float32 norm through BLAS `sdot`, which on some CPUs uses a fused
/// multiply-add; here it is `sqrt(dx*dx + dy*dy)` without fusion. The two can differ in the last
/// bit only when both components are non-zero, i.e. never for axis-aligned boxes.
///
/// A zero crop size (a degenerate box) is an error here; upstream would warp to the whole source
/// size because OpenCV treats an empty `dsize` as "same as the source".
pub fn get_rotate_crop_image(img: ArrayView3<u8>, points: [[f32; 2]; 4]) -> Result<Array3<u8>> {
    get_crop_image(img, points, true)
}

/// [`get_rotate_crop_image`] with the turn of tall crops optional. VisualTeX does not turn formula
/// crops: the turn is meant for vertical text lines, and a lone fraction is taller than wide.
pub fn get_crop_image(img: ArrayView3<u8>, points: [[f32; 2]; 4], turn_tall: bool) -> Result<Array3<u8>> {
    let norm = |a: [f32; 2], b: [f32; 2]| -> f32 {
        let dx = a[0] - b[0];
        let dy = a[1] - b[1];
        (dx * dx + dy * dy).sqrt()
    };
    let cw = norm(points[0], points[1]).max(norm(points[2], points[3])) as i64;
    let ch = norm(points[0], points[3]).max(norm(points[1], points[2])) as i64;
    if cw <= 0 || ch <= 0 {
        return Err(Error::InvalidInput(format!("degenerate crop {cw}x{ch}")));
    }
    let (cwf, chf) = (cw as f32, ch as f32);
    let dst = [[0.0, 0.0], [cwf, 0.0], [cwf, chf], [0.0, chf]];
    let m = get_perspective_transform(points, dst)?;
    let out = warp_perspective_cubic_replicate(img, &m, cw as usize, ch as usize)?;
    if turn_tall && ch as f64 / cw as f64 >= 1.5 {
        Ok(rot90_ccw(out.view()))
    } else {
        Ok(out)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_axis_aligned_crop_is_the_general_warp() {
        // a page-like image and a box with fractional corners, as the detectors give them
        let img = Array3::from_shape_fn((90, 260, 3), |(y, x, c)| ((x * 7 + y * 13 + c * 29 + (x * y) % 17) % 256) as u8);
        let pts = [[12.4f32, 7.7], [201.9, 7.7], [201.9, 61.2], [12.4, 61.2]];
        let (cw, ch) = (189usize, 53usize);
        let m = get_perspective_transform(pts, [[0.0, 0.0], [cw as f32, 0.0], [cw as f32, ch as f32], [0.0, ch as f32]]).unwrap();
        let mi = invert3(&m);
        assert!([mi[1], mi[3], mi[6], mi[7]].iter().all(|v| v.abs() < 1e-12), "{mi:?}");
        assert_eq!(warp_axis_aligned(img.view(), &mi, cw, ch), warp_general(img.view(), &mi, cw, ch));
        // near the image edges (replicated border)
        let pts = [[-3.5f32, -2.25], [258.6, -2.25], [258.6, 91.0], [-3.5, 91.0]];
        let m = get_perspective_transform(pts, [[0.0, 0.0], [262.0, 0.0], [262.0, 93.0], [0.0, 93.0]]).unwrap();
        let mi = invert3(&m);
        assert_eq!(warp_axis_aligned(img.view(), &mi, 262, 93), warp_general(img.view(), &mi, 262, 93));
    }
}
