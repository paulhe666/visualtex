//! Small pixel operations that later stages need and that must match OpenCV exactly.
//!
//! Inventory of the image operations the whole pipeline uses (spec sections 2-7) and where they
//! live:
//!
//! | Upstream call | Used by | Here |
//! |---|---|---|
//! | Pillow open/convert/paste, `ImageStat` | 2.1, 2.2 | `image_io` |
//! | `cv2.inRange` + `countNonZero`, `np.median` | 2.3 | `polarity` |
//! | `image[:, :, ::-1]` | 2.4 | `image_io::rgb_to_bgr` |
//! | `cv2.resize` INTER_LINEAR (uint8 only) | 3, 4.1, 5 | `resize::cv_resize_linear` |
//! | Pillow `resize` BICUBIC | 6.3 | `resize::pil_resize_bicubic` |
//! | `cv2.getPerspectiveTransform`, `cv2.warpPerspective` INTER_CUBIC + BORDER_REPLICATE, `np.rot90` | 5, 7.5 | `resize::get_rotate_crop_image` |
//! | `cv2.dilate` with a 2x2 kernel | 4.1 | [`dilate_2x2`] |
//! | `cv2.findContours`, `cv2.minAreaRect`, `cv2.boxPoints`, `cv2.fillPoly`, `cv2.mean` with mask, pyclipper | 4.1 | not here: geometry, owned by `text_det` |
//! | float32 gray `0.299R+0.587G+0.114B`, `np.percentile`, flood fill | 7 | not here: owned by `formula_lines` |
//!
//! No stage uses `cv2.cvtColor`, `cv2.copyMakeBorder` or `ImageOps`: rapidocr's own loader and
//! padding helpers are bypassed because MathCraft calls its pre/post-processing classes directly.

use ndarray::{Array2, ArrayView2};

/// `cv2.dilate(mask, np.array([[1, 1], [1, 1]]))`: the default anchor of a 2x2 kernel is (1, 1),
/// so each output pixel is the maximum of the source pixel, its left, upper and upper-left
/// neighbours. Pixels outside the image are ignored (OpenCV's default dilation border value is the
/// minimum of the type).
pub fn dilate_2x2(mask: ArrayView2<u8>) -> Array2<u8> {
    let (h, w) = mask.dim();
    Array2::from_shape_fn((h, w), |(y, x)| {
        let mut m = mask[[y, x]];
        if x > 0 {
            m = m.max(mask[[y, x - 1]]);
        }
        if y > 0 {
            m = m.max(mask[[y - 1, x]]);
            if x > 0 {
                m = m.max(mask[[y - 1, x - 1]]);
            }
        }
        m
    })
}
