//! `cv2.findContours(mask, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)` as OpenCV 4.14 runs it from
//! Python (`contours_new.cpp`). Python always asks for the hierarchy, so the parallel
//! `findTRUContours` fast path (taken only without a hierarchy) is not used upstream either.
//!
//! The algorithm is Suzuki's border following on a copy of the mask padded by one zero pixel and
//! thresholded to 0/1. In the "simple" modes (LIST/EXTERNAL) every border is labelled with the
//! same value (2), right-hand border pixels get the 0x80 flag (stored as -126 in a signed byte),
//! and every contour, outer border or hole, becomes a child of the root. `addChild` prepends, so
//! the output lists the contours in **reverse** raster-scan discovery order; rapidocr processes
//! them in that order. CHAIN_APPROX_SIMPLE keeps the points where the chain direction changes.

use ndarray::ArrayView2;

/// Chain-code steps 0..7 (`chainCodeDeltas`): right, up-right, up, up-left, left, down-left,
/// down, down-right (image y grows downwards).
const DELTAS: [(isize, isize); 8] = [(1, 0), (1, -1), (0, -1), (-1, -1), (-1, 0), (-1, 1), (0, 1), (1, 1)];

/// Right-border label: `MASK8_NEW | MASK8_RIGHT` as a signed char.
const RIGHT_LABEL: i8 = (0x02u8 | 0x80u8) as i8;
const NEW_LABEL: i8 = 0x02;

struct Padded {
    data: Vec<i8>,
    cols: usize,
}

impl Padded {
    fn at(&self, x: isize, y: isize) -> i8 {
        self.data[y as usize * self.cols + x as usize]
    }
    fn set(&mut self, x: isize, y: isize, v: i8) {
        self.data[y as usize * self.cols + x as usize] = v;
    }
}

/// Contours of the non-zero pixels of `mask`, in OpenCV's output order, each as (x, y) points.
pub fn find_contours_list_simple(mask: ArrayView2<u8>) -> Vec<Vec<[i32; 2]>> {
    let (h, w) = mask.dim();
    let (rows, cols) = (h + 2, w + 2);
    let mut img = Padded { data: vec![0i8; rows * cols], cols };
    for y in 0..h {
        for x in 0..w {
            if mask[[y, x]] != 0 {
                img.data[(y + 1) * cols + x + 1] = 1;
            }
        }
    }
    let width = cols as isize - 1;
    let height = rows as isize - 1;
    let mut found: Vec<Vec<[i32; 2]>> = Vec::new();

    // ContourScanner_::findNext, called until it finds nothing; `prev` is re-read from the image
    // after each contour because tracing relabels pixels.
    let (mut x, mut y) = (1isize, 1isize);
    'scan: while y < height {
        let mut prev = img.at(x - 1, y);
        while x < width {
            let mut p = 0i8;
            while x < width {
                p = img.at(x, y);
                if p != prev {
                    break;
                }
                x += 1;
            }
            if x >= width {
                break;
            }
            // contourScan for 8-bit images: an outer border starts at 0 -> 1, a hole border at
            // a labelled-or-1 pixel followed by 0 (a right-border label is negative and does not
            // start a hole).
            let is_hole = if prev == 0 && p == 1 {
                Some(false)
            } else if p == 0 && prev >= 1 {
                Some(true)
            } else {
                None
            };
            if let Some(is_hole) = is_hole {
                let start = (x - is_hole as isize, y);
                found.push(fetch_contour(&mut img, start, is_hole));
                // The scanner resumes at x + 1 on the same row with `prev` read from the image.
                x += 1;
                continue 'scan;
            }
            prev = p;
            x += 1;
        }
        x = 1;
        y += 1;
    }
    found.reverse();
    found
}

/// `icvFetchContourEx<schar>` with `nbd = MASK8_NEW` and CHAIN_APPROX_SIMPLE. Points are in
/// unpadded coordinates (the scanner's offset is (-1, -1)).
fn fetch_contour(img: &mut Padded, start: (isize, isize), is_hole: bool) -> Vec<[i32; 2]> {
    let mut pts = Vec::new();
    let step = |p: (isize, isize), s: u8| -> (isize, isize) {
        let d = DELTAS[(s % 8) as usize];
        (p.0 + d.0, p.1 + d.1)
    };
    let i0 = start;
    let mut pt = (start.0 - 1, start.1 - 1);
    let mut s_end: u8 = if is_hole { 0 } else { 4 };
    let mut s = s_end;
    let mut i1;
    loop {
        s = s.wrapping_sub(1) & 7;
        i1 = step(i0, s);
        let v = img.at(i1.0, i1.1);
        if v != 0 || s == s_end {
            break;
        }
    }
    if s == s_end {
        // Single-pixel contour.
        img.set(i0.0, i0.1, RIGHT_LABEL);
        pts.push([pt.0 as i32, pt.1 as i32]);
        return pts;
    }
    let mut i3 = i0;
    let mut prev_s = s ^ 4;
    loop {
        s_end = s;
        s = s.min(15);
        let mut i4 = i3;
        while s < 15 {
            s += 1;
            i4 = step(i3, s);
            if img.at(i4.0, i4.1) != 0 {
                break;
            }
        }
        s &= 7;
        if ((s as i32 - 1) as u32) < (s_end as u32) {
            img.set(i3.0, i3.1, RIGHT_LABEL);
        } else if img.at(i3.0, i3.1) == 1 {
            img.set(i3.0, i3.1, NEW_LABEL);
        }
        if s != prev_s {
            pts.push([pt.0 as i32, pt.1 as i32]);
        }
        prev_s = s;
        let d = DELTAS[s as usize];
        pt = (pt.0 + d.0, pt.1 + d.1);
        if i4 == i0 && i3 == i1 {
            break;
        }
        i3 = i4;
        s = (s + 4) & 7;
    }
    pts
}
