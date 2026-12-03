//! The geometry under rapidocr's `DBPostProcess`, ported from the libraries upstream calls:
//!
//! - `cv2.convexHull` (Sklansky, `convhull.cpp`) and `cv2.minAreaRect` (rotating calipers,
//!   `rotcalipers.cpp`) and `cv2.boxPoints` (`RotatedRect::points`, `types.cpp`), OpenCV 4.14.
//!   The arithmetic follows the C++ types: float where OpenCV uses float, double where it widens.
//!   The x86-64 wheels compile this code without FMA, so nothing here may be fused.
//! - `cv2.fillPoly` (`CollectPolyEdges` + `FillEdgeCollection`, `drawing.cpp`) with 8-connected
//!   edge lines, and `cv2.mean` with a mask.
//! - shapely (GEOS) polygon area and length for the unclip distance.
//! - pyclipper 1.4.0 (Clipper 6.4.2) `PyclipperOffset` with `JT_ROUND`/`ET_CLOSEDPOLYGON`.
//!
//! One part is not a line-by-line port: Clipper cleans the offset polygon with a union
//! (`Clipper::Execute(ctUnion, pftPositive)`), a full scan-line sweep. For the polygons that reach
//! it here (the round-joined outward offset of a convex quadrilateral, which is simple) the union
//! returns the input ring with duplicate and collinear vertices removed, oriented so that
//! Clipper's `Area` is positive, and starting right after the vertex with the smallest y (largest
//! x among ties). [`clipper_union_simple`] reproduces that; it was checked against pyclipper on
//! 100,000 random unclip inputs without a mismatch, and the parity vectors check it again. The
//! start vertex matters: `convexHull` rotates its output to follow the input order, and rotating
//! calipers break area ties by visiting order.

// ---------------------------------------------------------------------------------------------
// convexHull (integer points, clockwise=false, returnPoints=true)
// ---------------------------------------------------------------------------------------------

fn sign(v: i64) -> i32 {
    (v > 0) as i32 - (v < 0) as i32
}

/// `Sklansky_<int, int64>` over `sorted` (points in hull-sort order) from `start` to `end`.
/// Returns the stack of indices into `sorted`.
fn sklansky(sorted: &[[i32; 2]], start: usize, end: usize, nsign: i32, sign2: i32) -> Vec<usize> {
    let incr: isize = if end > start { 1 } else { -1 };
    let (start_i, mut end_i) = (start as isize, end as isize);
    let mut pprev = start_i;
    let mut pcur = pprev + incr;
    let mut pnext = pcur + incr;
    let p = |i: isize| sorted[i as usize];
    if start == end || (p(start_i)[0] == p(end_i)[0] && p(start_i)[1] == p(end_i)[1]) {
        return vec![start];
    }
    let mut stack: Vec<isize> = vec![0; sorted.len() + 3];
    stack[0] = pprev;
    stack[1] = pcur;
    stack[2] = pnext;
    let mut stacksize: usize = 3;
    end_i += incr;
    while pnext != end_i {
        let cury = p(pcur)[1];
        let nexty = p(pnext)[1];
        let by = nexty - cury;
        if sign(by as i64) != nsign {
            let a = [p(pcur)[0] - p(pprev)[0], cury - p(pprev)[1]];
            let b = [p(pnext)[0] - p(pcur)[0], by];
            let convexity = a[1] as i64 * b[0] as i64 - a[0] as i64 * b[1] as i64;
            if sign(convexity) == sign2 && (a[0] != 0 || a[1] != 0) {
                pprev = pcur;
                pcur = pnext;
                pnext += incr;
                stack[stacksize] = pnext;
                stacksize += 1;
            } else if pprev == start_i {
                pcur = pnext;
                stack[1] = pcur;
                pnext += incr;
                stack[2] = pnext;
            } else {
                stack[stacksize - 2] = pnext;
                pcur = pprev;
                pprev = stack[stacksize - 4];
                stacksize -= 1;
            }
        } else {
            pnext += incr;
            stack[stacksize - 1] = pnext;
        }
    }
    stacksize -= 1;
    stack[..stacksize].iter().map(|&i| i as usize).collect()
}

/// `cv::convexHull(points, hull, clockwise=false, returnPoints=true)` for int32 points.
pub fn convex_hull(points: &[[i32; 2]]) -> Vec<[i32; 2]> {
    let total = points.len();
    if total == 0 {
        return Vec::new();
    }
    // std::sort with CHullCmpPoints: x, then y, then address (= input index), a total order, so
    // any correct sort gives the same permutation.
    let mut order: Vec<usize> = (0..total).collect();
    order.sort_by(|&a, &b| (points[a][0], points[a][1], a).cmp(&(points[b][0], points[b][1], b)));
    let sorted: Vec<[i32; 2]> = order.iter().map(|&i| points[i]).collect();
    let (mut miny_ind, mut maxy_ind) = (0usize, 0usize);
    for i in 1..total {
        let y = sorted[i][1];
        if sorted[miny_ind][1] > y {
            miny_ind = i;
        }
        if sorted[maxy_ind][1] < y {
            maxy_ind = i;
        }
    }
    let mut hullbuf: Vec<usize> = Vec::new();
    if sorted[0] == sorted[total - 1] {
        hullbuf.push(0);
    } else {
        // Upper half; with clockwise=false the two stacks swap roles.
        let tl = sklansky(&sorted, 0, maxy_ind, -1, 1);
        let tr = sklansky(&sorted, total - 1, maxy_ind, -1, -1);
        let (tl, tr) = (tr, tl);
        let (tl_count, tr_count) = (tl.len(), tr.len());
        for &v in tl.iter().take(tl_count.saturating_sub(1)) {
            hullbuf.push(v);
        }
        for i in (1..tr_count).rev() {
            hullbuf.push(tr[i]);
        }
        let stop_idx: isize = if tr_count > 2 {
            tr[1] as isize
        } else if tl_count > 2 {
            tl[tl_count - 2] as isize
        } else {
            -1
        };
        // Lower half (no swap for clockwise=false).
        let bl = sklansky(&sorted, 0, miny_ind, 1, -1);
        let br = sklansky(&sorted, total - 1, miny_ind, 1, 1);
        let (mut bl_count, mut br_count) = (bl.len(), br.len());
        if stop_idx >= 0 {
            let check_idx: isize = if bl_count > 2 {
                bl[1] as isize
            } else if bl_count + br_count > 2 {
                br[2 - bl_count] as isize
            } else {
                -1
            };
            if check_idx == stop_idx || (check_idx >= 0 && sorted[check_idx as usize] == sorted[stop_idx as usize]) {
                // All points on one line: the lower half mirrors the upper one.
                bl_count = bl_count.min(2);
                br_count = br_count.min(2);
            }
        }
        for &v in bl.iter().take(bl_count.saturating_sub(1)) {
            hullbuf.push(v);
        }
        for i in (1..br_count).rev() {
            hullbuf.push(br[i]);
        }
        // Back to input indices, then rotate so the indices ascend or descend when they can.
        for v in hullbuf.iter_mut() {
            *v = order[*v];
        }
        let nout = hullbuf.len();
        if nout >= 3 {
            let (mut min_idx, mut max_idx, mut lt) = (0usize, 0usize, 0usize);
            for i in 1..nout {
                let idx = hullbuf[i];
                lt += (hullbuf[i - 1] < idx) as usize;
                if lt > 1 && lt as isize <= i as isize - 2 {
                    break;
                }
                if idx < hullbuf[min_idx] {
                    min_idx = i;
                }
                if idx > hullbuf[max_idx] {
                    max_idx = i;
                }
            }
            let mmdist = (max_idx as isize - min_idx as isize).unsigned_abs();
            if (mmdist == 1 || mmdist == nout - 1) && (lt <= 1 || lt >= nout - 2) {
                let ascending = (max_idx + 1) % nout == min_idx;
                let i0 = if ascending { min_idx } else { max_idx };
                if i0 > 0 {
                    let mut tmp = vec![0usize; nout];
                    let mut j = i0;
                    let mut i = 0;
                    while i < nout {
                        let curr = hullbuf[j];
                        tmp[i] = curr;
                        let next_j = if j + 1 < nout { j + 1 } else { 0 };
                        let next_idx = hullbuf[next_j];
                        if i < nout - 1 && ascending != (curr < next_idx) {
                            break;
                        }
                        j = next_j;
                        i += 1;
                    }
                    if i == nout {
                        hullbuf = tmp;
                    }
                }
            }
        }
        return hullbuf.iter().map(|&i| points[i]).collect();
    }
    hullbuf.iter().map(|&i| sorted[i]).collect()
}

// ---------------------------------------------------------------------------------------------
// minAreaRect / boxPoints
// ---------------------------------------------------------------------------------------------

/// `cv::RotatedRect` as returned by `cv2.minAreaRect`: ((cx, cy), (w, h), angle in degrees).
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct RotatedRect {
    pub center: [f32; 2],
    pub size: [f32; 2],
    pub angle: f32,
}

fn first_vec_is_right(v1: [f32; 2], v2: [f32; 2]) -> bool {
    // rotate90CW(v1) = (v1.y, -v1.x)
    let t = [v1[1], -v1[0]];
    t[0] * v2[0] + t[1] * v2[1] < 0.0
}

/// `rotatingCalipers(points, n, orientation=1, CALIPERS_MINAREARECT)`: corner, width vector and
/// height vector.
fn rotating_calipers(pts: &[[f32; 2]]) -> [[f32; 2]; 3] {
    let n = pts.len();
    let mut minarea = f32::MAX;
    let mut vect = vec![[0f32; 2]; n];
    let mut inv_len = vec![0f32; n];
    let (mut left, mut bottom, mut right, mut top) = (0usize, 0usize, 0usize, 0usize);
    let mut pt0 = pts[0];
    let (mut left_x, mut right_x, mut top_y, mut bottom_y) = (pt0[0], pt0[0], pt0[1], pt0[1]);
    for i in 0..n {
        if pt0[0] < left_x {
            left_x = pt0[0];
            left = i;
        }
        if pt0[0] > right_x {
            right_x = pt0[0];
            right = i;
        }
        if pt0[1] > top_y {
            top_y = pt0[1];
            top = i;
        }
        if pt0[1] < bottom_y {
            bottom_y = pt0[1];
            bottom = i;
        }
        let pt = pts[if i + 1 < n { i + 1 } else { 0 }];
        let dx = (pt[0] - pt0[0]) as f64;
        let dy = (pt[1] - pt0[1]) as f64;
        vect[i] = [dx as f32, dy as f32];
        inv_len[i] = (1.0 / (dx * dx + dy * dy).sqrt()) as f32;
        pt0 = pt;
    }
    // The calipers start from base (orientation, 0) = (1, 0); every iteration overwrites it.
    let (mut base_a, mut base_b): (f32, f32);
    let mut seq = [bottom, right, top, left];
    // buffer[0]=seq[3], [1]=base_a, [2]=width, [3]=base_b, [4]=height, [5]=seq[0]
    let mut best = (0usize, 0f32, 0f32, 0f32, 0f32, 0usize);
    for _ in 0..n {
        let v0 = vect[seq[0]];
        let v1 = vect[seq[1]];
        let v2 = vect[seq[2]];
        let v3 = vect[seq[3]];
        let rot = [v0, [v1[1], -v1[0]], [-v2[0], -v2[1]], [-v3[1], v3[0]]];
        let mut main_element = 0usize;
        for i in 1..4 {
            if first_vec_is_right(rot[i], rot[main_element]) {
                main_element = i;
            }
        }
        let pindex = seq[main_element];
        let lead_x = vect[pindex][0] * inv_len[pindex];
        let lead_y = vect[pindex][1] * inv_len[pindex];
        match main_element {
            0 => {
                base_a = lead_x;
                base_b = lead_y;
            }
            1 => {
                base_a = lead_y;
                base_b = -lead_x;
            }
            2 => {
                base_a = -lead_x;
                base_b = -lead_y;
            }
            _ => {
                base_a = -lead_y;
                base_b = lead_x;
            }
        }
        seq[main_element] += 1;
        if seq[main_element] == n {
            seq[main_element] = 0;
        }
        let dx = pts[seq[1]][0] - pts[seq[3]][0];
        let dy = pts[seq[1]][1] - pts[seq[3]][1];
        let width = dx * base_a + dy * base_b;
        let dx = pts[seq[2]][0] - pts[seq[0]][0];
        let dy = pts[seq[2]][1] - pts[seq[0]][1];
        let height = -dx * base_b + dy * base_a;
        let area = width * height;
        if area <= minarea {
            minarea = area;
            best = (seq[3], base_a, width, base_b, height, seq[0]);
        }
    }
    let (i_left, a1, width, b1, height, i_bottom) = best;
    let a2 = -b1;
    let b2 = a1;
    let c1 = a1 * pts[i_left][0] + pts[i_left][1] * b1;
    let c2 = a2 * pts[i_bottom][0] + pts[i_bottom][1] * b2;
    let idet = 1.0f32 / (a1 * b2 - a2 * b1);
    let px = (c1 * b2 - c2 * b1) * idet;
    let py = (a1 * c2 - a2 * c1) * idet;
    [[px, py], [a1 * width, b1 * width], [a2 * height, b2 * height]]
}

/// `cv2.minAreaRect` for int32 points (`np.int64` input is converted to int32 by the binding).
pub fn min_area_rect(points: &[[i32; 2]]) -> RotatedRect {
    let hull = convex_hull(points);
    let h: Vec<[f32; 2]> = hull.iter().map(|p| [p[0] as f32, p[1] as f32]).collect();
    let n = h.len();
    let mut angle: f64 = -std::f64::consts::PI / 2.0;
    let mut rect = RotatedRect { center: [0.0, 0.0], size: [0.0, 0.0], angle: 0.0 };
    if n > 2 {
        let out = rotating_calipers(&h);
        rect.center[0] = out[0][0] + (out[1][0] + out[2][0]) * 0.5;
        rect.center[1] = out[0][1] + (out[1][1] + out[2][1]) * 0.5;
        rect.size[0] = (out[2][0] as f64 * out[2][0] as f64 + out[2][1] as f64 * out[2][1] as f64).sqrt() as f32;
        rect.size[1] = (out[1][0] as f64 * out[1][0] as f64 + out[1][1] as f64 * out[1][1] as f64).sqrt() as f32;
        if out[1][0] == 0.0 && out[1][1] > 0.0 {
            rect.size.swap(0, 1);
        } else {
            angle = -(out[1][0] as f64).atan2(out[1][1] as f64);
        }
    } else if n == 2 {
        rect.center[0] = (h[0][0] + h[1][0]) * 0.5;
        rect.center[1] = (h[0][1] + h[1][1]) * 0.5;
        let dx = (h[0][0] - h[1][0]) as f64;
        let dy = (h[0][1] - h[1][1]) as f64;
        rect.size[0] = 0.0;
        rect.size[1] = (dx * dx + dy * dy).sqrt() as f32;
        if dx == 0.0 {
            rect.size.swap(0, 1);
        } else if dy < 0.0 {
            angle = dy.atan2(dx);
            rect.size.swap(0, 1);
        } else if dy > 0.0 {
            angle = -dx.atan2(dy);
        }
    } else if n == 1 {
        rect.center = h[0];
    }
    rect.angle = (angle * 180.0 / std::f64::consts::PI) as f32;
    rect
}

/// `cv2.boxPoints(rect)` (`RotatedRect::points`).
pub fn box_points(r: &RotatedRect) -> [[f32; 2]; 4] {
    let angle = r.angle as f64 * std::f64::consts::PI / 180.0;
    let b = angle.cos() as f32 * 0.5f32;
    let a = angle.sin() as f32 * 0.5f32;
    let (w, h) = (r.size[0], r.size[1]);
    let (cx, cy) = (r.center[0], r.center[1]);
    let ah = a * h;
    let aw = a * w;
    let bh = b * h;
    let bw = b * w;
    [
        [cx - ah - bw, cy + bh - aw],
        [cx + ah - bw, cy - bh - aw],
        [cx + ah + bw, cy - bh + aw],
        [cx - ah + bw, cy + bh + aw],
    ]
}

// ---------------------------------------------------------------------------------------------
// fillPoly (one polygon, LINE_8, shift 0) and cv2.mean with a mask
// ---------------------------------------------------------------------------------------------

const XY_SHIFT: i64 = 16;
const XY_ONE: i64 = 1 << XY_SHIFT;

/// `clipLine(Size2l, Point2l&, Point2l&)`, including its partial updates when it fails.
fn clip_line(w: i64, h: i64, p1: &mut [i64; 2], p2: &mut [i64; 2]) -> bool {
    let right = w - 1;
    let bottom = h - 1;
    if w <= 0 || h <= 0 {
        return false;
    }
    let code = |p: &[i64; 2]| -> i32 { (p[0] < 0) as i32 + (p[0] > right) as i32 * 2 + (p[1] < 0) as i32 * 4 + (p[1] > bottom) as i32 * 8 };
    let mut c1 = code(p1);
    let mut c2 = code(p2);
    if (c1 & c2) == 0 && (c1 | c2) != 0 {
        if c1 & 12 != 0 {
            let a = if c1 < 8 { 0 } else { bottom };
            p1[0] += ((a - p1[1]) as f64 * (p2[0] - p1[0]) as f64 / (p2[1] - p1[1]) as f64) as i64;
            p1[1] = a;
            c1 = (p1[0] < 0) as i32 + (p1[0] > right) as i32 * 2;
        }
        if c2 & 12 != 0 {
            let a = if c2 < 8 { 0 } else { bottom };
            p2[0] += ((a - p2[1]) as f64 * (p2[0] - p1[0]) as f64 / (p2[1] - p1[1]) as f64) as i64;
            p2[1] = a;
            c2 = (p2[0] < 0) as i32 + (p2[0] > right) as i32 * 2;
        }
        if (c1 & c2) == 0 && (c1 | c2) != 0 {
            if c1 != 0 {
                let a = if c1 == 1 { 0 } else { right };
                p1[1] += ((a - p1[0]) as f64 * (p2[1] - p1[1]) as f64 / (p2[0] - p1[0]) as f64) as i64;
                p1[0] = a;
                c1 = 0;
            }
            if c2 != 0 {
                let a = if c2 == 1 { 0 } else { right };
                p2[1] += ((a - p2[0]) as f64 * (p2[1] - p1[1]) as f64 / (p2[0] - p1[0]) as f64) as i64;
                p2[0] = a;
                c2 = 0;
            }
        }
    }
    (c1 | c2) == 0
}

/// A u8 mask image for the polygon rasteriser.
pub struct Mask {
    pub w: usize,
    pub h: usize,
    pub data: Vec<u8>,
}

impl Mask {
    pub fn new(w: usize, h: usize) -> Self {
        Mask { w, h, data: vec![0; w * h] }
    }
}

/// `Line(img, pt1, pt2, color, 8)` through `LineIterator(..., leftToRight=true)`.
fn draw_line(img: &mut Mask, p1: [i64; 2], p2: [i64; 2]) {
    let (w, h) = (img.w as i64, img.h as i64);
    // Line takes cv::Point, so the coordinates pass through int.
    let mut a = [p1[0] as i32 as i64, p1[1] as i32 as i64];
    let mut b = [p2[0] as i32 as i64, p2[1] as i32 as i64];
    let outside = |p: &[i64; 2]| p[0] < 0 || p[0] >= w || p[1] < 0 || p[1] >= h;
    if (outside(&a) || outside(&b)) && !clip_line(w, h, &mut a, &mut b) {
        return;
    }
    let (mut dx, mut dy) = ((b[0] - a[0]) as i32, (b[1] - a[1]) as i32);
    let (mut delta_x, mut delta_y) = (1i32, 1i32);
    if dx < 0 {
        dx = -dx;
        dy = -dy;
        a = b;
    }
    if dy < 0 {
        dy = -dy;
        delta_y = -1;
    }
    let vert = dy > dx;
    if vert {
        std::mem::swap(&mut dx, &mut dy);
        std::mem::swap(&mut delta_x, &mut delta_y);
    }
    let mut err = dx - (dy + dy);
    let plus_delta = dx + dx;
    let minus_delta = -(dy + dy);
    let (mut minus_shift, mut plus_shift, mut minus_step, mut plus_step) = (delta_x, 0i32, 0i32, delta_y);
    let count = dx + 1;
    if vert {
        std::mem::swap(&mut plus_step, &mut plus_shift);
        std::mem::swap(&mut minus_step, &mut minus_shift);
    }
    let (mut x, mut y) = (a[0] as i32, a[1] as i32);
    for _ in 0..count {
        img.data[y as usize * img.w + x as usize] = 1;
        let mask = if err < 0 { -1 } else { 0 };
        err += minus_delta + (plus_delta & mask);
        x += minus_shift + (plus_shift & mask);
        y += minus_step + (plus_step & mask);
    }
}

#[derive(Clone, Copy)]
struct PolyEdge {
    y0: i32,
    y1: i32,
    x: i64,
    dx: i64,
}

/// `cv2.fillPoly(mask, [pts], 1)` for one integer polygon (LINE_8, shift 0, no offset).
pub fn fill_poly(img: &mut Mask, pts: &[[i64; 2]]) {
    let count = pts.len();
    if count == 0 {
        return;
    }
    let mut edges: Vec<PolyEdge> = Vec::with_capacity(count + 1);
    let shifted = |p: [i64; 2]| [p[0] << XY_SHIFT, p[1]];
    let mut pt0 = shifted(pts[count - 1]);
    for &raw in pts {
        let pt1 = shifted(raw);
        let mut t0 = [(pt0[0] + (XY_ONE >> 1)) >> XY_SHIFT, pt0[1]];
        let mut t1 = [(pt1[0] + (XY_ONE >> 1)) >> XY_SHIFT, pt1[1]];
        draw_line(img, t0, t1);
        let (mut pt0c, mut pt1c) = (pt0, pt1);
        let (w, h) = (img.w as i64, img.h as i64);
        let out = |v: i64, lim: i64| (v as u64) >= lim as u64;
        if out(t0[0], w) || out(t1[0], w) || out(t0[1], h) || out(t1[1], h) {
            clip_line(w, h, &mut t0, &mut t1);
            if t0[1] != t1[1] {
                pt0c[1] = t0[1];
                pt1c[1] = t1[1];
            }
        }
        pt0c[0] = t0[0] << XY_SHIFT;
        pt1c[0] = t1[0] << XY_SHIFT;
        if pt0[1] != pt1[1] {
            let dx = (pt1c[0] - pt0c[0]) / (pt1c[1] - pt0c[1]);
            let edge = if pt0[1] < pt1[1] {
                PolyEdge { y0: pt0[1] as i32, y1: pt1[1] as i32, x: pt0c[0] + (pt0[1] - pt0c[1]) * dx, dx }
            } else {
                PolyEdge { y0: pt1[1] as i32, y1: pt0[1] as i32, x: pt1c[0] + (pt1[1] - pt1c[1]) * dx, dx }
            };
            edges.push(edge);
        }
        pt0 = pt1;
    }
    fill_edge_collection(img, edges);
}

/// `FillEdgeCollection`: scan-line fill of the active edge list.
fn fill_edge_collection(img: &mut Mask, edges: Vec<PolyEdge>) {
    let total = edges.len();
    if total < 2 {
        return;
    }
    let (w, h) = (img.w as i64, img.h as i64);
    let (mut y_max, mut y_min) = (i32::MIN, i32::MAX);
    let (mut x_max, mut x_min) = (-1i64, i64::MAX);
    for e in &edges {
        let x1 = e.x + (e.y1 - e.y0) as i64 * e.dx;
        y_min = y_min.min(e.y0);
        y_max = y_max.max(e.y1);
        x_min = x_min.min(e.x).min(x1);
        x_max = x_max.max(e.x).max(x1);
    }
    if y_max < 0 || y_min as i64 >= h || x_max < 0 || x_min >= (w << XY_SHIFT) {
        return;
    }
    // edges by y0, then x, then dx
    let mut order: Vec<usize> = (0..total).collect();
    order.sort_by_key(|&i| (edges[i].y0, edges[i].x, edges[i].dx));
    const NONE: usize = usize::MAX;
    // Nodes 0..total are the sorted edges, `total` is the end sentinel (y0 = INT_MAX) and
    // `head` is the list head (`tmp`).
    let head = total + 1;
    let mut y0: Vec<i32> = order.iter().map(|&i| edges[i].y0).collect();
    let mut y1: Vec<i32> = order.iter().map(|&i| edges[i].y1).collect();
    let mut x: Vec<i64> = order.iter().map(|&i| edges[i].x).collect();
    let mut dx: Vec<i64> = order.iter().map(|&i| edges[i].dx).collect();
    y0.extend([i32::MAX, i32::MAX]);
    y1.extend([0, 0]);
    x.extend([0, 0]);
    dx.extend([0, 0]);
    let mut next = vec![NONE; total + 2];
    let delta = XY_ONE - 1;
    let mut i = 0usize;
    let mut e = 0usize;
    let y_max = y_max.min(img.h as i32);
    let mut y = y0[e];
    while y < y_max {
        let mut draw = false;
        let clipline = y < 0;
        let mut prelast = head;
        let mut last = next[head];
        while last != NONE || y0[e] == y {
            if last != NONE && y1[last] == y {
                next[prelast] = next[last];
                last = next[last];
                continue;
            }
            let keep_prelast = prelast;
            if last != NONE && (y0[e] > y || x[last] < x[e]) {
                prelast = last;
                last = next[last];
            } else if i < total {
                next[prelast] = e;
                next[e] = last;
                prelast = e;
                i += 1;
                e = i;
            } else {
                break;
            }
            if draw {
                if !clipline {
                    let (x1, x2) = if x[keep_prelast] > x[prelast] {
                        (((x[prelast] + delta) >> XY_SHIFT) as i32, (x[keep_prelast] >> XY_SHIFT) as i32)
                    } else {
                        (((x[keep_prelast] + delta) >> XY_SHIFT) as i32, (x[prelast] >> XY_SHIFT) as i32)
                    };
                    if (x1 as i64) < w && x2 >= 0 {
                        let x1 = x1.max(0) as usize;
                        let x2 = (x2 as i64).min(w - 1) as usize;
                        let row = y as usize * img.w;
                        for px in x1..=x2 {
                            img.data[row + px] = 1;
                        }
                    }
                }
                x[keep_prelast] += dx[keep_prelast];
                x[prelast] += dx[prelast];
            }
            draw = !draw;
        }
        // Bubble sort of the active list by x.
        let mut keep_prelast = NONE;
        loop {
            let mut prelast = head;
            let mut last = next[head];
            let mut last_exchange = NONE;
            while last != keep_prelast && last != NONE && next[last] != NONE {
                let te = next[last];
                if x[last] > x[te] {
                    next[prelast] = te;
                    next[last] = next[te];
                    next[te] = last;
                    prelast = te;
                    last_exchange = prelast;
                } else {
                    prelast = last;
                    last = te;
                }
            }
            if last_exchange == NONE {
                break;
            }
            keep_prelast = last_exchange;
            if keep_prelast == next[head] || keep_prelast == head {
                break;
            }
        }
        y += 1;
    }
}

/// `cv2.mean(bitmap[y0:y0+mh, x0:x0+mw], mask)[0]`: a sequential double sum over the masked
/// pixels in row order, times `1/count`.
pub fn masked_mean(bitmap: ndarray::ArrayView2<f32>, x0: usize, y0: usize, mask: &Mask) -> f64 {
    let mut s = 0f64;
    let mut nz = 0usize;
    for my in 0..mask.h {
        for mx in 0..mask.w {
            if mask.data[my * mask.w + mx] != 0 {
                s += bitmap[[y0 + my, x0 + mx]] as f64;
                nz += 1;
            }
        }
    }
    if nz == 0 {
        0.0
    } else {
        s * (1.0 / nz as f64)
    }
}

// ---------------------------------------------------------------------------------------------
// shapely area / length
// ---------------------------------------------------------------------------------------------

/// `Polygon(box).area * ratio / Polygon(box).length` with GEOS's formulas: `Area::ofRingSigned`
/// (shoelace with x shifted by the first x) and `Length::ofLine` over the closed ring.
pub fn unclip_distance(quad: &[[f32; 2]; 4], ratio: f64) -> f64 {
    let ring: Vec<[f64; 2]> = quad.iter().chain(std::iter::once(&quad[0])).map(|p| [p[0] as f64, p[1] as f64]).collect();
    let n = ring.len();
    let x0 = ring[0][0];
    let mut sum = 0f64;
    for i in 1..n - 1 {
        let x = ring[i][0] - x0;
        let y1 = ring[i + 1][1];
        let y2 = ring[i - 1][1];
        sum += x * (y2 - y1);
    }
    let area = (sum / 2.0).abs();
    let mut length = 0f64;
    for i in 1..n {
        let dx = ring[i][0] - ring[i - 1][0];
        let dy = ring[i][1] - ring[i - 1][1];
        length += (dx * dx + dy * dy).sqrt();
    }
    area * ratio / length
}

// ---------------------------------------------------------------------------------------------
// Clipper 6.4.2 offsetting
// ---------------------------------------------------------------------------------------------

/// Clipper's `Round`: half away from zero, then a C cast.
fn cround(v: f64) -> i64 {
    if v < 0.0 {
        (v - 0.5) as i64
    } else {
        (v + 0.5) as i64
    }
}

/// Clipper's `Area` (positive for its "outer" orientation).
fn clipper_area(p: &[[i64; 2]]) -> f64 {
    let n = p.len();
    if n < 3 {
        return 0.0;
    }
    let mut a = 0f64;
    let mut j = n - 1;
    for i in 0..n {
        a += (p[j][0] as f64 + p[i][0] as f64) * (p[j][1] as f64 - p[i][1] as f64);
        j = i;
    }
    -a * 0.5
}

fn unit_normal(p1: [i64; 2], p2: [i64; 2]) -> [f64; 2] {
    if p1 == p2 {
        return [0.0, 0.0];
    }
    let mut dx = (p2[0] - p1[0]) as f64;
    let mut dy = (p2[1] - p1[1]) as f64;
    let f = 1.0 * 1.0 / (dx * dx + dy * dy).sqrt();
    dx *= f;
    dy *= f;
    [dy, -dx]
}

fn slopes_equal(a: [i64; 2], b: [i64; 2], c: [i64; 2]) -> bool {
    // Small coordinates: the 64-bit products cannot overflow, so Clipper's Int128 branch agrees.
    (a[1] - b[1]) * (b[0] - c[0]) == (a[0] - b[0]) * (b[1] - c[1])
}

/// `PyclipperOffset(); AddPath(path, JT_ROUND, ET_CLOSEDPOLYGON); Execute(delta)` for one closed
/// path with `delta > 0`, MiterLimit 2 and ArcTolerance 0.25 (the defaults). Returns the result
/// polygons (normally one).
pub fn clipper_offset_round(path: &[[i64; 2]], delta: f64) -> Vec<Vec<[i64; 2]>> {
    // AddPath: drop a closing duplicate and consecutive duplicates.
    if path.is_empty() {
        return Vec::new();
    }
    let mut high = path.len() - 1;
    while high > 0 && path[0] == path[high] {
        high -= 1;
    }
    let mut src: Vec<[i64; 2]> = vec![path[0]];
    for &p in &path[1..=high] {
        if *src.last().unwrap() != p {
            src.push(p);
        }
    }
    if src.len() < 3 {
        return Vec::new();
    }
    // FixOrientations: a single closed polygon is reversed when its orientation is negative.
    if clipper_area(&src) < 0.0 {
        src.reverse();
    }
    if delta.abs() < 1.0e-20 {
        return clipper_union_simple(&src).into_iter().collect();
    }
    // DoOffset
    const DEF_ARC_TOLERANCE: f64 = 0.25;
    let arc_tolerance = 0.25f64;
    let y = if arc_tolerance > delta.abs() * DEF_ARC_TOLERANCE { delta.abs() * DEF_ARC_TOLERANCE } else { arc_tolerance };
    let mut steps = std::f64::consts::PI / (1.0 - y / delta.abs()).acos();
    if steps > delta.abs() * std::f64::consts::PI {
        steps = delta.abs() * std::f64::consts::PI;
    }
    let two_pi = std::f64::consts::PI * 2.0;
    let m_sin = (two_pi / steps).sin();
    let m_cos = (two_pi / steps).cos();
    let steps_per_rad = steps / two_pi;
    let len = src.len();
    let mut normals: Vec<[f64; 2]> = (0..len - 1).map(|j| unit_normal(src[j], src[j + 1])).collect();
    normals.push(unit_normal(src[len - 1], src[0]));
    let mut dest: Vec<[i64; 2]> = Vec::new();
    let mut k = len - 1;
    for j in 0..len {
        // OffsetPoint
        let mut sin_a = normals[k][0] * normals[j][1] - normals[j][0] * normals[k][1];
        let s = src[j];
        let (sx, sy) = (s[0] as f64, s[1] as f64);
        if (sin_a * delta).abs() < 1.0 {
            let cos_a = normals[k][0] * normals[j][0] + normals[j][1] * normals[k][1];
            if cos_a > 0.0 {
                dest.push([cround(sx + normals[k][0] * delta), cround(sy + normals[k][1] * delta)]);
                continue;
            }
        } else if sin_a > 1.0 {
            sin_a = 1.0;
        } else if sin_a < -1.0 {
            sin_a = -1.0;
        }
        if sin_a * delta < 0.0 {
            dest.push([cround(sx + normals[k][0] * delta), cround(sy + normals[k][1] * delta)]);
            dest.push(s);
            dest.push([cround(sx + normals[j][0] * delta), cround(sy + normals[j][1] * delta)]);
        } else {
            // DoRound
            let a = sin_a.atan2(normals[k][0] * normals[j][0] + normals[k][1] * normals[j][1]);
            let n_steps = (cround(steps_per_rad * a.abs()) as i32).max(1);
            let (mut x, mut yv) = (normals[k][0], normals[k][1]);
            for _ in 0..n_steps {
                dest.push([cround(sx + x * delta), cround(sy + yv * delta)]);
                let x2 = x;
                x = x * m_cos - m_sin * yv;
                yv = x2 * m_sin + yv * m_cos;
            }
            dest.push([cround(sx + normals[j][0] * delta), cround(sy + normals[j][1] * delta)]);
        }
        k = j;
    }
    clipper_union_simple(&dest).into_iter().collect()
}

/// The union clean-up for a simple polygon: `ClipperBase::AddPath`'s removal of duplicate
/// vertices and collinear edges (same loop, same removal order), then the orientation and start
/// vertex the sweep produces (see the module note).
fn clipper_union_simple(poly: &[[i64; 2]]) -> Option<Vec<[i64; 2]>> {
    let n = poly.len();
    if n < 3 {
        return None;
    }
    let mut next: Vec<usize> = (1..=n).map(|i| i % n).collect();
    let mut prev: Vec<usize> = (0..n).map(|i| (i + n - 1) % n).collect();
    let remove = |e: usize, next: &mut Vec<usize>, prev: &mut Vec<usize>| -> usize {
        let (p, q) = (prev[e], next[e]);
        next[p] = q;
        prev[q] = p;
        q
    };
    let mut e = 0usize;
    let mut start = 0usize;
    let mut stop = 0usize;
    loop {
        if poly[e] == poly[next[e]] {
            if next[e] == e {
                break;
            }
            if e == start {
                start = next[e];
            }
            e = remove(e, &mut next, &mut prev);
            stop = e;
            continue;
        }
        if prev[e] == next[e] {
            break;
        } else if slopes_equal(poly[prev[e]], poly[e], poly[next[e]]) {
            if e == start {
                start = next[e];
            }
            e = remove(e, &mut next, &mut prev);
            e = prev[e];
            stop = e;
            continue;
        }
        e = next[e];
        if e == stop {
            break;
        }
    }
    let _ = start;
    let mut ring = Vec::new();
    let first = e;
    loop {
        ring.push(poly[e]);
        e = next[e];
        if e == first {
            break;
        }
    }
    if ring.len() < 3 {
        return None;
    }
    if clipper_area(&ring) < 0.0 {
        ring.reverse();
    }
    let min_y = ring.iter().map(|p| p[1]).min().unwrap();
    let max_x = ring.iter().filter(|p| p[1] == min_y).map(|p| p[0]).max().unwrap();
    let idx = ring.iter().position(|p| p[1] == min_y && p[0] == max_x).unwrap();
    ring.rotate_left(idx + 1);
    Some(ring)
}
