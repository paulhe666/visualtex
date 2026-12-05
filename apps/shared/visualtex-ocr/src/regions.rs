//! VisualTeX: captures with two polarities, before anything else reads them. The rest of the pipeline (and
//! the models) assume one background for the whole capture: dark ink on light paper, or a dark capture that
//! the polarity step turns light. A dark box with light ink on a light page (a dark-mode formula pasted
//! into a document, a code block, a tilted screenshot of one), or a light image inside a dark app, breaks
//! that: the global polarity rule cannot invert one part without the other, and the box's border is read as
//! a frame (`\fbox{..}`). Two steps, measured on the dark-box bench (162 captures: narrow/medium/wide
//! frames, grey boxes, tilted, off centre, light insets, a page with a dark box; v93 9 right, v94 111 on
//! the CPU and 108 on the GPU, the user's two captures both right) and the dirty bench (69 -> 84); the
//! colour bench keeps 100; mixed, Kardar, small and edge stay byte-identical.
//!
//! 1. [`content_region`] (mathcraft_ocr 0.3.5 `image.content_region`): a uniform frame around a rectangular
//!    canvas clearly darker or lighter than it -> the capture is cut down to the canvas, frame and all gone;
//!    only an empty frame (no ink outside the canvas).
//! 2. [`invert_dark_regions`]: what still has two polarities (a tilted box, a page with a dark box under
//!    its text): every large uniform dark region is inverted with the small holes inside it (its letters
//!    with their counters), and the band along its outer contour becomes paper (a region's outline is no
//!    ink). Only when what stays is light paper: a gradient that only partly counts as dark is left whole.

use ndarray::Array3;

/// Grey (mean of the channels) below this is dark for [`invert_dark_regions`].
const DARK: f32 = 110.0;
/// A dark region covers at least this share of the capture ...
const REGION_AREA: f64 = 0.04;
/// ... fills at least this share of its bounding box ...
const REGION_FILL: f64 = 0.5;
/// ... and is uniform (grey spread at most this).
const REGION_SPREAD: f64 = 28.0;
/// A light hole inside a region is one of its letters when smaller than this share of the capture and
/// under half the region's height.
const LETTER_AREA: f64 = 0.02;
/// The capture keeps at least this share of light area outside the inverted parts (two polarities) ...
const LIGHT_LEFT: f64 = 0.04;
/// ... and what stays is light paper: its median grey reaches this (a gradient or mid-tone slide that only
/// partly falls under [`DARK`] has no paper outside its dark part and is left whole).
const PAPER: u8 = 160;
/// A pixel of a screenshot frame this far from the frame's grey is ink: the frame is not empty.
const FRAME_INK: f64 = 48.0;
/// Half-width of the band painted as paper along a region's outer contour.
const OUTLINE: usize = 2;

fn gray_at(rgb: &Array3<u8>, y: usize, x: usize) -> u8 {
    let v = 0.299 * rgb[[y, x, 0]] as f32 + 0.587 * rgb[[y, x, 1]] as f32 + 0.114 * rgb[[y, x, 2]] as f32;
    (v + 0.5).min(255.0) as u8
}

/// mathcraft_ocr 0.3.5 `image.content_region`: an inset rectangular canvas bounded by a uniform screenshot
/// frame, as (left, top, right, bottom); the whole image when there is none.
pub fn content_region(rgb: &Array3<u8>) -> (usize, usize, usize, usize) {
    let (height, width, _) = rgb.dim();
    let whole = (0, 0, width, height);
    if height.min(width) < 32 {
        return whole;
    }
    let gray: Vec<u8> = (0..height).flat_map(|y| (0..width).map(move |x| (y, x))).map(|(y, x)| gray_at(rgb, y, x)).collect();
    let g = |y: usize, x: usize| gray[y * width + x];
    let mut edges: Vec<u8> = (0..width).map(|x| g(0, x)).chain((0..width).map(|x| g(height - 1, x))).collect();
    edges.extend((0..height).map(|y| g(y, 0)));
    edges.extend((0..height).map(|y| g(y, width - 1)));
    let outer = median(&edges);
    if share(&edges, |v| (v as f64 - outer).abs() <= 8.0) < 0.98 {
        return whole;
    }
    if outer > 70.0 && outer < 185.0 {
        return whole;
    }
    let center: Vec<u8> = (height / 4..3 * height / 4).flat_map(|y| (width / 4..3 * width / 4).map(move |x| (y, x))).map(|(y, x)| g(y, x)).collect();
    let inner = median(&center);
    if (inner - outer).abs() < 84.0 {
        return whole;
    }
    let midpoint = ((inner + outer) / 2.0).round() as i32;
    let mask: Vec<bool> = gray.iter().map(|&v| if inner > outer { v as i32 >= midpoint } else { v as i32 <= midpoint }).collect();
    let (labels, comps) = label(&mask, width, height, true);
    let _ = labels;
    // the largest component; on ties the first (numpy's max over stats rows keeps the first)
    let Some(best) = comps.iter().fold(None, |acc: Option<&Comp>, c| match acc { Some(b) if b.area >= c.area => Some(b), _ => Some(c) }) else { return whole };
    let (x, y, right, bottom, area) = (best.x1, best.y1, best.x2 + 1, best.y2 + 1, best.area);
    let (w, h) = (right - x, bottom - y);
    if x.min(y).min(width - right).min(height - bottom) < 4
        || !(0.24..=0.88).contains(&((w * h) as f64 / (width * height) as f64))
        || (w as f64) < width as f64 * 0.52
        || (h as f64) < height as f64 * 0.31
        || (area as f64) < 0.76 * (w * h) as f64
    {
        return whole;
    }
    let mut outside: Vec<u8> = Vec::new();
    for yy in 0..height {
        for xx in 0..width {
            if yy < y || yy >= bottom || xx < x || xx >= right {
                outside.push(g(yy, xx));
            }
        }
    }
    if share(&outside, |v| (v as f64 - outer).abs() <= 10.0) < 0.98 {
        return whole;
    }
    // VisualTeX: a frame is empty. Ink outside the canvas (page text above a dark box) keeps the whole
    // capture; 0.3.5's 98 % alone cut such text away. The ring next to the canvas (anti-aliasing, JPEG
    // ringing) is not counted.
    let ring = 3;
    let mut ink = 0usize;
    for yy in 0..height {
        for xx in 0..width {
            let near = yy + ring >= y && yy < bottom + ring && xx + ring >= x && xx < right + ring;
            if !near && (g(yy, xx) as f64 - outer).abs() > FRAME_INK {
                ink += 1;
            }
        }
    }
    if ink as f64 > (outside.len() as f64 * 0.0005).max(20.0) {
        return whole;
    }
    let inset = 3.min(1.max(h.min(w) / 28));
    let (cx1, cy1, cx2, cy2) = (x + inset, y + inset, right - inset, bottom - inset);
    if cx2 <= cx1 || cy2 <= cy1 {
        return whole;
    }
    let m = |yy: usize, xx: usize| mask[yy * width + xx];
    let canvas_n = (cy2 - cy1) * (cx2 - cx1);
    let filled = (cy1..cy2).flat_map(|yy| (cx1..cx2).map(move |xx| (yy, xx))).filter(|&(yy, xx)| m(yy, xx)).count();
    let holes = 1.0 - filled as f64 / canvas_n as f64;
    if !(0.004..=0.26).contains(&holes) {
        return whole;
    }
    let line = |n: usize, f: &dyn Fn(usize) -> bool| (0..n).filter(|&i| f(i)).count() as f64 / n as f64;
    let sides = [
        line(cx2 - cx1, &|i| m(cy1, cx1 + i)),
        line(cx2 - cx1, &|i| m(cy2 - 1, cx1 + i)),
        line(cy2 - cy1, &|i| m(cy1 + i, cx1)),
        line(cy2 - cy1, &|i| m(cy1 + i, cx2 - 1)),
    ];
    if sides.iter().cloned().fold(f64::MAX, f64::min) < 0.88 {
        return whole;
    }
    (cx1, cy1, cx2, cy2)
}

/// Cuts `rgb` down to its [`content_region`]; whether it did.
pub fn crop_to_content(rgb: &mut Array3<u8>) -> bool {
    let (h, w, _) = rgb.dim();
    let (l, t, r, b) = content_region(rgb);
    if (l, t, r, b) == (0, 0, w, h) {
        return false;
    }
    *rgb = rgb.slice(ndarray::s![t..b, l..r, ..]).to_owned();
    true
}

/// Inverts every large uniform dark region of a capture with two polarities, with the small light holes
/// inside it (its letters), and paints the band along each region's outer contour as paper (see the module
/// doc). Captures without such a region, or with nothing light left outside them, are untouched. Whether
/// it changed anything.
pub fn invert_dark_regions(rgb: &mut Array3<u8>) -> bool {
    let (h, w, _) = rgb.dim();
    if h < 8 || w < 8 {
        return false;
    }
    let n = h * w;
    let gray: Vec<f32> = (0..h).flat_map(|y| (0..w).map(move |x| (y, x))).map(|(y, x)| (rgb[[y, x, 0]] as f32 + rgb[[y, x, 1]] as f32 + rgb[[y, x, 2]] as f32) / 3.0).collect();
    let dark: Vec<bool> = gray.iter().map(|&v| v < DARK).collect();
    let (lab, comps) = label(&dark, w, h, true);
    // grey spread per component
    let mut sums = vec![(0f64, 0f64); comps.len() + 1];
    for (i, &l) in lab.iter().enumerate() {
        if l != 0 {
            let v = gray[i] as f64;
            sums[l as usize].0 += v;
            sums[l as usize].1 += v * v;
        }
    }
    let spread = |c: &Comp| {
        let (s, q) = sums[c.id as usize];
        let m = s / c.area as f64;
        (q / c.area as f64 - m * m).max(0.0).sqrt()
    };
    let regions: Vec<u32> = comps
        .iter()
        .filter(|c| {
            let bbox = ((c.x2 - c.x1 + 1) * (c.y2 - c.y1 + 1)) as f64;
            c.area as f64 >= REGION_AREA * n as f64 && c.area as f64 >= REGION_FILL * bbox && spread(c) <= REGION_SPREAD
        })
        .map(|c| c.id)
        .collect();
    if regions.is_empty() {
        return false;
    }
    let is_region = |l: u32| l != 0 && regions.contains(&l);
    let mut invert: Vec<bool> = lab.iter().map(|&l| is_region(l)).collect();
    // holes: 4-connected components of everything outside the regions, off the border, whose left neighbour
    // belongs to a region - a letter together with the dark counters it encloses (B, P, a, o)
    let light: Vec<bool> = dark.iter().map(|&d| !d).collect();
    let rest: Vec<bool> = lab.iter().map(|&l| !is_region(l)).collect();
    let (hl, holes) = label(&rest, w, h, false);
    let mut letter = vec![false; holes.len() + 1];
    for c in &holes {
        if c.x1 == 0 || c.y1 == 0 || c.x2 + 1 >= w || c.y2 + 1 >= h || c.first_x == 0 {
            continue;
        }
        let r = lab[c.first_y * w + c.first_x - 1];
        if !is_region(r) {
            continue;
        }
        let rh = comps.iter().find(|k| k.id == r).map(|k| k.y2 - k.y1 + 1).unwrap_or(0);
        if (c.area as f64) < LETTER_AREA * n as f64 && ((c.y2 - c.y1 + 1) as f64) < 0.5 * rh as f64 {
            letter[c.id as usize] = true;
        }
    }
    for (i, &l) in hl.iter().enumerate() {
        if letter[l as usize] {
            invert[i] = true;
        }
    }
    let light_left = (0..n).filter(|&i| light[i] && !invert[i]).count();
    if (light_left as f64) < LIGHT_LEFT * n as f64 {
        return false; // the whole capture is dark: the global polarity rule handles it
    }
    let mut hist = [0usize; 256];
    for (i, &v) in gray.iter().enumerate() {
        if !invert[i] {
            hist[v as usize] += 1;
        }
    }
    let kept: usize = hist.iter().sum();
    let (mut acc, mut med) = (0usize, 0u8);
    for (v, &c) in hist.iter().enumerate() {
        acc += c;
        if 2 * acc >= kept {
            med = v as u8;
            break;
        }
    }
    if med < PAPER {
        return false; // no light paper outside the dark part: one background (a gradient), not two
    }
    for y in 0..h {
        for x in 0..w {
            if invert[y * w + x] {
                for c in 0..3 {
                    rgb[[y, x, c]] = 255 - rgb[[y, x, c]];
                }
            }
        }
    }
    // the outer contour: the regions with everything they enclose, against what the border reaches
    let region_px: Vec<bool> = lab.iter().map(|&l| is_region(l)).collect();
    let mut outside = vec![false; n];
    let mut stack: Vec<usize> = Vec::new();
    for x in 0..w {
        stack.push(x);
        stack.push((h - 1) * w + x);
    }
    for y in 0..h {
        stack.push(y * w);
        stack.push(y * w + w - 1);
    }
    while let Some(i) = stack.pop() {
        if outside[i] || region_px[i] {
            continue;
        }
        outside[i] = true;
        let (y, x) = (i / w, i % w);
        if x > 0 {
            stack.push(i - 1);
        }
        if x + 1 < w {
            stack.push(i + 1);
        }
        if y > 0 {
            stack.push(i - w);
        }
        if y + 1 < h {
            stack.push(i + w);
        }
    }
    let r = OUTLINE as isize;
    for y in 0..h {
        for x in 0..w {
            let here = outside[y * w + x];
            let mut edge = false;
            'near: for dy in -r..=r {
                for dx in -r..=r {
                    let (yy, xx) = (y as isize + dy, x as isize + dx);
                    if yy >= 0 && xx >= 0 && (yy as usize) < h && (xx as usize) < w && outside[yy as usize * w + xx as usize] != here {
                        edge = true;
                        break 'near;
                    }
                }
            }
            if edge {
                for c in 0..3 {
                    rgb[[y, x, c]] = 255;
                }
            }
        }
    }
    true
}

/// One connected component: label, bounding box, area, first pixel (raster order).
struct Comp {
    id: u32,
    x1: usize,
    y1: usize,
    x2: usize,
    y2: usize,
    area: usize,
    first_x: usize,
    first_y: usize,
}

/// Connected components of `mask` (8- or 4-connected), raster-order labels from 1.
fn label(mask: &[bool], w: usize, h: usize, eight: bool) -> (Vec<u32>, Vec<Comp>) {
    let mut lab = vec![0u32; w * h];
    let mut comps = Vec::new();
    let mut stack = Vec::new();
    for start in 0..w * h {
        if !mask[start] || lab[start] != 0 {
            continue;
        }
        let id = comps.len() as u32 + 1;
        let (sy, sx) = (start / w, start % w);
        let mut c = Comp { id, x1: sx, y1: sy, x2: sx, y2: sy, area: 0, first_x: sx, first_y: sy };
        lab[start] = id;
        stack.push(start);
        while let Some(i) = stack.pop() {
            let (y, x) = (i / w, i % w);
            c.area += 1;
            c.x1 = c.x1.min(x);
            c.x2 = c.x2.max(x);
            c.y1 = c.y1.min(y);
            c.y2 = c.y2.max(y);
            for dy in -1isize..=1 {
                for dx in -1isize..=1 {
                    if (dy == 0 && dx == 0) || (!eight && dy != 0 && dx != 0) {
                        continue;
                    }
                    let (yy, xx) = (y as isize + dy, x as isize + dx);
                    if yy < 0 || xx < 0 || yy as usize >= h || xx as usize >= w {
                        continue;
                    }
                    let j = yy as usize * w + xx as usize;
                    if mask[j] && lab[j] == 0 {
                        lab[j] = id;
                        stack.push(j);
                    }
                }
            }
        }
        comps.push(c);
    }
    (lab, comps)
}

fn median(v: &[u8]) -> f64 {
    let mut s = v.to_vec();
    s.sort_unstable();
    let n = s.len();
    if n % 2 == 1 {
        s[n / 2] as f64
    } else {
        (s[n / 2 - 1] as f64 + s[n / 2] as f64) / 2.0
    }
}

fn share(v: &[u8], f: impl Fn(u8) -> bool) -> f64 {
    v.iter().filter(|&&x| f(x)).count() as f64 / v.len().max(1) as f64
}
