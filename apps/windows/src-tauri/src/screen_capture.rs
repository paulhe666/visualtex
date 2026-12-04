#![cfg(target_os = "windows")]
//! VisualTeX's own region screenshot on Windows, used by every screenshot OCR entry (quick OCR, silent
//! OCR, Anywhere, the Office editor). It replaces Snipping Tool, PixPin and the clipboard wait.
//!
//! After LaTeXSnipper's capture overlay (`capture/overlay.py`) and ShareX's region capture: the whole
//! virtual screen is copied once when the capture starts (all monitors, physical pixels), then one topmost
//! borderless window covers every monitor and shows that frozen image dimmed. The dragged rectangle shows
//! the frozen pixels bright with a border and its size; a magnifier follows the cursor. Releasing the mouse
//! returns the rectangle as PNG. Esc or a right click cancels; a right click during a drag only drops the
//! rectangle. The crop comes from the frozen image, so nothing that changes on screen meanwhile matters.

use std::cell::RefCell;
use std::ffi::c_void;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Once;

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{COLORREF, HWND, LPARAM, LRESULT, POINT, RECT, SIZE, WPARAM};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, BitBlt, CreateCompatibleBitmap, CreateCompatibleDC, CreateDIBSection, CreateFontW,
    CreateSolidBrush, DeleteDC, DeleteObject, EndPaint, FillRect, FrameRect, GetDC, GetDIBits,
    GetMonitorInfoW, GetTextExtentPoint32W, IntersectRect, InvalidateRect, MonitorFromPoint, ReleaseDC,
    SelectObject, SetBkMode, SetStretchBltMode, SetTextColor, StretchBlt, TextOutW, UnionRect,
    BITMAPINFO, BITMAPINFOHEADER, BI_RGB, CAPTUREBLT, CLEARTYPE_QUALITY, CLIP_DEFAULT_PRECIS, COLORONCOLOR,
    DEFAULT_CHARSET, DIB_RGB_COLORS, FW_NORMAL, HBITMAP, HBRUSH, HDC, HFONT, HGDIOBJ, MONITORINFO,
    MONITOR_DEFAULTTONEAREST, OUT_DEFAULT_PRECIS, PAINTSTRUCT, SRCCOPY, TRANSPARENT,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::HiDpi::{
    GetDpiForMonitor, SetThreadDpiAwarenessContext, DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2,
    MDT_EFFECTIVE_DPI,
};
use windows::Win32::UI::Input::KeyboardAndMouse::{ReleaseCapture, SetCapture, SetFocus, VK_ESCAPE};
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, DispatchMessageW, GetCursorPos, GetMessageW,
    GetSystemMetrics, LoadCursorW, PostQuitMessage, RegisterClassExW, SetCursor, SetForegroundWindow,
    ShowWindow, TranslateMessage, IDC_CROSS, MSG, SM_CXVIRTUALSCREEN, SM_CYVIRTUALSCREEN,
    SM_XVIRTUALSCREEN, SM_YVIRTUALSCREEN, SW_SHOW, WM_DESTROY, WM_ERASEBKGND, WM_KEYDOWN, WM_LBUTTONDOWN,
    WM_LBUTTONUP, WM_MOUSEMOVE, WM_PAINT, WM_RBUTTONUP, WM_SETCURSOR, WNDCLASSEXW, WS_EX_TOOLWINDOW,
    WS_EX_TOPMOST, WS_POPUP,
};

const CLASS_NAME: PCWSTR = w!("VisualTeXRegionCapture");
/// Brightness of the frozen screen outside the rectangle (out of 256).
const DIM: u32 = 120;
/// The smallest rectangle taken as a selection (a plain click selects nothing).
const MIN_SIZE: i32 = 4;
/// Magnifier: this many screen pixels square, each drawn this many times larger (at 100 % scaling).
const LOUPE_SOURCE: i32 = 18;
const LOUPE_ZOOM: i32 = 7;
const ACCENT: COLORREF = COLORREF(0x00FF_8A2F); // #2F8AFF (COLORREF is 0x00BBGGRR)
const LABEL_BACK: COLORREF = COLORREF(0x0020_2020);
const WHITE: COLORREF = COLORREF(0x00FF_FFFF);

static OPEN: AtomicBool = AtomicBool::new(false);
static REGISTER: Once = Once::new();

thread_local! {
    static OVERLAY: RefCell<Option<Overlay>> = const { RefCell::new(None) };
}

/// Lets the user drag a rectangle on a frozen image of all screens: the rectangle as PNG, None when the
/// user cancelled. One capture at a time; it runs on its own thread with its own message loop.
pub(crate) fn capture_region_png() -> Result<Option<Vec<u8>>, String> {
    if OPEN.swap(true, Ordering::SeqCst) {
        return Err("A VisualTeX screenshot is already open".to_string());
    }
    let result = std::thread::Builder::new()
        .name("visualtex-region-capture".to_string())
        .spawn(run)
        .map_err(|error| format!("Unable to start the screenshot: {error}"))
        .and_then(|thread| thread.join().map_err(|_| "The screenshot stopped unexpectedly".to_string()))
        .and_then(|result| result);
    OPEN.store(false, Ordering::SeqCst);
    result
}

/// The frozen virtual screen: its origin and size in physical pixels, BGRA rows top-down.
struct Frozen {
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    bgra: Vec<u8>,
}

/// A memory DC with its bitmap selected (and the DC's original bitmap, put back before deleting).
struct Surface {
    dc: HDC,
    bitmap: HBITMAP,
    previous: HGDIOBJ,
}

impl Drop for Surface {
    fn drop(&mut self) {
        unsafe {
            SelectObject(self.dc, self.previous);
            let _ = DeleteObject(self.bitmap.into());
            let _ = DeleteDC(self.dc);
        }
    }
}

struct Overlay {
    frozen: Frozen,
    bright: Surface,
    dim: Surface,
    back: Surface,
    font: HFONT,
    /// Interface scale of the monitor the capture started on (1.0 at 96 dpi).
    scale: f64,
    start: Option<POINT>,
    current: POINT,
    dragging: bool,
    /// The area last drawn over the frozen image (rectangle, label, magnifier), to repaint on change.
    drawn: Option<RECT>,
    result: Option<RECT>,
}

impl Drop for Overlay {
    fn drop(&mut self) {
        unsafe {
            let _ = DeleteObject(self.font.into());
        }
    }
}

fn bitmap_info(width: i32, height: i32) -> BITMAPINFO {
    BITMAPINFO {
        bmiHeader: BITMAPINFOHEADER {
            biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
            biWidth: width,
            biHeight: -height, // top-down rows
            biPlanes: 1,
            biBitCount: 32,
            biCompression: BI_RGB.0,
            ..Default::default()
        },
        ..Default::default()
    }
}

fn grab_virtual_screen() -> Result<Frozen, String> {
    unsafe {
        let x = GetSystemMetrics(SM_XVIRTUALSCREEN);
        let y = GetSystemMetrics(SM_YVIRTUALSCREEN);
        let width = GetSystemMetrics(SM_CXVIRTUALSCREEN);
        let height = GetSystemMetrics(SM_CYVIRTUALSCREEN);
        if width <= 0 || height <= 0 {
            return Err("Windows reported no screen to capture".to_string());
        }
        let screen = GetDC(None);
        if screen.is_invalid() {
            return Err("Unable to read the screen".to_string());
        }
        let memory = CreateCompatibleDC(Some(screen));
        let bitmap = CreateCompatibleBitmap(screen, width, height);
        let previous = SelectObject(memory, bitmap.into());
        let copied = BitBlt(memory, 0, 0, width, height, Some(screen), x, y, SRCCOPY | CAPTUREBLT);
        SelectObject(memory, previous);
        let mut info = bitmap_info(width, height);
        let mut bgra = vec![0u8; width as usize * height as usize * 4];
        let lines = GetDIBits(
            memory,
            bitmap,
            0,
            height as u32,
            Some(bgra.as_mut_ptr() as *mut c_void),
            &mut info,
            DIB_RGB_COLORS,
        );
        let _ = DeleteObject(bitmap.into());
        let _ = DeleteDC(memory);
        ReleaseDC(None, screen);
        copied.map_err(|error| format!("Unable to copy the screen: {error}"))?;
        if lines != height {
            return Err("Unable to read the copied screen".to_string());
        }
        Ok(Frozen { x, y, width, height, bgra })
    }
}

/// A DIB section holding `pixels` (BGRA, top-down), selected into a new memory DC.
fn surface_from(screen: HDC, width: i32, height: i32, pixels: &[u8]) -> Result<Surface, String> {
    unsafe {
        let info = bitmap_info(width, height);
        let mut bits: *mut c_void = std::ptr::null_mut();
        let bitmap = CreateDIBSection(Some(screen), &info, DIB_RGB_COLORS, &mut bits, None, 0)
            .map_err(|error| format!("Unable to prepare the screenshot image: {error}"))?;
        if bits.is_null() {
            let _ = DeleteObject(bitmap.into());
            return Err("Unable to prepare the screenshot image".to_string());
        }
        std::ptr::copy_nonoverlapping(pixels.as_ptr(), bits as *mut u8, pixels.len());
        let dc = CreateCompatibleDC(Some(screen));
        let previous = SelectObject(dc, bitmap.into());
        Ok(Surface { dc, bitmap, previous })
    }
}

fn cursor_scale() -> f64 {
    unsafe {
        let mut point = POINT::default();
        let _ = GetCursorPos(&mut point);
        let monitor = MonitorFromPoint(point, MONITOR_DEFAULTTONEAREST);
        let (mut dpi_x, mut dpi_y) = (96u32, 96u32);
        if GetDpiForMonitor(monitor, MDT_EFFECTIVE_DPI, &mut dpi_x, &mut dpi_y).is_err() {
            return 1.0;
        }
        (dpi_x.max(96) as f64) / 96.0
    }
}

impl Overlay {
    fn new(frozen: Frozen) -> Result<Self, String> {
        let dimmed: Vec<u8> = frozen
            .bgra
            .chunks_exact(4)
            .flat_map(|p| {
                let d = |v: u8| ((v as u32 * DIM) >> 8) as u8;
                [d(p[0]), d(p[1]), d(p[2]), 255]
            })
            .collect();
        let scale = cursor_scale();
        unsafe {
            let screen = GetDC(None);
            if screen.is_invalid() {
                return Err("Unable to read the screen".to_string());
            }
            let surfaces = (|| {
                let bright = surface_from(screen, frozen.width, frozen.height, &frozen.bgra)?;
                let dim = surface_from(screen, frozen.width, frozen.height, &dimmed)?;
                let back_dc = CreateCompatibleDC(Some(screen));
                let back_bitmap = CreateCompatibleBitmap(screen, frozen.width, frozen.height);
                if back_bitmap.is_invalid() {
                    let _ = DeleteDC(back_dc);
                    return Err("Unable to prepare the screenshot surface".to_string());
                }
                let previous = SelectObject(back_dc, back_bitmap.into());
                let back = Surface { dc: back_dc, bitmap: back_bitmap, previous };
                Ok((bright, dim, back))
            })();
            ReleaseDC(None, screen);
            let (bright, dim, back) = surfaces?;
            let font = CreateFontW(
                -((13.0 * scale).round() as i32),
                0,
                0,
                0,
                FW_NORMAL.0 as i32,
                0,
                0,
                0,
                DEFAULT_CHARSET,
                OUT_DEFAULT_PRECIS,
                CLIP_DEFAULT_PRECIS,
                CLEARTYPE_QUALITY,
                0,
                w!("Segoe UI"),
            );
            Ok(Overlay {
                frozen,
                bright,
                dim,
                back,
                font,
                scale,
                start: None,
                current: POINT::default(),
                dragging: false,
                drawn: None,
                result: None,
            })
        }
    }

    fn px(&self, value: f64) -> i32 {
        (value * self.scale).round() as i32
    }

    fn selection(&self) -> Option<RECT> {
        let start = self.start?;
        Some(RECT {
            left: start.x.min(self.current.x),
            top: start.y.min(self.current.y),
            right: start.x.max(self.current.x) + 1,
            bottom: start.y.max(self.current.y) + 1,
        })
    }

    /// The monitor under the cursor, in window coordinates.
    fn cursor_monitor(&self) -> RECT {
        unsafe {
            let point = POINT { x: self.current.x + self.frozen.x, y: self.current.y + self.frozen.y };
            let monitor = MonitorFromPoint(point, MONITOR_DEFAULTTONEAREST);
            let mut info = MONITORINFO { cbSize: std::mem::size_of::<MONITORINFO>() as u32, ..Default::default() };
            if !GetMonitorInfoW(monitor, &mut info).as_bool() {
                return RECT { left: 0, top: 0, right: self.frozen.width, bottom: self.frozen.height };
            }
            let r = info.rcMonitor;
            RECT {
                left: r.left - self.frozen.x,
                top: r.top - self.frozen.y,
                right: r.right - self.frozen.x,
                bottom: r.bottom - self.frozen.y,
            }
        }
    }

    fn label_text(&self) -> Option<Vec<u16>> {
        let r = self.selection()?;
        Some(format!("{} \u{00D7} {}", r.right - r.left, r.bottom - r.top).encode_utf16().collect())
    }

    /// Where the size label goes: above the rectangle, or inside it at the top of the monitor.
    fn label_rect(&self, dc: HDC) -> Option<RECT> {
        let r = self.selection()?;
        let text = self.label_text()?;
        let mut size = SIZE::default();
        unsafe {
            let previous = SelectObject(dc, self.font.into());
            let _ = GetTextExtentPoint32W(dc, &text, &mut size);
            SelectObject(dc, previous);
        }
        let (pad_x, pad_y, gap) = (self.px(6.0), self.px(3.0), self.px(4.0));
        let (w, h) = (size.cx + 2 * pad_x, size.cy + 2 * pad_y);
        let monitor = self.cursor_monitor();
        let top = if r.top - gap - h >= monitor.top { r.top - gap - h } else { r.top + gap };
        let left = r.left.max(monitor.left).min(monitor.right - w);
        Some(RECT { left, top, right: left + w, bottom: top + h })
    }

    fn loupe_rect(&self) -> RECT {
        let size = self.px((LOUPE_SOURCE * LOUPE_ZOOM) as f64);
        let offset = self.px(18.0);
        let monitor = self.cursor_monitor();
        let mut left = self.current.x + offset;
        let mut top = self.current.y + offset;
        if left + size > monitor.right {
            left = self.current.x - offset - size;
        }
        if top + size > monitor.bottom {
            top = self.current.y - offset - size;
        }
        RECT { left, top, right: left + size, bottom: top + size }
    }

    /// Everything drawn over the frozen image now (rectangle with border, label, magnifier).
    fn drawn_area(&self) -> RECT {
        let mut area = self.loupe_rect();
        let border = self.px(2.0) + 1;
        if let Some(r) = self.selection() {
            let framed = RECT { left: r.left - border, top: r.top - border, right: r.right + border, bottom: r.bottom + border };
            area = union(&area, &framed);
            if let Some(label) = self.label_rect(self.back.dc) {
                area = union(&area, &label);
            }
        }
        area
    }

    /// The area to repaint after a change: what was drawn before and what is drawn now.
    fn changed_area(&mut self) -> RECT {
        let now = self.drawn_area();
        let changed = match self.drawn {
            Some(before) => union(&before, &now),
            None => now,
        };
        self.drawn = Some(now);
        changed
    }

    fn paint(&self, target: HDC, area: &RECT) {
        let (x, y, w, h) = (area.left, area.top, area.right - area.left, area.bottom - area.top);
        if w <= 0 || h <= 0 {
            return;
        }
        let back = self.back.dc;
        unsafe {
            let _ = BitBlt(back, x, y, w, h, Some(self.dim.dc), x, y, SRCCOPY);
            if let Some(r) = self.selection() {
                let mut bright = RECT::default();
                if IntersectRect(&mut bright, &r, area).as_bool() {
                    let _ = BitBlt(
                        back,
                        bright.left,
                        bright.top,
                        bright.right - bright.left,
                        bright.bottom - bright.top,
                        Some(self.bright.dc),
                        bright.left,
                        bright.top,
                        SRCCOPY,
                    );
                }
                let accent = CreateSolidBrush(ACCENT);
                for i in 1..=self.px(2.0).max(1) {
                    let frame = RECT { left: r.left - i, top: r.top - i, right: r.right + i, bottom: r.bottom + i };
                    FrameRect(back, &frame, accent);
                }
                let _ = DeleteObject(accent.into());
                if let (Some(label), Some(text)) = (self.label_rect(back), self.label_text()) {
                    fill(back, &label, LABEL_BACK);
                    let previous = SelectObject(back, self.font.into());
                    SetBkMode(back, TRANSPARENT);
                    SetTextColor(back, WHITE);
                    let _ = TextOutW(back, label.left + self.px(6.0), label.top + self.px(3.0), &text);
                    SelectObject(back, previous);
                }
            }
            self.paint_loupe(back);
            let _ = BitBlt(target, x, y, w, h, Some(back), x, y, SRCCOPY);
        }
    }

    fn paint_loupe(&self, dc: HDC) {
        let r = self.loupe_rect();
        let size = r.right - r.left;
        let half = LOUPE_SOURCE / 2;
        unsafe {
            SetStretchBltMode(dc, COLORONCOLOR);
            let _ = StretchBlt(
                dc,
                r.left,
                r.top,
                size,
                size,
                Some(self.bright.dc),
                self.current.x - half,
                self.current.y - half,
                LOUPE_SOURCE,
                LOUPE_SOURCE,
                SRCCOPY,
            );
            // the pixel under the cursor, then the magnifier's border
            let cell = size as f64 / LOUPE_SOURCE as f64;
            let cx = r.left + (half as f64 * cell).round() as i32;
            let cy = r.top + (half as f64 * cell).round() as i32;
            let pixel = RECT { left: cx, top: cy, right: cx + cell.round() as i32, bottom: cy + cell.round() as i32 };
            let accent = CreateSolidBrush(ACCENT);
            FrameRect(dc, &pixel, accent);
            let _ = DeleteObject(accent.into());
            let white = CreateSolidBrush(WHITE);
            FrameRect(dc, &r, white);
            let _ = DeleteObject(white.into());
        }
    }

    /// The selected pixels of the frozen screen as PNG.
    fn png(&self, r: &RECT) -> Result<Vec<u8>, String> {
        let left = r.left.clamp(0, self.frozen.width);
        let top = r.top.clamp(0, self.frozen.height);
        let right = r.right.clamp(left, self.frozen.width);
        let bottom = r.bottom.clamp(top, self.frozen.height);
        let (w, h) = ((right - left) as usize, (bottom - top) as usize);
        if w == 0 || h == 0 {
            return Err("The screenshot is empty".to_string());
        }
        let stride = self.frozen.width as usize * 4;
        let mut rgb = Vec::with_capacity(w * h * 3);
        for row in top as usize..bottom as usize {
            let line = &self.frozen.bgra[row * stride + left as usize * 4..row * stride + right as usize * 4];
            for p in line.chunks_exact(4) {
                rgb.extend_from_slice(&[p[2], p[1], p[0]]);
            }
        }
        let mut out = Vec::new();
        {
            let mut encoder = png::Encoder::new(&mut out, w as u32, h as u32);
            encoder.set_color(png::ColorType::Rgb);
            encoder.set_depth(png::BitDepth::Eight);
            let mut writer = encoder.write_header().map_err(|error| format!("Unable to encode the screenshot: {error}"))?;
            writer.write_image_data(&rgb).map_err(|error| format!("Unable to encode the screenshot: {error}"))?;
        }
        Ok(out)
    }
}

fn union(a: &RECT, b: &RECT) -> RECT {
    let mut out = RECT::default();
    unsafe {
        let _ = UnionRect(&mut out, a, b);
    }
    out
}

fn fill(dc: HDC, r: &RECT, color: COLORREF) {
    unsafe {
        let brush: HBRUSH = CreateSolidBrush(color);
        FillRect(dc, r, brush);
        let _ = DeleteObject(brush.into());
    }
}

fn point_from(lparam: LPARAM) -> POINT {
    POINT { x: (lparam.0 & 0xFFFF) as u16 as i16 as i32, y: ((lparam.0 >> 16) & 0xFFFF) as u16 as i16 as i32 }
}

/// What the window does after a message was handled (outside the overlay's borrow: these calls can send
/// messages back to the window procedure).
enum After {
    Nothing,
    Repaint(RECT),
    Close,
}

fn handle(hwnd: HWND, message: u32, lparam: LPARAM, wparam: WPARAM) -> Option<After> {
    OVERLAY.with(|cell| {
        let mut slot = cell.try_borrow_mut().ok()?;
        let overlay = slot.as_mut()?;
        Some(match message {
            WM_LBUTTONDOWN => {
                let point = point_from(lparam);
                overlay.start = Some(point);
                overlay.current = point;
                overlay.dragging = true;
                unsafe {
                    SetCapture(hwnd);
                }
                After::Repaint(overlay.changed_area())
            }
            WM_MOUSEMOVE => {
                overlay.current = point_from(lparam);
                After::Repaint(overlay.changed_area())
            }
            WM_LBUTTONUP if overlay.dragging => {
                overlay.current = point_from(lparam);
                overlay.dragging = false;
                match overlay.selection() {
                    Some(r) if r.right - r.left >= MIN_SIZE && r.bottom - r.top >= MIN_SIZE => {
                        overlay.result = Some(r);
                        After::Close
                    }
                    _ => {
                        overlay.start = None;
                        After::Repaint(overlay.changed_area())
                    }
                }
            }
            WM_RBUTTONUP => {
                if overlay.start.is_some() {
                    overlay.start = None;
                    overlay.dragging = false;
                    After::Repaint(overlay.changed_area())
                } else {
                    After::Close
                }
            }
            WM_KEYDOWN if wparam.0 as u16 == VK_ESCAPE.0 => {
                overlay.result = None;
                After::Close
            }
            WM_PAINT => {
                unsafe {
                    let mut ps = PAINTSTRUCT::default();
                    let dc = BeginPaint(hwnd, &mut ps);
                    overlay.paint(dc, &ps.rcPaint);
                    let _ = EndPaint(hwnd, &ps);
                }
                After::Nothing
            }
            _ => return None,
        })
    })
}

unsafe extern "system" fn window_proc(hwnd: HWND, message: u32, wparam: WPARAM, lparam: LPARAM) -> LRESULT {
    match message {
        WM_ERASEBKGND => return LRESULT(1),
        WM_SETCURSOR => {
            if let Ok(cursor) = unsafe { LoadCursorW(None, IDC_CROSS) } {
                unsafe {
                    SetCursor(Some(cursor));
                }
            }
            return LRESULT(1);
        }
        WM_DESTROY => {
            unsafe {
                PostQuitMessage(0);
            }
            return LRESULT(0);
        }
        _ => {}
    }
    match handle(hwnd, message, lparam, wparam) {
        Some(After::Nothing) => LRESULT(0),
        Some(After::Repaint(area)) => {
            unsafe {
                let _ = InvalidateRect(Some(hwnd), Some(&area), false);
            }
            LRESULT(0)
        }
        Some(After::Close) => {
            unsafe {
                let _ = ReleaseCapture();
                let _ = DestroyWindow(hwnd);
            }
            LRESULT(0)
        }
        None => unsafe { DefWindowProcW(hwnd, message, wparam, lparam) },
    }
}

fn run() -> Result<Option<Vec<u8>>, String> {
    unsafe {
        // physical pixels on every monitor, whatever the process default is
        let _ = SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
    }
    let frozen = grab_virtual_screen()?;
    let (x, y, width, height) = (frozen.x, frozen.y, frozen.width, frozen.height);
    let mut overlay = Overlay::new(frozen)?;
    // the magnifier starts at the cursor (and counts as drawn, so the first move repaints it away)
    let mut cursor = POINT::default();
    unsafe {
        let _ = GetCursorPos(&mut cursor);
    }
    overlay.current = POINT { x: cursor.x - x, y: cursor.y - y };
    overlay.drawn = Some(overlay.drawn_area());
    let instance = unsafe { GetModuleHandleW(None) }.map_err(|error| format!("Unable to open the screenshot: {error}"))?;
    let mut registered = Ok(());
    REGISTER.call_once(|| unsafe {
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(window_proc),
            hInstance: instance.into(),
            lpszClassName: CLASS_NAME,
            ..Default::default()
        };
        if RegisterClassExW(&class) == 0 {
            registered = Err(format!("Unable to open the screenshot: {}", std::io::Error::last_os_error()));
        }
    });
    registered?;
    OVERLAY.with(|cell| *cell.borrow_mut() = Some(overlay));
    let hwnd = unsafe {
        CreateWindowExW(
            WS_EX_TOPMOST | WS_EX_TOOLWINDOW,
            CLASS_NAME,
            w!("VisualTeX"),
            WS_POPUP,
            x,
            y,
            width,
            height,
            None,
            None,
            Some(instance.into()),
            None,
        )
    };
    let hwnd = match hwnd {
        Ok(hwnd) => hwnd,
        Err(error) => {
            OVERLAY.with(|cell| cell.borrow_mut().take());
            return Err(format!("Unable to open the screenshot: {error}"));
        }
    };
    unsafe {
        let _ = ShowWindow(hwnd, SW_SHOW);
        let _ = SetForegroundWindow(hwnd);
        let _ = SetFocus(Some(hwnd));
        let mut message = MSG::default();
        while GetMessageW(&mut message, None, 0, 0).as_bool() {
            let _ = TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }
    let overlay = OVERLAY.with(|cell| cell.borrow_mut().take()).ok_or_else(|| "The screenshot was lost".to_string())?;
    match overlay.result {
        Some(r) => overlay.png(&r).map(Some),
        None => Ok(None),
    }
}
