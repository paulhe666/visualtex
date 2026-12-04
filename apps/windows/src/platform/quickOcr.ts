import { invoke } from "@tauri-apps/api/core";
import { getCurrentWindow } from "@tauri-apps/api/window";
import type { LatexCodeFormat } from "../../../shared/visualtex-app/src/types/formula";
import {
  decodeQuickOcrCapture,
  decodeSilentOcrShortcut,
} from "../../../shared/visualtex-app/src/ocr/quickOcrPayloadValidation";
import type { QuickOcrCaptureModeTexts } from "../../../shared/visualtex-app/src/ocr/quickOcrFile";
export { quickOcrCaptureToFile, type QuickOcrCapture } from "../../../shared/visualtex-app/src/ocr/quickOcrFile";

export const SILENT_OCR_STORAGE_KEY = "visualtex.silent-ocr.enabled";
export const SILENT_OCR_SHORTCUT = "Ctrl+Alt+O";
export const QUICK_OCR_CAPTURE_MODE_STORAGE_KEY =
  "visualtex.quick-ocr.capture-mode";

export type QuickOcrCaptureMode = "visualtex";

/** Windows has one capture, VisualTeX's own region screenshot (src-tauri/src/screen_capture.rs); the shared
 *  menu lists capture modes only where there is a choice. */
export const QUICK_OCR_CAPTURE_MODES: readonly ({ id: QuickOcrCaptureMode } & QuickOcrCaptureModeTexts)[] = [
  {
    id: "visualtex",
    option: ["VisualTeX 截图", "VisualTeX screenshot"],
    current: ["VisualTeX 截图", "VisualTeX screenshot"],
    waiting: ["框选公式", "Select the formula"],
    missed: ["已取消截图", "Screenshot cancelled"],
    changed: ["截图来源：VisualTeX", "Capture source: VisualTeX"],
  },
];

/** Older builds saved "windows", "pixpin" or "clipboard" (1.2.x: "immediate", "system-screenshot"): all of
 *  them become the one capture. */
export function normalizeQuickOcrCaptureMode(
  value: unknown,
): QuickOcrCaptureMode | null {
  if (
    value === "visualtex" ||
    value === "windows" ||
    value === "immediate" ||
    value === "pixpin" ||
    value === "clipboard" ||
    value === "system-screenshot"
  ) {
    return "visualtex";
  }
  return null;
}

export function isQuickOcrCaptureMode(
  value: unknown,
): value is QuickOcrCaptureMode {
  return value === "visualtex";
}


function hasTauriRuntime() {
  return Boolean(
    (window as Window & { __TAURI_INTERNALS__?: { metadata?: unknown } })
      .__TAURI_INTERNALS__?.metadata,
  );
}

async function captureWindowsScreenshot() {
  if (!hasTauriRuntime()) {
    throw new Error("Windows Quick OCR is available in the desktop app only.");
  }
  return decodeQuickOcrCapture(await invoke<unknown>("capture_windows_quick_ocr"));
}

export async function restoreQuickOcrWindow() {
  if (!hasTauriRuntime()) return;
  try {
    const current = getCurrentWindow();
    await current.show();
    await current.unminimize();
    await current.setFocus();
  } catch {
    // OCR insertion can still finish even if Windows refuses focus restoration.
  }
}

export async function writeSilentOcrClipboardText(text: string) {
  if (!hasTauriRuntime()) {
    throw new Error("Windows silent OCR clipboard access is unavailable.");
  }
  await invoke("write_windows_ocr_clipboard_text", { text });
}

/** VisualTeX's own region screenshot: the selected rectangle, or null when cancelled. */
export async function captureQuickOcrScreenshot(
  _captureMode: QuickOcrCaptureMode = "visualtex",
) {
  return captureWindowsScreenshot();
}

/** Register the Windows global Ctrl+Alt+O bridge while OCR stays in React. */
export async function configureSilentOcr(
  enabled: boolean,
  copyFormat: LatexCodeFormat,
  _captureMode: QuickOcrCaptureMode,
) {
  if (!hasTauriRuntime()) return enabled ? SILENT_OCR_SHORTCUT : "";
  return decodeSilentOcrShortcut(
    await invoke<unknown>("configure_silent_ocr", {
      enabled,
      copyFormat,
    }),
  );
}
