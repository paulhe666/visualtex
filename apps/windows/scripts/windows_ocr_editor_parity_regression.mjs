import assert from "node:assert/strict";
import { readdir, readFile } from "node:fs/promises";

async function source(path) {
  return (await readFile(path, "utf8")).replace(/\r\n?/g, "\n");
}
// A Rust module that is a folder (office/server/, ocr/): its files in name order.
async function rustModule(folder) {
  const names = (await readdir(folder)).filter((name) => name.endsWith(".rs")).sort();
  return (await Promise.all(names.map((name) => readFile(`${folder}/${name}`, "utf8")))).join("\n").replace(/\r\n?/g, "\n");
}

const app = await source("../shared/visualtex-app/src/App.tsx");
const ocrDialog = await source("../shared/visualtex-app/src/components/OcrDialog.tsx");
const ocrService = await source("../shared/visualtex-app/src/ocr/ocrService.ts");
const quickOcr = await source("src/platform/quickOcr.ts");
const quickRuntime = await source("src/ocr/windowsQuickOcrRuntime.ts");
const desktopApp = await source("src/desktop/DesktopApp.tsx");
const editorWorkspace = await source("../shared/visualtex-app/src/workspace/EditorWorkspace.tsx");
const mathEditor = await source("../shared/visualtex-app/src/editor/MathEditor.tsx");
const formulaHotkeys = await source("../shared/visualtex-app/src/shortcuts/formulaHotkeys.ts");
const formulaHotkeyStore = await source("../shared/visualtex-app/src/stores/formulaHotkeyStore.ts");
const editorStore = await source("../shared/visualtex-app/src/stores/editorStore.ts");
const officeDialog = await source("src/office/dialog/OfficeDialogApp.tsx");
// the shared stylesheets and Windows' own (src/platform/styles.css)
const windowsStyles = await source("src/platform/styles.css");
const officeStyles = (await source("../shared/visualtex-app/src/styles/workspace.css")) + windowsStyles;
const sharedStyles = await source("../shared/visualtex-app/src/styles/app.css");
const latestStyles = sharedStyles + windowsStyles;
// lib.rs with the OCR state it hands its commands to (src/ocr and the parts both backends share)
const tauriLib = (await source("src-tauri/src/lib.rs")) + (await rustModule("src-tauri/src/ocr")) +
  (await source("../shared/visualtex-backend/src/ocr_common.rs")) +
  (await source("../shared/visualtex-backend/src/ocr_local.rs"));
const appLifecycle = await source("src-tauri/src/app_lifecycle.rs");
const quickOcrNative = await source("src-tauri/src/windows_quick_ocr.rs");
const silentOcrNative = await source("src-tauri/src/windows_silent_ocr_hotkey.rs");
const ocrProviderNative = (await source("src-tauri/src/ocr/provider.rs")) +
  (await source("../shared/visualtex-backend/src/ocr_provider_common.rs"));
const officeServer = await rustModule("src-tauri/src/office/server");
const officeState = await source("src-tauri/src/office/state.rs");

// Quick OCR hides the native main window before VisualTeX's own screenshot
// freezes the screen (no minimise animation in the frozen image), then
// restores it through the native Win32 foreground path.
assert.ok(quickOcrNative.includes('get_webview_window("main")'));
// hidden at once (no fade-out in the frozen image): transitions off, wait until gone and composed
assert.ok(quickOcrNative.includes("hide_for_capture(window)"));
assert.ok(quickOcrNative.includes("DWMWA_TRANSITIONS_FORCEDISABLED"));
assert.ok(quickOcrNative.includes("DwmFlush()"));
assert.ok(quickOcrNative.includes("restore_after_capture(window)"));
assert.ok(quickOcrNative.includes("ensure_main_window(&app)"));
assert.ok(quickOcrNative.includes("restore_visualtex_foreground_window"));
assert.ok(quickOcrNative.includes("SetForegroundWindow(hwnd)"));
assert.ok(quickOcrNative.includes("if unsafe { GetForegroundWindow() } == hwnd"));
assert.ok(!quickOcr.includes("minimizeForOcrCapture"));
// one capture: VisualTeX's own region screenshot, no system tool, PixPin or PowerShell
assert.ok(quickOcrNative.includes("crate::screen_capture::capture_region_png()"));
for (const gone of ["ms-screenclip:", "PixPin", "powershell.exe", "GetClipboardSequenceNumber"]) {
  assert.ok(!quickOcrNative.includes(gone), gone);
}
assert.ok(quickOcr.includes('export type QuickOcrCaptureMode = "visualtex";'));
assert.ok(quickOcr.includes('invoke<unknown>("capture_windows_quick_ocr")'));
assert.ok(quickOcr.includes('id: "visualtex"'));
// the shared 识别 menu lists capture modes only where there is a choice (the Mac's)
assert.ok(editorWorkspace.includes("id: `capture-${item.id}`"));
assert.ok(editorWorkspace.includes("QUICK_OCR_CAPTURE_MODES.length > 1"));

// Silent OCR must be a native closed loop: global hotkey -> screenshot -> OCR
// -> selected source wrapper -> clipboard. It must not depend on a live React
// event listener or on the main WebView being focused/visible.
assert.ok(silentOcrNative.includes("async fn run_silent_ocr"));
assert.ok(silentOcrNative.includes("capture_windows_quick_ocr_bytes"));
assert.ok(silentOcrNative.includes("OcrImageRequest"));
assert.ok(silentOcrNative.includes("format_silent_ocr_latex"));
assert.ok(silentOcrNative.includes("write_clipboard_text"));
assert.ok(silentOcrNative.includes("silent-ocr.json"));
assert.ok(silentOcrNative.includes("copy_format"));
assert.ok(!silentOcrNative.includes("capture_mode"));
assert.ok(silentOcrNative.includes('"display-bracket"'));
assert.ok(silentOcrNative.includes('"align-star"'));
assert.ok(silentOcrNative.includes('"equation-star-split"'));
assert.ok(!silentOcrNative.includes("visualtex-silent-ocr-global"));
assert.ok(!quickRuntime.includes("visualtex-silent-ocr"));
assert.ok(!app.includes("handleSilentOcrShortcut"));
assert.ok(tauriLib.includes("windows_silent_ocr_hotkey::configure"));
assert.ok(silentOcrNative.includes('const SILENT_OCR_HUD_LABEL: &str = "silent-ocr-hud"'));
assert.ok(silentOcrNative.includes("识别完成，LaTeX 已复制到剪贴板"));
assert.ok(silentOcrNative.includes("get_silent_ocr_hud_status"));
assert.ok(silentOcrNative.includes("HUD_GENERATION"));
assert.ok(silentOcrNative.includes('"api-submit" => 28'));
assert.ok(silentOcrNative.includes('"api-queued" => 48'));
assert.ok(silentOcrNative.includes('"api-inference" => 76'));
assert.ok(silentOcrNative.includes('"api-result" => 92'));
assert.ok(silentOcrNative.includes(".shadow(false)"));
assert.ok(silentOcrNative.includes("set_background_color(Some(tauri::window::Color(0, 0, 0, 0)))"));
assert.ok(tauriLib.includes("windows_silent_ocr_hotkey::get_silent_ocr_hud_status"));
assert.ok(tauriLib.includes("windows_silent_ocr_hotkey::handle_ocr_progress"));
assert.ok(desktopApp.includes('invoke<unknown>("get_silent_ocr_hud_status")'));
assert.ok(desktopApp.includes("isSilentOcrHudPayload"));
assert.ok(desktopApp.includes("CheckCircle2"));
assert.ok(desktopApp.includes('"识别成功"'));
assert.ok(latestStyles.includes(".silent-ocr-hud-page"));
assert.ok(latestStyles.includes("visualtex-silent-ocr-spin"));

// Every OCR entry point shares one native provider router. Local MathCraft OCR
// remains the default, while OpenAI-compatible, Ollama, Mathpix and PaddleOCR
// requests are normalized to the existing formulas[].latex result. Secrets stay
// in the native backend and are protected with Windows DPAPI before persistence.
assert.ok(ocrProviderNative.includes('pub(crate) const LOCAL_PROVIDER: &str = "local"'));
assert.ok(ocrProviderNative.includes('OPENAI_COMPATIBLE_PROVIDER: &str = "openai-compatible"'));
assert.ok(ocrProviderNative.includes('OLLAMA_PROVIDER: &str = "ollama"'));
assert.ok(ocrProviderNative.includes('MATHPIX_PROVIDER: &str = "mathpix"'));
assert.ok(ocrProviderNative.includes('PADDLEOCR_PROVIDER: &str = "paddleocr"'));
assert.ok(ocrProviderNative.includes("PADDLEOCR_JOBS_URL"));
assert.ok(ocrProviderNative.includes("recognize_paddleocr_aistudio"));
assert.ok(ocrProviderNative.includes("build_ocr_http_client"));
assert.ok(ocrProviderNative.includes("CryptProtectData"));
assert.ok(ocrProviderNative.includes("CryptUnprotectData"));
assert.ok(ocrProviderNative.includes("Refusing to send"));
assert.ok(ocrProviderNative.includes('"responses"'));
assert.ok(ocrProviderNative.includes('"chat/completions"'));
assert.ok(ocrProviderNative.includes('"api/chat"'));
assert.ok(ocrProviderNative.includes('"v3/text"'));
assert.ok(ocrProviderNative.includes("MATHPIX_MAX_BASE64_IMAGE_BYTES"));
assert.ok(ocrProviderNative.includes('"improve_mathpix": false'));
assert.ok(ocrProviderNative.includes('"formulas"'));
assert.ok(tauriLib.includes("get_ocr_provider_configuration"));
assert.ok(tauriLib.includes("save_ocr_provider_configuration"));
assert.ok(officeServer.includes('"/ocr/providers"'));
assert.ok(ocrService.includes("getOcrProviderConfiguration"));
assert.ok(ocrService.includes("saveOcrProviderConfiguration"));
assert.ok(ocrService.includes("setActiveOcrProvider"));
assert.ok(ocrService.includes("OCR_RECOGNIZER_OPTIONS"));
assert.ok(ocrService.includes('id: "provider:openai-compatible"'));
assert.ok(ocrService.includes('id: "provider:paddleocr"'));
assert.ok(ocrService.includes('id: "provider:simpletex"'));
assert.ok(app.includes("handleOcrRecognizerChange"));
assert.ok(officeDialog.includes("handleOcrRecognizerChange"));
assert.ok(app.includes("setActiveOcrProvider(parsed.provider)"));
assert.ok(officeDialog.includes("setActiveOcrProvider(parsed.provider)"));
// the recognisers are radio groups in 识别▾ (2026-11-27)
assert.ok(editorWorkspace.includes('[localOcrRecognizers, isEn ? "Local" : "本地识别"]'));
assert.ok(editorWorkspace.includes('[apiOcrRecognizers, isEn ? "OCR APIs" : "OCR API"]'));
assert.ok(!app.includes("await getOcrRuntimeStatus("));
assert.ok(!officeDialog.includes("await getOcrRuntimeStatus("));
// silent OCR goes through the same router as the editor (local MathCraft engine or the chosen OCR API) and reads
// no status first: the local engine checks its model itself (OCR_MODEL_MISSING)
assert.ok(tauriLib.includes("async fn recognize_local"));
assert.ok(tauriLib.includes("OCR_MODEL_MISSING"));
assert.ok(silentOcrNative.includes(".recognize(\n"));
assert.ok(!silentOcrNative.includes("recognize_with_local_fallback"));
assert.ok(!silentOcrNative.includes("runtime_status("));
assert.ok(!silentOcrNative.includes("model: String"));
assert.ok(ocrDialog.includes('value="openai-compatible"'));
assert.ok(ocrDialog.includes('value="ollama"'));
assert.ok(ocrDialog.includes('value="mathpix"'));
assert.ok(ocrDialog.includes('value="paddleocr"'));
assert.ok(ocrDialog.includes("PADDLE_OCR_API_MODELS"));
assert.ok(ocrDialog.includes("paddleocr.aistudio-app.com/api/v2/ocr/jobs"));
assert.ok(ocrDialog.includes("Save provider"));

// Office controls are a dedicated row above the complete editor/tile area.
// Formatting is moved to the far-left side of the Formula tools row in the
// classic editor, exactly as on macOS.
assert.ok(editorWorkspace.includes('className="office-inline-options"'));
assert.ok(editorWorkspace.includes('className="office-inline-actions"'));
assert.ok(!editorWorkspace.includes("office-control-bar-tools"));
assert.ok(editorWorkspace.includes('className="classic-bottom-formatting-slot"'));
assert.ok(editorWorkspace.includes("Formula alignment and formatting"));
assert.ok(editorWorkspace.includes('className="classic-bottom-tab-label"'));
assert.ok(officeDialog.includes("showOfficeActions={false}"));
assert.ok(
  officeStyles.includes(
    ".workspace.is-office-workspace\n  > .formula-workspace.editor-pane\n  > .editor-pane-header.is-office-editor-header",
  ),
);
assert.ok(officeStyles.includes("position: fixed;"));
assert.ok(officeStyles.includes("padding-top: var(--panel-header-height);"));
assert.ok(officeStyles.includes(".classic-bottom-formatting-slot .formula-color-popover"));
assert.ok(officeStyles.includes("bottom: calc(100% + 8px);"));
assert.ok(officeStyles.includes("overflow: visible;"));

// Editor state must survive closing and reopening: panel dimensions and the
// tools/source choice are persisted per desktop/Office workspace. Native window
// sizes retain an existing user's saved values and use the designed dimensions
// only as the first-run fallback.
assert.ok(editorWorkspace.includes("persistedClassicTileWidth"));
assert.ok(editorWorkspace.includes("persistedClassicDockHeight"));
assert.ok(editorWorkspace.includes('readWorkspacePanelOpen(mode, "toolbar")'));
assert.ok(editorWorkspace.includes('readWorkspacePanelOpen(mode, "source", false)'));
assert.ok(editorWorkspace.includes('writeWorkspacePanelOpen(mode, "source", open)'));
assert.ok(officeDialog.includes('readWorkspacePanelOpen("office-edit", "tiles"'));
assert.ok(officeServer.includes("DEFAULT_OFFICE_EDITOR_WIDTH: f64 = 852.0"));
assert.ok(officeServer.includes("DEFAULT_OFFICE_EDITOR_HEIGHT: f64 = 500.57142857142856"));
assert.ok(officeServer.includes("load_office_editor_window_size(&app)"));
assert.ok(officeServer.includes("schedule_persist_office_editor_window_size"));
assert.ok(officeServer.includes("editor-window-size.json"));
assert.ok(tauriLib.includes("tauri::WindowEvent::Resized(size)"));
assert.ok(tauriLib.includes("schedule_persist_office_editor_window_size"));
assert.ok(appLifecycle.includes("DEFAULT_MAIN_WINDOW_WIDTH: f64 = 1182.2857142857142"));
assert.ok(appLifecycle.includes("DEFAULT_MAIN_WINDOW_HEIGHT: f64 = 728.0"));

// The main and Office editors share the complete preference snapshot, not just
// a theme label. All modern palettes must survive the Rust companion boundary.
assert.ok(officeServer.includes("editor_preferences"));
assert.ok(officeState.includes("app_editor_preferences"));
assert.ok(officeState.includes('"custom" => "custom"'));
assert.ok(officeState.includes('"rose-pine" => "rose-pine"'));
assert.ok(officeDialog.includes("applyOfficeEditorPreferences"));
const applyOfficePreferencesBody = officeDialog.slice(
  officeDialog.indexOf("function applyOfficeEditorPreferences"),
  officeDialog.indexOf("function requireOfficeSessionFontSizePt"),
);
assert.ok(!applyOfficePreferencesBody.includes("setZoom("));
assert.ok(officeDialog.includes("initialSynchronizedZoomAppliedRef"));
assert.ok(officeDialog.includes("preferences.editorPreferences?.settings?.zoom"));
assert.ok(officeDialog.includes("if (!initialSynchronizedZoomAppliedRef.current)"));
assert.ok(sharedStyles.includes("--z-workspace-header: 80;"));
assert.ok(sharedStyles.includes("--z-popover: 190;"));
assert.ok(sharedStyles.includes("--z-modal: 2200;"));
assert.ok(sharedStyles.includes("--suggestion-zindex:"));
assert.ok(officeStyles.includes("z-index: var(--z-workspace-header, 80);"));
assert.ok(officeStyles.includes("z-index: var(--z-workspace-footer, 50);"));
assert.ok(officeStyles.includes("z-index: var(--z-workspace-floating, 60);"));
assert.ok(officeStyles.includes("z-index: var(--z-workspace-resizer, 70);"));
assert.ok(officeDialog.includes("settings.formulaInsetLeft"));
assert.ok(officeDialog.includes("settings.formulaToolButtonSize"));
assert.ok(officeDialog.includes("settings.formulaLetterFont"));
assert.ok(officeDialog.includes("settings.formulaChineseFont"));

// Current macOS editor features that must exist on Windows too.
assert.ok(app.includes("data-keypad-mode-toggle"));
assert.ok(app.includes("onKeypadToggle="));
assert.ok(app.includes("handleKeypadCopy"));
assert.ok(app.includes('key === "k" && event.shiftKey'));
assert.ok(
  app.includes('aria-keyshortcuts="Meta+Shift+K Control+Shift+K"'),
);
assert.ok(editorStore.includes("keypadMinimizeOnCopy: true"));
assert.ok(mathEditor.includes("VISUALTEX_ALIGNMENT_MARKER_LATEX"));
// Enter in cases and & in matrices are the editing core's (visualtex-core keys.ts), covered by the editor tests
assert.ok(formulaHotkeyStore.includes("createDefaultFormulaHotkeyBindings()"));
assert.ok(formulaHotkeys.includes('primaryChord("KeyR")'));
assert.ok(formulaHotkeys.includes('primaryChord("KeyF")'));
assert.ok(formulaHotkeys.includes('primaryChord("KeyJ")'));
assert.ok(formulaHotkeys.includes('primaryChord("KeyL")'));
assert.ok(formulaHotkeys.includes('primaryChord("KeyD")'));

// MathLive's native context menu must never be exposed. VisualTeX owns the
// right-click surface and provides PNG copy as a standalone menu action.
assert.ok(mathEditor.includes("suppressMathLiveContextMenu"));
assert.ok(mathEditor.includes("event.stopImmediatePropagation()"));
assert.ok(mathEditor.includes('className="formula-editor-context-menu"'));
assert.ok(mathEditor.includes("复制 PNG 到剪贴板"));
assert.ok(mathEditor.includes("field.menuItems = []"));

// The symbol designer's sizing is its own package's (custom-symbol-designer/src/ui/designer.css), the same in
// both apps.

// Every OCR command the app registers may be called by its windows: Tauri's ACL refuses a command that no
// permission lists ("Command ... not allowed by ACL"), which only shows when the UI calls it.
{
  const libRs = await source("src-tauri/src/lib.rs");
  const ocrPermissions = await source("src-tauri/permissions/ocr-desktop.toml");
  const registered = [...libRs.matchAll(/^\s*ocr::([a-z_]+),$/gm)].map((match) => match[1]);
  assert.ok(registered.length > 5, "the OCR commands registered in lib.rs");
  for (const command of registered) {
    assert.ok(ocrPermissions.includes(`"${command}"`), `${command} is registered but missing from permissions/ocr-desktop.toml`);
  }
}

console.log("Windows OCR/editor macOS-parity regression passed");
