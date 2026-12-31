import { ChangeEvent, Suspense, lazy, useCallback, useEffect, useRef, useState, type CSSProperties } from "react";
import { createPortal, flushSync } from "react-dom";
import { useDocumentModeStore } from "./stores/documentModeStore";
import { DocumentHistoryButtons } from "./document/DocumentControls";
import { openInDocumentMode, watchSystemOpenRequests } from "./document/documentOpenRequests";
import { chooseDocumentFile, chooseFormulaFile, OPEN_ACCEPT, readFileBytes, useDocumentLibraryStore } from "./document/documentLibraryApi";
import { FORMULA_FILE_OPEN_EVENT, isDocumentJson, isJsonFile, readFormulaFile } from "./document/formulaFile";
import {
  DOCUMENT_COPY_MARKDOWN_EVENT,
  DOCUMENT_EXPORT_PDF_EVENT,
  DOCUMENT_EXPORT_MARKDOWN_EVENT,
  DOCUMENT_NEW_REQUEST_EVENT,
  DOCUMENT_OPEN_REQUEST_EVENT,
  DOCUMENT_SAVE_AS_EVENT,
  DOCUMENT_SAVE_REQUEST_EVENT,
  DOCUMENT_TUTORIAL_EVENT,
} from "./document/documentEvents";
import { useCustomSymbolDesignerStore } from "./stores/customSymbolDesignerStore";

// The custom symbol designer, loaded the first time it is opened.
const LazyCustomSymbolDesignerDialog = lazy(async () => {
  const module = await import("./components/CustomSymbolDesignerDialog");
  return { default: module.CustomSymbolDesignerDialog };
});
import { invoke } from "@tauri-apps/api/core";
import {
  ChevronDown,
  AlertCircle,
  BookOpenText,
  Check,
  ClipboardCopy,
  Code2,
  FileDown,
  FilePlus2,
  FolderOpen,
  GraduationCap,
  History,
  Keyboard,
  Languages,
  Library,
  LoaderCircle,
  Menu,
  PanelLeftClose,
  PanelLeftOpen,
  Redo2,
  RefreshCw,
  Save,
  ScanLine,
  Settings2,
  Undo2,
  X,
} from "lucide-react";
import {
  type MathEditorHandle,
  type MathEditorInsertionTarget,
} from "./editor/MathEditor";
import { SettingsDialog } from "./components/SettingsDialog";
import { HistoryPanel } from "./components/HistoryPanel";
import { HelpManualDialog } from "./components/HelpManualDialog";
// each app's OCR window: the shared one in the desktop apps, the online services' one on the web
import { OcrDialog } from "@platform/OcrDialog";
import { ExportDialog } from "./components/ExportDialog";
import { UpdateDialog } from "./components/UpdateDialog";
import { EditorWorkspace } from "./workspace/EditorWorkspace";
import {
  EDITOR_ZOOM_STEP,
  joinFormulaLines,
  useEditorStore,
} from "./stores/editorStore";
import { useHistoryManager, useHistorySnapshot, useDocumentSession } from "./history/EditorSession";
import {
  createBlankDocumentSnapshot,
  reconcileFormulaLines,
} from "./history/documentHistory";
import type {
  DocumentSnapshot,
  ReplaceDocumentEntry,
} from "./history/historyTypes";
import { copyFormulaLinesUniversal } from "./clipboard/LatexCopyService";
import { normalizeChineseLatex } from "./editor/normalizeChineseLatex";
import type {
  FormulaDocument,
  LatexFormatProfile,
} from "./types/formula";
import { applyDocumentTheme, publishSynchronizedTheme } from "./themeSync";
import { copyFormulaDocumentPngToClipboard } from "./export/pngClipboard";
import { formulaExportErrorMessage } from "./math/latexCompatibility";
import { copyFormulasAsMathMl, type MathMlFormula } from "./export/mathMlClipboard";
import { ask } from "@tauri-apps/plugin-dialog";
import {
  LOCAL_OCR_MODEL,
  availableOcrRecognizerOptions,
  cancelOcrRecognition,
  fileToOcrRequest,
  formatOcrError,
  getOcrProviderConfiguration,
  isOcrAvailable,
  getOcrKeepEquationNumbers,
  isTauriEnvironment,
  setOcrKeepEquationNumbers,
  listenOcrRecognitionProgress,
  normalizeOcrFormulaLines,
  ocrProviderDisplayLabel,
  ocrResultLines,
  ocrResultMarkdown,
  ocrRecognizerSelection,
  parseOcrRecognizerSelection,
  recognizeFormulaImage,
  setActiveOcrProvider,
  warmupOcrModel,
  type OcrProviderId,
} from "./ocr/ocrService";
import {
  checkForUpdates,
  openReleasePage,
  openWebsiteDownload,
  PROJECT_URL,
  skippedUpdateVersion,
  skipUpdateVersion,
  type UpdateCheckResult,
} from "./update/updateService";
import type { NativeUpdateStatus } from "./update/nativeUpdate";
import { readLocalStorage, writeLocalStorage } from "./runtime/safeStorage";
import { childrenFitRow, trackPriorityCollapse } from "./runtime/priorityCollapse";
import { onPlatform } from "./runtime/platformConventions";
// each system's part in the Office integration (add-in setup and hotkeys on macOS, preferences for the add-ins on Windows)
import { AppOfficeIntegration } from "@platform/AppOfficeIntegration";
import { APP_FEATURES } from "@platform/appInfo";
import { nativeUpdater } from "@platform/appUpdate";
import { anywhereHotkeyErrorText, configureAnywhereGlobalHotkey, useAnywhereHotkeyStore } from "./stores/anywhereHotkeyStore";
import {
  captureQuickOcrScreenshot,
  configureSilentOcr,
  normalizeQuickOcrCaptureMode,
  quickOcrCaptureToFile,
  restoreQuickOcrWindow,
  QUICK_OCR_CAPTURE_MODES,
  QUICK_OCR_CAPTURE_MODE_STORAGE_KEY,
  SILENT_OCR_SHORTCUT,
  SILENT_OCR_STORAGE_KEY,
  type QuickOcrCaptureMode,
} from "@platform/quickOcr";
import { installButtonShortcuts, onButtonShortcut } from "./shortcuts/buttonShortcuts";

type InlineOcrStatus = "running" | "cancelling" | "success" | "error" | "cancelled";

interface InlineOcrState {
  status: InlineOcrStatus;
  message: string;
  seconds: number;
  sourceLabel?: string;
}

const APP_HEADER_COLLAPSE_LEVELS = 10;

function documentContentKey() {
  const { title, lines } = useEditorStore.getState();
  return JSON.stringify([
    title,
    lines.map((line) => [line.latex, line.mode, line.displayStyle]),
  ]);
}

function App() {
  const editorRef = useRef<MathEditorHandle>(null);
  const historyManager = useHistoryManager();
  const { openDocumentWithHistory,
    replaceDocumentWithHistory: replaceDocumentTransaction } = useDocumentSession(editorRef);
  const fileInputRef = useRef<HTMLInputElement>(null);
  // Formula content as last saved, opened or newly created; New asks before
  // discarding anything else.
  const savedContentRef = useRef<string | null>(null);
  const newFormulaPendingRef = useRef(false);
  const menuButtonRef = useRef<HTMLButtonElement>(null);
  const appMenuRef = useRef<HTMLDivElement>(null);
  const copyMenuButtonRef = useRef<HTMLButtonElement>(null);
  const copyMenuRef = useRef<HTMLDivElement>(null);
  const [copyMenuAnchor, setCopyMenuAnchor] = useState<DOMRect | null>(null);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [helpOpen, setHelpOpen] = useState(false);
  const [ocrOpen, setOcrOpen] = useState(false);
  const [exportOpen, setExportOpen] = useState(false);
  const [sidebarOpen, setSidebarOpen] = useState(() => window.innerWidth >= 1040);
  const [copyMenuOpen, setCopyMenuOpen] = useState(false);
  const [menuOpen, setMenuOpen] = useState(false);
  const documentLibraryOpen = useDocumentLibraryStore((state) => state.open);
  const setDocumentLibraryOpen = useDocumentLibraryStore((state) => state.setOpen);
  const [keypadMode, setKeypadMode] = useState(false);
  const [updateOpen, setUpdateOpen] = useState(false);
  const [updateChecking, setUpdateChecking] = useState(false);
  const [updateError, setUpdateError] = useState("");
  const [updateResult, setUpdateResult] = useState<UpdateCheckResult | null>(null);
  const [automaticUpdatePrompt, setAutomaticUpdatePrompt] = useState(false);
  // in-app updates (desktop apps): the download and installation, the Office programs to close first, an
  // update that did not finish
  const [nativeUpdateStatus, setNativeUpdateStatus] = useState<NativeUpdateStatus | null>(null);
  const [updateRunningApps, setUpdateRunningApps] = useState<string[]>([]);
  const [updateUnfinished, setUpdateUnfinished] = useState(false);
  const [toast, setToast] = useState("");
  // a dialog of the platform's Office integration is open (it holds the keyboard and the update check)
  const [platformModalOpen, setPlatformModalOpen] = useState(false);
  const [savedPulse, setSavedPulse] = useState(false);
  const [desktopTopToolsMount, setDesktopTopToolsMount] =
    useState<HTMLDivElement | null>(null);
  // document mode: the document's toolbar in the header row (DocumentWorkspace portals it here)
  const [documentToolbarMount, setDocumentToolbarMount] =
    useState<HTMLDivElement | null>(null);
  const [appHeader, setAppHeader] = useState<HTMLElement | null>(null);
  const [sourceDocumentRevision, setSourceDocumentRevision] = useState(0);
  const [activeOcrProvider, setActiveOcrProviderId] =
    useState<OcrProviderId>("local");
  const [silentOcrEnabled, setSilentOcrEnabled] = useState(
    () => readLocalStorage(SILENT_OCR_STORAGE_KEY) === "true",
  );
  const [silentOcrShortcut, setSilentOcrShortcut] = useState(SILENT_OCR_SHORTCUT);
  // 保留编号 (the backend's setting, read once at start)
  const [keepEquationNumbers, setKeepEquationNumbers] = useState(true);
  useEffect(() => {
    if (!isTauriEnvironment()) return;
    getOcrKeepEquationNumbers().then(setKeepEquationNumbers, () => undefined);
  }, []);
  const [quickOcrCaptureMode, setQuickOcrCaptureMode] = useState<QuickOcrCaptureMode>(() => {
    const stored = readLocalStorage(QUICK_OCR_CAPTURE_MODE_STORAGE_KEY);
    return normalizeQuickOcrCaptureMode(stored) ?? QUICK_OCR_CAPTURE_MODES[0].id;
  });
  const [quickOcrCaptureBusy, setQuickOcrCaptureBusy] = useState(false);
  const [inlineOcr, setInlineOcr] = useState<InlineOcrState | null>(null);
  const inlineOcrBusyRef = useRef(false);
  const inlineOcrCancelRequestedRef = useRef(false);
  const inlineOcrRunIdRef = useRef(0);
  const inlineOcrClearTimerRef = useRef<number | null>(null);
  const automaticUpdateCheckRef = useRef(false);
  const initialEditorFocusDoneRef = useRef(false);
  const pngClipboardBusyRef = useRef(false);

  const title = useEditorStore((state) => state.title);
  const setTitle = useEditorStore((state) => state.setTitle);
  const lines = useEditorStore((state) => state.lines);
  const activeLineId = useEditorStore((state) => state.activeLineId);
  const formulaAlignment = useEditorStore((state) => state.formulaAlignment);
  const theme = useEditorStore((state) => state.theme);
  const synchronizedThemeRef = useRef(theme);
  const language = useEditorStore((state) => state.language);
  const customSymbolDesigner = useCustomSymbolDesignerStore();
  const setLanguage = useEditorStore((state) => state.setLanguage);
  const zoom = useEditorStore((state) => state.zoom);
  const setZoom = useEditorStore((state) => state.setZoom);
  const editorLayout = useEditorStore((state) => state.editorLayout);
  const pngExportBackground = useEditorStore(
    (state) => state.pngExportBackground,
  );
  const formulaLetterFont = useEditorStore((state) => state.formulaLetterFont);
  const formulaChineseFont = useEditorStore((state) => state.formulaChineseFont);
  const latexCodeFormat = useEditorStore((state) => state.latexCodeFormat);
  const latexFormatProfile = useEditorStore((state) => state.latexFormatProfile);
  const setLatexFormatProfile = useEditorStore(
    (state) => state.setLatexFormatProfile,
  );
  const addHistory = useEditorStore((state) => state.addHistory);
  const keypadMinimizeOnCopy = useEditorStore((state) => state.keypadMinimizeOnCopy);
  const toDocument = useEditorStore((state) => state.toDocument);
  const checkUpdatesOnStartup = useEditorStore(
    (state) => state.checkUpdatesOnStartup,
  );
  const setCheckUpdatesOnStartup = useEditorStore(
    (state) => state.setCheckUpdatesOnStartup,
  );
  const historyState = useHistorySnapshot();
  const isEn = language === "en";
  const latex = joinFormulaLines(lines);
  const inlineProfileLabel =
    latexFormatProfile.inlineWrapper === "paren" ? "\\( \\)" : "$ $";
  const displayProfileLabel =
    latexFormatProfile.displayWrapper === "bracket"
      ? "\\[ \\]"
      : latexFormatProfile.displayWrapper === "equation"
        ? latexFormatProfile.numbered
          ? "equation"
          : "equation*"
        : "$$ $$";
  const multilineProfileLabel =
    latexFormatProfile.multilineEnvironment +
    (latexFormatProfile.numbered ? "" : "*");
  const latexProfileSummary =
    `${inlineProfileLabel} · ${displayProfileLabel} · ${multilineProfileLabel}`;
  const selectedOcrRecognizer = ocrRecognizerSelection(activeOcrProvider);
  const inlineOcrIsBusy =
    inlineOcr?.status === "running" || inlineOcr?.status === "cancelling";

  const replaceDocumentWithHistory = (after: DocumentSnapshot, source: ReplaceDocumentEntry["source"]) => {
    // new, opened and history documents own the source buffer even if it kept focus or an unfinished draft
    if (source !== "source-apply") setSourceDocumentRevision(revision => revision + 1);
    return replaceDocumentTransaction(after, source);
  };

  // Documents the system hands over (a .md double-clicked, opened with VisualTeX or dropped on the window) open in
  // document mode.
  useEffect(() => watchSystemOpenRequests(), []);

  useEffect(() => {
    if (initialEditorFocusDoneRef.current) return;
    initialEditorFocusDoneRef.current = true;
    const frame = window.requestAnimationFrame(() => {
      const active = document.activeElement;
      const userOwnsFocus =
        active instanceof HTMLElement &&
        active !== document.body &&
        active !== document.documentElement;
      if (userOwnsFocus) return;
      editorRef.current?.focus({ target: "last", moveToEnd: true });
    });
    return () => window.cancelAnimationFrame(frame);
  }, []);

  useEffect(() => {
    const checkpointTimer = window.setInterval(() => {
      historyManager.commitPendingTransaction();
      void historyManager.createCheckpoint("autosave").catch(() => undefined);
    }, 30_000);
    const handleBeforeUnload = () => {
      historyManager.commitPendingTransaction();
      void historyManager.createCheckpoint("before-unload").catch(() => undefined);
    };
    window.addEventListener("beforeunload", handleBeforeUnload);
    return () => {
      window.clearInterval(checkpointTimer);
      window.removeEventListener("beforeunload", handleBeforeUnload);
    };
  }, []);

  useEffect(() => {
    if (synchronizedThemeRef.current === theme) {
      applyDocumentTheme(theme);
    } else {
      synchronizedThemeRef.current = theme;
      publishSynchronizedTheme(theme);
    }
    if (isTauriEnvironment()) {
      void invoke<string>("set_app_theme", { theme }).catch(() => undefined);
    }
  }, [theme]);

  useEffect(() => {
    document.documentElement.lang = isEn ? "en" : "zh-CN";
  }, [isEn]);

  // The header hides its least important items first, and only when the row
  // has no room left (levels are listed in styles/responsive.css).
  useEffect(() => {
    if (!appHeader) return;
    return trackPriorityCollapse(appHeader, {
      maxLevel: APP_HEADER_COLLAPSE_LEVELS,
      fits: (row) => childrenFitRow(row),
    });
  }, [appHeader]);

  useEffect(() => {
    const compactWindow = window.matchMedia("(max-width: 1040px)");
    const handleCompactWindow = (event: MediaQueryListEvent) => {
      if (event.matches) setSidebarOpen(false);
    };
    compactWindow.addEventListener("change", handleCompactWindow);
    return () => compactWindow.removeEventListener("change", handleCompactWindow);
  }, []);

  useEffect(() => {
    if (!latex.trim()) return;
    const timeout = window.setTimeout(() => addHistory(latex), 1800);
    return () => window.clearTimeout(timeout);
  }, [latex, addHistory]);

  useEffect(() => {
    if (!toast) return;
    // Error toasts carry a reason; give longer text time to be read.
    const timeout = window.setTimeout(
      () => setToast(""),
      Math.min(6000, Math.max(1800, toast.length * 100)),
    );
    return () => window.clearTimeout(timeout);
  }, [toast]);

  // The formula input method's system-wide shortcuts (Settings > Keyboard
  // shortcuts), registered with the system at start and whenever they change.
  const anywhereToggleChord = useAnywhereHotkeyStore((state) => state.bindings["anywhere-toggle"]);
  const anywhereDisplayChord = useAnywhereHotkeyStore((state) => state.bindings["anywhere-open-display"]);
  useEffect(() => {
    if (!isTauriEnvironment()) return;
    void configureAnywhereGlobalHotkey("anywhere-toggle", anywhereToggleChord).catch((error) => {
      setToast(`${isEn ? "Formula input method: " : "公式输入法："}${anywhereHotkeyErrorText(error, anywhereToggleChord, null, isEn)}`);
    });
  }, [anywhereToggleChord]);
  useEffect(() => {
    if (!isTauriEnvironment()) return;
    void configureAnywhereGlobalHotkey("anywhere-open-display", anywhereDisplayChord).catch((error) => {
      setToast(`${isEn ? "Formula input method: " : "公式输入法："}${anywhereHotkeyErrorText(error, anywhereDisplayChord, null, isEn)}`);
    });
  }, [anywhereDisplayChord]);

  useEffect(() => {
    if (!isOcrAvailable()) return;
    let cancelled = false;
    void getOcrProviderConfiguration()
      .then((configuration) => {
        if (!cancelled) setActiveOcrProviderId(configuration.activeProvider);
      })
      .catch(() => undefined);
    return () => {
      cancelled = true;
    };
  }, []);

  useEffect(() => {
    if (!isTauriEnvironment()) return;
    let cancelled = false;
    void configureSilentOcr(
      silentOcrEnabled,
      latexCodeFormat,
      quickOcrCaptureMode,
    )
      .then((shortcut) => {
        if (cancelled || !silentOcrEnabled || !shortcut) return;
        setSilentOcrShortcut(shortcut);
      })
      .catch((error) => {
        if (cancelled || !silentOcrEnabled) return;
        setSilentOcrEnabled(false);
        writeLocalStorage(SILENT_OCR_STORAGE_KEY, "false");
        setToast(
          error instanceof Error
            ? error.message
            : String(
                error ||
                  (isEn
                    ? "Unable to enable silent OCR"
                    : "无法启用静默 OCR"),
              ),
        );
      });
    return () => {
      cancelled = true;
    };
  }, [silentOcrEnabled, latexCodeFormat, quickOcrCaptureMode, isEn]);

  useEffect(() => {
    const menu = menuOpen ? appMenuRef.current : copyMenuOpen ? copyMenuRef.current : null;
    const trigger = menuOpen ? menuButtonRef.current : copyMenuButtonRef.current;
    if (!menu || !trigger) return;

    const items = Array.from(
      menu.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'),
    );
    const frame = window.requestAnimationFrame(() => items[0]?.focus());

    const handleMenuKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        setMenuOpen(false);
        setCopyMenuOpen(false);
        trigger.focus({ preventScroll: true });
        return;
      }

      if (event.key !== "ArrowDown" && event.key !== "ArrowUp") return;
      event.preventDefault();
      const currentIndex = items.indexOf(document.activeElement as HTMLButtonElement);
      const direction = event.key === "ArrowDown" ? 1 : -1;
      const nextIndex = currentIndex < 0
        ? 0
        : (currentIndex + direction + items.length) % items.length;
      items[nextIndex]?.focus();
    };

    menu.addEventListener("keydown", handleMenuKeyDown);
    return () => {
      window.cancelAnimationFrame(frame);
      menu.removeEventListener("keydown", handleMenuKeyDown);
    };
  }, [menuOpen, copyMenuOpen]);

  // the LaTeX format menu floats on the body (formula dock): a press anywhere else closes it
  useEffect(() => {
    if (!copyMenuOpen) return;
    const close = (event: PointerEvent) => {
      const target = event.target;
      if (!(target instanceof Node)) return;
      if (copyMenuRef.current?.contains(target) || copyMenuButtonRef.current?.contains(target)) return;
      setCopyMenuOpen(false);
    };
    document.addEventListener("pointerdown", close, true);
    return () => document.removeEventListener("pointerdown", close, true);
  }, [copyMenuOpen]);

  const inlineOcrStatus = inlineOcr?.status;
  useEffect(() => {
    if (inlineOcrStatus !== "running" && inlineOcrStatus !== "cancelling") {
      return;
    }
    const timer = window.setInterval(() => {
      setInlineOcr((current) =>
        current
          ? {
              ...current,
              seconds: current.seconds + 1,
            }
          : current,
      );
    }, 1000);
    return () => window.clearInterval(timer);
  }, [inlineOcrStatus]);

  useEffect(
    () => () => {
      if (inlineOcrClearTimerRef.current !== null) {
        window.clearTimeout(inlineOcrClearTimerRef.current);
      }
    },
    [],
  );

  const scheduleInlineOcrClear = (delay: number) => {
    if (inlineOcrClearTimerRef.current !== null) {
      window.clearTimeout(inlineOcrClearTimerRef.current);
    }
    inlineOcrClearTimerRef.current = window.setTimeout(() => {
      setInlineOcr(null);
      inlineOcrClearTimerRef.current = null;
    }, delay);
  };

  const handleOcrRecognizerChange = async (selection: string) => {
    if (inlineOcrBusyRef.current || quickOcrCaptureBusy) return;
    const parsed = parseOcrRecognizerSelection(selection);
    if (!parsed) return;
    try {
      if (parsed.provider === "local") {
        const saved = await setActiveOcrProvider("local");
        setActiveOcrProviderId(saved.activeProvider);
        void warmupOcrModel().catch(() => undefined);
        return;
      }
      const saved = await setActiveOcrProvider(parsed.provider);
      setActiveOcrProviderId(saved.activeProvider);
      setToast(
        isEn
          ? `OCR recognizer: ${ocrProviderDisplayLabel(saved.activeProvider, true)}`
          : `OCR 识别器：${ocrProviderDisplayLabel(saved.activeProvider, false)}`,
      );
    } catch (error) {
      const message =
        error instanceof Error
          ? error.message
          : typeof error === "string"
            ? error
            : isEn
              ? "Unable to switch OCR recognizer"
              : "无法切换 OCR 识别器";
      setToast(message);
      setOcrOpen(true);
    }
  };

  const cancelInlineOcr = async () => {
    if (!inlineOcrBusyRef.current) return;
    inlineOcrCancelRequestedRef.current = true;
    setInlineOcr((current) =>
      current
        ? {
            ...current,
            status: "cancelling",
            message: isEn ? "Cancelling OCR…" : "正在取消 OCR…",
          }
        : current,
    );
    try {
      await cancelOcrRecognition();
    } catch {
      // The recognition promise will surface the final state. A worker that
      // already exited is equivalent to a successful cancellation.
    }
  };

  const handleEditorImagePaste = async (
    file: File,
    target: MathEditorInsertionTarget,
    source: "paste" | "quick" = "paste",
  ) => {
    if (inlineOcrBusyRef.current) {
      setToast(isEn ? "Another pasted image is being recognized" : "已有一张粘贴图片正在识别");
      return;
    }
    if (!isOcrAvailable()) {
      setToast(isEn ? "OCR is available in the desktop app" : "OCR 仅在桌面应用中可用");
      return;
    }

    if (inlineOcrClearTimerRef.current !== null) {
      window.clearTimeout(inlineOcrClearTimerRef.current);
      inlineOcrClearTimerRef.current = null;
    }

    const runId = ++inlineOcrRunIdRef.current;
    inlineOcrBusyRef.current = true;
    inlineOcrCancelRequestedRef.current = false;
    const usingLocalProvider = activeOcrProvider === "local";
    const remoteSourceLabel = usingLocalProvider
      ? undefined
      : ocrProviderDisplayLabel(activeOcrProvider, isEn);
    setInlineOcr({
      status: "running",
      message: usingLocalProvider
        ? isEn
          ? "Starting local formula recognition…"
          : "正在启动本地公式识别…"
        : isEn
          ? `Sending the image to ${remoteSourceLabel}…`
          : `正在通过 ${remoteSourceLabel} 识别公式…`,
      seconds: 0,
      sourceLabel: remoteSourceLabel,
    });

    let unlisten: (() => void) | undefined;
    try {
      // The native recognition command owns provider and model validation (no status check before each request).
      unlisten = await listenOcrRecognitionProgress((progress) => {
        if (inlineOcrRunIdRef.current !== runId) return;
        setInlineOcr((current) =>
          current
            ? {
                ...current,
                message: progress.message,
              }
            : current,
        );
      });

      const request = await fileToOcrRequest(file);
      if (inlineOcrCancelRequestedRef.current) throw new Error("OCR_CANCELLED");
      const result = await recognizeFormulaImage(request);
      if (
        inlineOcrCancelRequestedRef.current ||
        inlineOcrRunIdRef.current !== runId
      ) {
        throw new Error("OCR_CANCELLED");
      }

      // Document mode takes a local result's Markdown (text and formulas); a place that holds only a formula (a
      // formula row, an open formula in a document) and online results: the formula rows.
      const markdown = ocrResultMarkdown(result);
      const markdownInserted = markdown
        ? editorRef.current?.insertMarkdownAt?.(target, markdown) ?? null
        : null;
      // formula mode: a local result's rows with their kind (each row inline or display as its LaTeX is);
      // online results (and a document's open formula): the formula rows
      const rows = ocrResultLines(result);
      const recognizedLatex = normalizeOcrFormulaLines(result.formulas).join("\n");
      if (markdownInserted === null && !recognizedLatex && !rows) {
        throw new Error(isEn ? "OCR returned an empty formula" : "OCR 没有返回可用公式");
      }

      const editor = editorRef.current;
      const inserted =
        markdownInserted ??
        (rows && editor?.insertRowsAt
          ? editor.insertRowsAt(target, rows, "ocr")
          : editor?.insertLatexAt(target, recognizedLatex, "ocr")) ??
        false;
      if (!inserted) {
        throw new Error(
          isEn
            ? "The formula line was deleted; nothing was inserted"
            : "原公式行已删除，未插入",
        );
      }

      setInlineOcr((current) => ({
        status: "success",
        message: isEn ? "Inserted" : "已插入",
        seconds: current?.seconds ?? 0,
        sourceLabel: current?.sourceLabel,
      }));
      setToast(
        source === "quick"
          ? isEn
            ? "Screenshot converted to LaTeX"
            : "截图已转换为 LaTeX"
          : isEn
            ? "Pasted image converted to LaTeX"
            : "粘贴图片已转换为 LaTeX",
      );
      scheduleInlineOcrClear(1800);
    } catch (error) {
      const errorMessage = formatOcrError(
        error,
        isEn ? "Image OCR failed" : "图片 OCR 失败",
      );
      const cancelled =
        inlineOcrCancelRequestedRef.current || errorMessage.includes("OCR_CANCELLED");
      if (cancelled) {
        setInlineOcr((current) => ({
          status: "cancelled",
          message: isEn ? "OCR cancelled" : "OCR 已取消",
          seconds: current?.seconds ?? 0,
          sourceLabel: current?.sourceLabel,
        }));
        scheduleInlineOcrClear(1200);
      } else {
        const message =
          errorMessage || (isEn ? "Image OCR failed" : "图片 OCR 失败");
        setInlineOcr((current) => ({
          status: "error",
          message,
          seconds: current?.seconds ?? 0,
          sourceLabel: current?.sourceLabel,
        }));
        if (
          usingLocalProvider &&
          /(not installed|OCR_MODEL_MISSING|未安装)/i.test(
            message,
          )
        ) {
          setOcrOpen(true);
        }
        setToast(message);
        scheduleInlineOcrClear(4500);
      }
    } finally {
      unlisten?.();
      if (inlineOcrRunIdRef.current === runId) {
        inlineOcrBusyRef.current = false;
        inlineOcrCancelRequestedRef.current = false;
      }
    }
  };

  const handleQuickOcr = async () => {
    if (inlineOcrBusyRef.current || quickOcrCaptureBusy) {
      setToast(isEn ? "OCR is running" : "OCR 正在进行");
      return;
    }
    const target = editorRef.current?.captureInsertionTarget();
    if (!target) {
      setToast(
        isEn
          ? "Select a formula row first"
          : "请先选择公式行",
      );
      return;
    }

    setQuickOcrCaptureBusy(true);
    try {
      const captureMode =
        QUICK_OCR_CAPTURE_MODES.find((item) => item.id === quickOcrCaptureMode) ??
        QUICK_OCR_CAPTURE_MODES[0];
      setToast(captureMode.waiting[isEn ? 1 : 0]);
      let capture: Awaited<ReturnType<typeof captureQuickOcrScreenshot>> = null;
      try {
        capture = await captureQuickOcrScreenshot(captureMode.id);
      } finally {
        // Quick OCR is an interactive main-app workflow: after the screenshot
        // is committed, return to the editor before recognition/insertion so
        // the user sees the progress and the recognized formula immediately.
        await restoreQuickOcrWindow();
      }
      if (!capture) {
        setToast(captureMode.missed[isEn ? 1 : 0]);
        return;
      }
      await handleEditorImagePaste(
        quickOcrCaptureToFile(capture),
        target,
        "quick",
      );
    } catch (error) {
      setToast(
        formatOcrError(
          error,
          isEn ? "Quick OCR failed" : "快捷 OCR 失败",
        ),
      );
    } finally {
      setQuickOcrCaptureBusy(false);
    }
  };

  const handleQuickOcrCaptureModeChange = (mode: QuickOcrCaptureMode) => {
    setQuickOcrCaptureMode(mode);
    writeLocalStorage(QUICK_OCR_CAPTURE_MODE_STORAGE_KEY, mode);
    setToast(
      (QUICK_OCR_CAPTURE_MODES.find((item) => item.id === mode) ?? QUICK_OCR_CAPTURE_MODES[0]).changed[isEn ? 1 : 0],
    );
  };

  const handleKeepEquationNumbersChange = async (keep: boolean) => {
    try {
      setKeepEquationNumbers(await setOcrKeepEquationNumbers(keep));
      setToast(keep ? (isEn ? "Equation numbers kept" : "保留编号") : isEn ? "Equation numbers removed" : "不保留编号");
    } catch (error) {
      setToast(formatOcrError(error, isEn ? "Unable to save the setting" : "无法保存设置"));
    }
  };

  const handleSilentOcrEnabledChange = (enabled: boolean) => {
    setSilentOcrEnabled(enabled);
    writeLocalStorage(SILENT_OCR_STORAGE_KEY, String(enabled));
    setToast(
      enabled
        ? isEn
          ? `Background OCR on (${silentOcrShortcut})`
          : `后台识别已开启（${silentOcrShortcut}）`
        : isEn
          ? "Silent OCR disabled"
          : "静默 OCR 已关闭",
    );
  };

  useEffect(() => {
    const runQuick = () => void handleQuickOcr();
    window.addEventListener("visualtex-quick-ocr", runQuick);
    return () => {
      window.removeEventListener("visualtex-quick-ocr", runQuick);
    };
  });

  // the chords the user gave the main window's buttons (Settings > Keyboard shortcuts)
  useEffect(
    () => installButtonShortcuts("main", () => useEditorStore.getState().buttonShortcuts),
    [],
  );
  useEffect(() =>
    onButtonShortcut((action) => {
      switch (action) {
        case "quick-ocr":
          void handleQuickOcr();
          break;
        case "ocr":
          setOcrOpen(true);
          break;
        case "copy-latex":
          void handleCopy();
          break;
        case "copy-image":
          void handleCopyPng();
          break;
        case "export":
          setExportOpen(true);
          break;
        case "history":
          setHistoryOpen(true);
          break;
        case "toggle-tiles":
          setSidebarOpen((open) => !open);
          break;
        case "silent-ocr":
          handleSilentOcrEnabledChange(!silentOcrEnabled);
          break;
        case "settings":
          setSettingsOpen(true);
          break;
        case "help":
          setHelpOpen(true);
          break;
      }
    }),
  );

  const updateLatexFormatProfile = (
    patch: Partial<LatexFormatProfile>,
  ) => {
    setLatexFormatProfile(patch);
  };

  const handleCopy = async () => {
    try {
      await copyFormulaLinesUniversal(lines, latexFormatProfile);
      addHistory(latex);
      setToast(isEn ? "Copied" : "已复制");
      return true;
    } catch (reason) {
      setToast(
        reason instanceof Error ? reason.message : isEn
          ? "Could not copy formula source."
          : "无法复制公式源码。",
      );
      return false;
    }
  };

  const handleKeypadCopy = async () => {
    const copied = await handleCopy();
    if (!copied || !keypadMinimizeOnCopy || !isTauriEnvironment()) return;
    try {
      await invoke("minimize_visualtex_main_window");
    } catch {
      setToast(
        isEn
          ? "Copied; the window could not be minimized."
          : "已复制；窗口最小化失败。",
      );
    }
  };

  const handleKeypadModeToggle = async () => {
    const nextMode = !keypadMode;
    setMenuOpen(false);
    setCopyMenuOpen(false);
    if (isTauriEnvironment()) {
      try {
        await invoke("set_main_window_keypad_mode", { enabled: nextMode });
      } catch (cause) {
        const message = cause instanceof Error ? cause.message : String(cause);
        setToast(
          isEn
            ? `Unable to switch keypad window size: ${message}`
            : `切换小键盘窗口尺寸失败：${message}`,
        );
        return;
      }
    }
    setKeypadMode(nextMode);
    window.requestAnimationFrame(() =>
      editorRef.current?.focus({ target: "last", moveToEnd: false }),
    );
  };

  const handleCopyPng = async () => {
    if (pngClipboardBusyRef.current) return;
    pngClipboardBusyRef.current = true;
    try {
      await copyFormulaDocumentPngToClipboard(
        lines.map((line) => line.latex),
        {
          background: pngExportBackground,
          formulaLetterFont,
          formulaChineseFont,
        },
      );
      setToast(isEn ? "PNG copied to Clipboard" : "PNG 已复制到剪贴板");
    } catch (cause) {
      const message = formulaExportErrorMessage(cause, isEn);
      setToast(
        isEn
          ? `Unable to copy PNG: ${message}`
          : `复制 PNG 失败：${message}`,
      );
    } finally {
      pngClipboardBusyRef.current = false;
    }
  };

  const handleCopyMathMl = async (formulas: MathMlFormula[]) => {
    try {
      const count = await copyFormulasAsMathMl(formulas);
      if (!count) return;
      setToast(
        isEn
          ? count > 1 ? `MathML of ${count} formulas copied` : "MathML copied"
          : count > 1 ? `已复制 ${count} 个公式的 MathML` : "MathML 已复制",
      );
    } catch (cause) {
      const message = formulaExportErrorMessage(cause, isEn);
      setToast(isEn ? `Unable to copy MathML: ${message}` : `复制 MathML 失败：${message}`);
    }
  };

  const saveDocument = () => {
    historyManager.commitPendingTransaction();
    void historyManager.createCheckpoint("save-document").catch(() => undefined);
    const document = toDocument();
    const blob = new Blob([JSON.stringify(document, null, 2)], {
      type: "application/json",
    });
    const url = URL.createObjectURL(blob);
    const link = window.document.createElement("a");
    const safeTitle =
      title.trim().replace(/[\\/:*?"<>|]/g, "-") ||
      (isEn ? "Untitled Formula" : "未命名公式");
    link.href = url;
    link.download = safeTitle + ".visualtex.json";
    link.click();
    URL.revokeObjectURL(url);
    savedContentRef.current = documentContentKey();
    setSavedPulse(true);
    setToast(isEn ? "Formula document saved" : "公式文档已保存");
    window.setTimeout(() => setSavedPulse(false), 900);
  };

  const openFormulaDocument = (document: FormulaDocument | null) => {
    try {
      if (!document) throw new Error("invalid");
      openDocumentWithHistory(document);
      setSourceDocumentRevision((revision) => revision + 1);
      savedContentRef.current = documentContentKey();
      setToast(isEn ? "Formula document opened" : "公式文档已打开");
    } catch {
      setToast(
        isEn
          ? "Unable to open: invalid file format"
          : "无法打开：文件格式不正确",
      );
    }
  };

  // Open takes both modes' files, as in document mode: a document is handed to document mode.
  const openChosenFile = async (file: string | File, readText: () => Promise<string>) => {
    if (isJsonFile(typeof file === "string" ? file : file.name)) {
      const text = await readText();
      const formulas = readFormulaFile(text);
      if (formulas || !isDocumentJson(text)) {
        openFormulaDocument(formulas);
        return;
      }
    }
    openInDocumentMode([file]);
  };

  const openDocument = async (event: ChangeEvent<HTMLInputElement>) => {
    const input = event.target;
    const file = input.files?.[0];
    if (!file) return;
    try {
      await openChosenFile(file, () => file.text());
    } finally {
      input.value = "";
    }
  };

  // The app's own dialog, as in document mode: when WebView2 cannot show the file input's dialog, the page is told
  // nothing. The file input is for the browser.
  const chooseDocument = async () => {
    if (!isTauriEnvironment()) {
      fileInputRef.current?.click();
      return;
    }
    try {
      const path = await (keypadMode ? chooseFormulaFile : chooseDocumentFile)(isEn);
      if (path) await openChosenFile(path, async () => new TextDecoder().decode(await readFileBytes(path)));
    } catch (cause) {
      const message = cause instanceof Error ? cause.message : String(cause);
      setToast(isEn ? `Unable to open: ${message}` : `无法打开：${message}`);
    }
  };

  // a formula document chosen in document mode
  const openFormulaDocumentRef = useRef(openFormulaDocument);
  openFormulaDocumentRef.current = openFormulaDocument;
  useEffect(() => {
    const open = (event: Event) => {
      flushSync(() => useDocumentModeStore.getState().setContent("formula"));
      openFormulaDocumentRef.current((event as CustomEvent<FormulaDocument>).detail);
    };
    window.addEventListener(FORMULA_FILE_OPEN_EVENT, open);
    return () => window.removeEventListener(FORMULA_FILE_OPEN_EVENT, open);
  }, []);

  const confirmDiscardUnsaved = async () => {
    const { lines: currentLines } = useEditorStore.getState();
    if (!currentLines.some((line) => line.latex.trim())) return true;
    if (documentContentKey() === savedContentRef.current) return true;
    const message = isEn
      ? "The current formula is not saved. Create a new one?"
      : "当前公式未保存。是否新建？";
    if (!isTauriEnvironment()) return window.confirm(message);
    return ask(message, {
      title: "VisualTeX",
      kind: "warning",
      okLabel: isEn ? "New" : "新建",
      cancelLabel: isEn ? "Cancel" : "取消",
    });
  };

  const newFormula = async () => {
    if (newFormulaPendingRef.current) return;
    newFormulaPendingRef.current = true;
    try {
      if (!(await confirmDiscardUnsaved())) return;
    } finally {
      newFormulaPendingRef.current = false;
    }
    addHistory(latex);
    const after = createBlankDocumentSnapshot(
      isEn ? "Untitled Formula" : "未命名公式",
    );
    replaceDocumentWithHistory(after, "new-document");
    savedContentRef.current = documentContentKey();
    setToast(isEn ? "Created a blank formula" : "已新建空白公式");
  };

  const handleTitleChange = (nextTitle: string) => {
    const beforeTitle = useEditorStore.getState().title;
    setTitle(nextTitle);
    historyManager.recordTitleEdit({
      beforeTitle,
      afterTitle: nextTitle,
    });
  };

  const runMenuAction = (action: () => void) => {
    setMenuOpen(false);
    action();
  };

  const runUpdateCheck = useCallback(async (manual = true) => {
    if (manual) {
      setAutomaticUpdatePrompt(false);
      setUpdateResult(null);
      setUpdateRunningApps([]);
      setUpdateOpen(true);
    }
    setUpdateChecking(true);
    setUpdateError("");
    try {
      const result = await checkForUpdates();
      setUpdateResult(result);
      // the check at start-up stays quiet about a version the user skipped
      if (manual || (result.updateAvailable && result.latestVersion !== skippedUpdateVersion())) {
        setAutomaticUpdatePrompt(!manual && result.updateAvailable);
        setUpdateOpen(true);
      }
    } catch (error) {
      if (manual) {
        setUpdateError(
          error instanceof Error
            ? error.message
            : isEn
              ? "Unable to connect to the update server"
              : "无法连接更新服务器",
        );
        setUpdateOpen(true);
      } else {
        automaticUpdateCheckRef.current = false;
      }
    } finally {
      setUpdateChecking(false);
    }
  }, [isEn]);

  useEffect(() => {
    if (
      !APP_FEATURES.updates ||
      !checkUpdatesOnStartup ||
      platformModalOpen ||
      automaticUpdateCheckRef.current
    ) {
      return;
    }

    let timer = 0;
    const runWhenOnline = () => {
      if (
        automaticUpdateCheckRef.current ||
        !useEditorStore.getState().checkUpdatesOnStartup
      ) {
        return;
      }
      automaticUpdateCheckRef.current = true;
      timer = window.setTimeout(() => void runUpdateCheck(false), 1200);
    };

    window.addEventListener("online", runWhenOnline);
    if (navigator.onLine) runWhenOnline();

    return () => {
      window.clearTimeout(timer);
      window.removeEventListener("online", runWhenOnline);
    };
  }, [checkUpdatesOnStartup, platformModalOpen, runUpdateCheck]);

  // In-app updates: the download's progress, and once per start what the last update did.
  useEffect(() => {
    const updater = nativeUpdater;
    if (!updater || !APP_FEATURES.updates) return;
    const stop = updater.onStatus(setNativeUpdateStatus);
    void updater.status().then(setNativeUpdateStatus, () => undefined);
    void updater.takeOutcome().then((outcome) => {
      if (!outcome) return;
      if (outcome.kind === "updated") {
        setToast(isEn ? `Updated to v${outcome.version}` : `已更新到 v${outcome.version}`);
        return;
      }
      // the installer did not finish: the update is offered again
      setUpdateUnfinished(true);
      automaticUpdateCheckRef.current = true;
      void runUpdateCheck(true);
    }, () => undefined);
    return stop;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const nativeUpdateFailed = useCallback((error: unknown) => {
    const message = error instanceof Error ? error.message : String(error);
    setNativeUpdateStatus((status) => ({
      phase: "failed",
      version: status?.version ?? "",
      downloaded: 0,
      total: status?.total ?? 0,
      error: message,
    }));
  }, []);

  useEffect(() => {
    const handleWindowKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        setMenuOpen(false);
        setCopyMenuOpen(false);
        return;
      }

      if (
        settingsOpen ||
        ocrOpen ||
        historyOpen ||
        exportOpen ||
        platformModalOpen ||
        updateOpen
      ) {
        return;
      }

      const target = event.target instanceof Element ? event.target : null;
      const focusedElement =
        document.activeElement instanceof Element ? document.activeElement : null;
      // Document mode: the document has its own history and file actions.
      if (useDocumentModeStore.getState().content === "document") {
        const documentKey = event.key.toLowerCase();
        const primary = (event.metaKey || event.ctrlKey) && !event.altKey;
        if (primary && ["z", "y", "n", "o", "s"].includes(documentKey)) {
          if (documentKey === "s") {
            event.preventDefault();
            window.dispatchEvent(new Event(event.shiftKey ? DOCUMENT_SAVE_AS_EVENT : DOCUMENT_SAVE_REQUEST_EVENT));
          } else if (documentKey === "o") {
            event.preventDefault();
            window.dispatchEvent(new Event(DOCUMENT_OPEN_REQUEST_EVENT));
          } else if (documentKey === "n") {
            event.preventDefault();
            window.dispatchEvent(new Event(DOCUMENT_NEW_REQUEST_EVENT));
          }
          return;
        }
      }
      const inCodeMirror = Boolean(
        target?.closest(".cm-editor") || focusedElement?.closest(".cm-editor"),
      );
      const primaryModifier = (event.metaKey || event.ctrlKey) && !event.altKey;
      const key = event.key.toLowerCase();
      const requestsUndo = primaryModifier && key === "z" && !event.shiftKey;
      const requestsRedo =
        primaryModifier &&
        ((key === "z" && event.shiftKey) ||
          (key === "y" && !event.shiftKey));

      if (requestsUndo || requestsRedo) {
        if (inCodeMirror) return;
        event.preventDefault();
        if (requestsRedo) historyManager.requestRedo();
        else historyManager.requestUndo();
        return;
      }

      if (!primaryModifier) return;
      // a key the document editor used (Markdown input: the primary key with 0, = or - sets heading levels, as in Typora)
      if (event.defaultPrevented) return;
      if (key === "k" && event.shiftKey) {
        if (!APP_FEATURES.keypadWindow) return;
        event.preventDefault();
        void handleKeypadModeToggle();
      } else if (key === "n") {
        event.preventDefault();
        void newFormula();
      } else if (key === "o") {
        event.preventDefault();
        void chooseDocument();
      } else if (key === "s") {
        event.preventDefault();
        if (keypadMode) void handleKeypadCopy();
        else saveDocument();
      } else if (key === ",") {
        event.preventDefault();
        setSettingsOpen(true);
      } else if (key === "0") {
        event.preventDefault();
        setZoom(1);
      } else if (key === "=" || key === "+") {
        event.preventDefault();
        setZoom(zoom + EDITOR_ZOOM_STEP);
      } else if (key === "-") {
        event.preventDefault();
        setZoom(zoom - EDITOR_ZOOM_STEP);
      }
    };

    window.addEventListener("keydown", handleWindowKeyDown);
    return () => window.removeEventListener("keydown", handleWindowKeyDown);
  }, [
    latex,
    title,
    isEn,
    zoom,
    keypadMode,
    keypadMinimizeOnCopy,
    latexFormatProfile,
    settingsOpen,
    ocrOpen,
    historyOpen,
    exportOpen,
    platformModalOpen,
    updateOpen,
  ]);

  // In the main window the button sits in the formula dock (2026-11-27): the menu floats above it on the body, out
  // of the dock's stacking context and over the menu dismiss layer.
  const renderLatexProfileMenu = (floating?: CSSProperties) =>
    copyMenuOpen ? (
      <div
        ref={copyMenuRef}
        id="copy-format-menu"
        className={"copy-menu code-format-menu latex-profile-menu" + (floating ? " is-floating" : "")}
        style={floating}
        role="dialog"
        aria-label={isEn ? "LaTeX format profile" : "LaTeX 格式配置"}
      >
        <div className="code-format-menu-header">
          <span className="copy-menu-label">
            {isEn ? "Universal LaTeX format" : "通用 LaTeX 格式"}
          </span>
        </div>

        <div className="latex-profile-options">
          <div className="latex-profile-row">
            <span>{isEn ? "Text" : "文字"}</span>
            <div className="latex-profile-segments">
              <button
                type="button"
                className={
                  latexFormatProfile.inlineTextPolicy === "text-command"
                    ? "is-selected"
                    : ""
                }
                data-latex-text-policy="text-command"
                onClick={() =>
                  updateLatexFormatProfile({
                    inlineTextPolicy: "text-command",
                  })
                }
              >
                {"\\text{}"}
              </button>
              <button
                type="button"
                className={
                  latexFormatProfile.inlineTextPolicy === "outside-math"
                    ? "is-selected"
                    : ""
                }
                data-latex-text-policy="outside-math"
                onClick={() =>
                  updateLatexFormatProfile({
                    inlineTextPolicy: "outside-math",
                  })
                }
              >
                {isEn ? "outside" : "公式外"}
              </button>
            </div>
          </div>

          <div className="latex-profile-row">
            <span>{isEn ? "Inline" : "行内"}</span>
            <div className="latex-profile-segments">
              <button
                type="button"
                className={
                  latexFormatProfile.inlineWrapper === "dollar"
                    ? "is-selected"
                    : ""
                }
                data-latex-inline-wrapper="dollar"
                onClick={() =>
                  updateLatexFormatProfile({ inlineWrapper: "dollar" })
                }
              >
                $...$
              </button>
              <button
                type="button"
                className={
                  latexFormatProfile.inlineWrapper === "paren"
                    ? "is-selected"
                    : ""
                }
                data-latex-inline-wrapper="paren"
                onClick={() =>
                  updateLatexFormatProfile({ inlineWrapper: "paren" })
                }
              >
                {"\\(...\\)"}
              </button>
            </div>
          </div>

          <div className="latex-profile-row">
            <span>{isEn ? "Display" : "行间"}</span>
            <div className="latex-profile-segments">
              <button
                type="button"
                className={
                  latexFormatProfile.displayWrapper === "double-dollar"
                    ? "is-selected"
                    : ""
                }
                data-latex-display-wrapper="double-dollar"
                onClick={() =>
                  updateLatexFormatProfile({
                    displayWrapper: "double-dollar",
                  })
                }
              >
                $$...$$
              </button>
              <button
                type="button"
                className={
                  latexFormatProfile.displayWrapper === "bracket"
                    ? "is-selected"
                    : ""
                }
                data-latex-display-wrapper="bracket"
                onClick={() =>
                  updateLatexFormatProfile({ displayWrapper: "bracket" })
                }
              >
                {"\\[...\\]"}
              </button>
              <button
                type="button"
                className={
                  latexFormatProfile.displayWrapper === "equation"
                    ? "is-selected"
                    : ""
                }
                data-latex-display-wrapper="equation"
                onClick={() =>
                  updateLatexFormatProfile({ displayWrapper: "equation" })
                }
              >
                equation
              </button>
            </div>
          </div>

          <div className="latex-profile-row">
            <span>{isEn ? "Number" : "编号"}</span>
            <button
              type="button"
              className={
                "latex-profile-toggle" +
                (latexFormatProfile.numbered ? " is-selected" : "")
              }
              aria-pressed={latexFormatProfile.numbered}
              data-latex-numbered
              onClick={() =>
                updateLatexFormatProfile({
                  numbered: !latexFormatProfile.numbered,
                })
              }
            >
              <span aria-hidden="true">#</span>
              {latexFormatProfile.numbered
                ? isEn
                  ? "on"
                  : "开启"
                : isEn
                  ? "off"
                  : "关闭"}
            </button>
          </div>

          <div className="latex-profile-row">
            <span>{isEn ? "Multi-line" : "多行"}</span>
            <div className="latex-profile-segments">
              <button
                type="button"
                className={
                  latexFormatProfile.multilineEnvironment === "gather"
                    ? "is-selected"
                    : ""
                }
                data-latex-multiline="gather"
                onClick={() =>
                  updateLatexFormatProfile({
                    multilineEnvironment: "gather",
                  })
                }
              >
                gather
              </button>
              <button
                type="button"
                className={
                  latexFormatProfile.multilineEnvironment === "align"
                    ? "is-selected"
                    : ""
                }
                data-latex-multiline="align"
                onClick={() =>
                  updateLatexFormatProfile({
                    multilineEnvironment: "align",
                  })
                }
              >
                align
              </button>
            </div>
          </div>
        </div>

        <div className="latex-profile-summary" data-latex-profile-summary>
          {latexProfileSummary}
        </div>
      </div>
    ) : null;

  const codeFormatControl = (
    <div
      className={
        "copy-control code-format-control" +
        (keypadMode ? " editor-code-format-control" : "")
      }
    >
      <button
        ref={copyMenuButtonRef}
        type="button"
        className={
          keypadMode
            ? "copy-primary code-format-primary icon-only-toolbar-button"
            : "icon-button compact code-format-primary classic-bottom-format"
        }
        aria-expanded={copyMenuOpen}
        aria-haspopup="menu"
        aria-controls="copy-format-menu"
        title={
          isEn
            ? `LaTeX format: ${latexProfileSummary}`
            : `LaTeX 格式：${latexProfileSummary}`
        }
        onClick={(event) => {
          setMenuOpen(false);
          setCopyMenuAnchor(event.currentTarget.getBoundingClientRect());
          setCopyMenuOpen((open) => !open);
        }}
      >
        {keypadMode ? <Code2 size={17} /> : <ChevronDown size={12} strokeWidth={2.2} />}
      </button>
      {keypadMode
        ? renderLatexProfileMenu()
        : copyMenuAnchor &&
          createPortal(
            renderLatexProfileMenu({
              position: "fixed",
              right: Math.max(8, window.innerWidth - copyMenuAnchor.right),
              bottom: Math.max(8, window.innerHeight - copyMenuAnchor.top + 6),
              top: "auto",
            }),
            document.body,
          )}
    </div>
  );

  const keypadShortcut = onPlatform("Ctrl+Shift+K", "⌘⇧K");
  const keypadToggleControl = (
    <button
      type="button"
      className={`keypad-mode-toggle${keypadMode ? " is-active" : ""}`}
      aria-pressed={keypadMode}
      aria-keyshortcuts="Meta+Shift+K Control+Shift+K"
      data-keypad-mode-toggle
      title={
        keypadMode
          ? isEn
            ? `Exit keypad (${keypadShortcut})`
            : `退出小键盘（${keypadShortcut}）`
          : isEn
            ? `Keypad (${keypadShortcut})`
            : `小键盘（${keypadShortcut}）`
      }
      onClick={() => void handleKeypadModeToggle()}
    >
      <Keyboard size={17} />
    </button>
  );

  const workspaceContent = useDocumentModeStore((state) => state.content);
  const setWorkspaceContent = useDocumentModeStore((state) => state.setContent);

  // keypad mode's own header; the main window has these in the formula dock and 视图▾
  const desktopHeaderControls = keypadMode ? (
    <>
      {codeFormatControl}
      {APP_FEATURES.keypadWindow ? keypadToggleControl : null}
    </>
  ) : undefined;

  return (
    <div
      className={
        `app-shell ${editorLayout === "classic" ? "is-classic-app-layout" : "is-standard-app-layout"}` +
        (keypadMode ? " is-keypad-mode" : "")
      }
    >
      <input
        ref={fileInputRef}
        type="file"
        accept={OPEN_ACCEPT}
        className="visually-hidden"
        onChange={openDocument}
      />

      {!keypadMode && (
      <header
        ref={setAppHeader}
        className={
          "app-header" + (menuOpen || copyMenuOpen ? " has-open-menu" : "")
        }
        data-vt-app-header
      >
        <div className="brand-area">
          <button
            ref={menuButtonRef}
            type="button"
            className={"menu-button " + (menuOpen ? "is-active" : "")}
            aria-label={isEn ? "Main menu" : "主菜单"}
            aria-expanded={menuOpen}
            aria-haspopup="menu"
            aria-controls="app-main-menu"
            onClick={() => {
              setCopyMenuOpen(false);
              setMenuOpen((open) => !open);
            }}
          >
            <Menu size={18} />
          </button>
          {workspaceContent === "document" && !keypadMode ? (
            <button
              type="button"
              className={"icon-button document-library-toggle " + (documentLibraryOpen ? "is-active" : "")}
              aria-label={documentLibraryOpen ? (isEn ? "Hide documents" : "隐藏文档库") : isEn ? "Show documents" : "显示文档库"}
              title={documentLibraryOpen ? (isEn ? "Hide documents" : "隐藏文档库") : isEn ? "Show documents" : "显示文档库"}
              aria-pressed={documentLibraryOpen}
              onMouseDown={(event) => event.preventDefault()}
              onClick={() => setDocumentLibraryOpen(!documentLibraryOpen)}
            >
              <Library size={17} />
            </button>
          ) : null}
          {editorLayout !== "classic" ? (
            <button
              type="button"
              className={"icon-button sidebar-toggle " + (sidebarOpen ? "is-active" : "")}
              aria-label={
                sidebarOpen
                  ? isEn
                    ? "Hide formula tools"
                    : "隐藏公式工具"
                  : isEn
                    ? "Show formula tools"
                    : "显示公式工具"
              }
              aria-pressed={sidebarOpen}
              onClick={() => setSidebarOpen((open) => !open)}
            >
              {sidebarOpen ? (
                <PanelLeftClose size={17} />
              ) : (
                <PanelLeftOpen size={17} />
              )}
            </button>
          ) : null}
          <div className="workspace-content-switch" role="tablist" aria-label={isEn ? "Workspace" : "工作区"}>
            <button
              type="button"
              role="tab"
              aria-selected={workspaceContent === "formula"}
              className={workspaceContent === "formula" ? "is-active" : ""}
              onClick={() => setWorkspaceContent("formula")}
            >
              {isEn ? "Formulas" : "公式"}
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={workspaceContent === "document"}
              className={workspaceContent === "document" ? "is-active" : ""}
              onClick={() => setWorkspaceContent("document")}
            >
              {isEn ? "Document" : "文档"}
            </button>
          </div>

          {menuOpen && (
            <div
              ref={appMenuRef}
              id="app-main-menu"
              className="app-menu-popover"
              role="menu"
              aria-label={isEn ? "VisualTeX menu" : "VisualTeX 菜单"}
            >
              <div className="app-menu-heading">
                <strong>VisualTeX</strong>
                <span>
                  {workspaceContent === "document"
                    ? isEn ? "Document" : "文档"
                    : isEn ? "Formula workspace" : "公式工作区"}
                </span>
              </div>
              {workspaceContent === "document" ? (<>
              <button type="button" role="menuitem" onClick={() => runMenuAction(() => setDocumentLibraryOpen(!documentLibraryOpen))}>
                {documentLibraryOpen ? <PanelLeftClose size={16} /> : <PanelLeftOpen size={16} />}
                <span>{documentLibraryOpen ? (isEn ? "Hide documents" : "隐藏文档库") : isEn ? "Show documents" : "显示文档库"}</span>
              </button>
              <button type="button" role="menuitem" onClick={() => runMenuAction(() => window.dispatchEvent(new Event(DOCUMENT_NEW_REQUEST_EVENT)))}>
                <FilePlus2 size={16} />
                <span>{isEn ? "New document" : "新建文档"}</span>
                <kbd>{onPlatform("Ctrl+N", "⌘N")}</kbd>
              </button>
              <button type="button" role="menuitem" onClick={() => runMenuAction(() => window.dispatchEvent(new Event(DOCUMENT_OPEN_REQUEST_EVENT)))}>
                <FolderOpen size={16} />
                <span>{isEn ? "Open document" : "打开文档"}</span>
                <kbd>{onPlatform("Ctrl+O", "⌘O")}</kbd>
              </button>
              <button type="button" role="menuitem" onClick={() => runMenuAction(() => window.dispatchEvent(new Event(DOCUMENT_SAVE_REQUEST_EVENT)))}>
                <Save size={16} />
                <span>{isEn ? "Save document" : "保存文档"}</span>
                <kbd>{onPlatform("Ctrl+S", "⌘S")}</kbd>
              </button>
              <button type="button" role="menuitem" onClick={() => runMenuAction(() => window.dispatchEvent(new Event(DOCUMENT_SAVE_AS_EVENT)))}>
                <Save size={16} />
                <span>{isEn ? "Save as…" : "另存为…"}</span>
                <kbd>{onPlatform("Ctrl+Shift+S", "⇧⌘S")}</kbd>
              </button>
              <button type="button" role="menuitem" onClick={() => runMenuAction(() => window.dispatchEvent(new Event(DOCUMENT_EXPORT_MARKDOWN_EVENT)))}>
                <FileDown size={16} />
                <span>{isEn ? "Export Markdown" : "导出 Markdown"}</span>
                <kbd>.md</kbd>
              </button>
              <button type="button" role="menuitem" onClick={() => runMenuAction(() => window.dispatchEvent(new Event(DOCUMENT_COPY_MARKDOWN_EVENT)))}>
                <ClipboardCopy size={16} />
                <span>{isEn ? "Copy as Markdown" : "复制为 Markdown"}</span>
              </button>
              <button type="button" role="menuitem" onClick={() => runMenuAction(() => window.dispatchEvent(new Event(DOCUMENT_EXPORT_PDF_EVENT)))}>
                <FileDown size={16} />
                <span>{isEn ? "Export PDF" : "导出 PDF"}</span>
                <kbd>.pdf</kbd>
              </button>
              </>) : (<>
              <button type="button" role="menuitem" onClick={() => runMenuAction(() => void newFormula())}>
                <FilePlus2 size={16} />
                <span>{isEn ? "New formula" : "新建公式"}</span>
                <kbd>{onPlatform("Ctrl+N", "⌘N")}</kbd>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() =>
                  runMenuAction(() => void chooseDocument())
                }
              >
                <FolderOpen size={16} />
                <span>{isEn ? "Open document" : "打开文档"}</span>
                <kbd>{onPlatform("Ctrl+O", "⌘O")}</kbd>
              </button>
              <button type="button" role="menuitem" onClick={() => runMenuAction(saveDocument)}>
                <Save size={16} />
                <span>{isEn ? "Save document" : "保存文档"}</span>
                <kbd>{onPlatform("Ctrl+S", "⌘S")}</kbd>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => runMenuAction(() => setExportOpen(true))}
              >
                <FileDown size={16} />
                <span>{isEn ? "Export…" : "导出…"}</span>
                <kbd>MD/SVG/PNG</kbd>
              </button>
              </>)}
              <div className="app-menu-divider" />
              <button
                type="button"
                role="menuitem"
                onClick={() => runMenuAction(() => setHistoryOpen(true))}
              >
                <History size={16} />
                <span>{isEn ? "Formula history" : "公式历史"}</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => runMenuAction(() => setOcrOpen(true))}
              >
                <ScanLine size={16} />
                <span>{isEn ? "Formula image OCR" : "图片公式识别"}</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => runMenuAction(() => setSettingsOpen(true))}
              >
                <Settings2 size={16} />
                <span>{isEn ? "Settings" : "设置"}</span>
              </button>
              {workspaceContent === "document" && (
                <button type="button" role="menuitem" onClick={() => runMenuAction(() => window.dispatchEvent(new Event(DOCUMENT_TUTORIAL_EVENT)))}>
                  <GraduationCap size={16} />
                  <span>{isEn ? "Document tutorials" : "文档教程"}</span>
                </button>
              )}
              <button
                type="button"
                role="menuitem"
                onClick={() => runMenuAction(() => setHelpOpen(true))}
              >
                <BookOpenText size={16} />
                <span>{isEn ? "Help Manual" : "帮助手册"}</span>
              </button>
              {APP_FEATURES.updates && (
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => runMenuAction(() => void runUpdateCheck(true))}
                >
                  <RefreshCw size={16} />
                  <span>{isEn ? "Check for updates" : "检查更新"}</span>
                </button>
              )}
              <div className="app-menu-divider" />
              <div className="app-menu-language">
                <span>
                  <Languages size={15} />
                  {isEn ? "Language" : "语言"}
                </span>
                <div>
                  <button
                    type="button"
                    role="menuitemradio"
                    aria-checked={language === "cn"}
                    className={language === "cn" ? "is-active" : ""}
                    onClick={() => setLanguage("cn")}
                  >
                    CN
                  </button>
                  <button
                    type="button"
                    role="menuitemradio"
                    aria-checked={language === "en"}
                    className={language === "en" ? "is-active" : ""}
                    onClick={() => setLanguage("en")}
                  >
                    ENG
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>

        {workspaceContent === "document" ? (
          <div ref={setDocumentToolbarMount} className="document-toolbar-slot" data-document-toolbar-slot />
        ) : (
        <div className="document-title-area">
          <input
            value={title}
            onChange={(event) => handleTitleChange(event.target.value)}
            onBlur={() => historyManager.commitPendingTransaction()}
            aria-label={isEn ? "Formula document title" : "公式文档标题"}
          />
          <span
            className={"save-state " + (savedPulse ? "is-saved" : "")}
            aria-label={isEn ? "Saved" : "已保存"}
            title={isEn ? "Saved" : "已保存"}
          >
            <Check size={13} />
          </span>
        </div>
        )}

        <div className="header-actions">
          {workspaceContent === "document" && (
          <div className="action-group edit-actions">
            <DocumentHistoryButtons isEn={isEn} />
          </div>
          )}
          {workspaceContent === "formula" && (<>
          <div className="action-group edit-actions">
            <button
              type="button"
              className="icon-button"
              onClick={() => historyManager.requestUndo()}
              disabled={
                !historyState.canUndo ||
                historyState.isReplaying
              }
              aria-label={isEn ? "Undo" : "撤销"}
              title={isEn ? `Undo (${onPlatform("Ctrl+Z", "⌘Z")})` : `撤销 (${onPlatform("Ctrl+Z", "⌘Z")})`}
            >
              <Undo2 size={17} />
            </button>
            <button
              type="button"
              className="icon-button"
              onClick={() => historyManager.requestRedo()}
              disabled={
                !historyState.canRedo ||
                historyState.isReplaying
              }
              aria-label={isEn ? "Redo" : "重做"}
              title={isEn ? `Redo (${onPlatform("Ctrl+Y / Ctrl+Shift+Z", "⌘⇧Z")})` : `重做 (${onPlatform("Ctrl+Y / Ctrl+Shift+Z", "⌘⇧Z")})`}
            >
              <Redo2 size={17} />
            </button>
          </div>
          </>)}
          <div
            ref={setDesktopTopToolsMount}
            className="desktop-top-tools-mount"
            data-desktop-top-tools-mount
          />
          <button type="button" className="icon-button settings-toggle" onClick={() => setSettingsOpen(true)} aria-label={isEn ? "Settings" : "设置"} title={isEn ? `Settings (${onPlatform("Ctrl+,", "⌘,")})` : `设置 (${onPlatform("Ctrl+,", "⌘,")})`}>
            <Settings2 size={17} />
          </button>
        </div>
      </header>
      )}

      {menuOpen && (
        <button
          type="button"
          className="menu-dismiss-layer"
          aria-label={isEn ? "Close menu" : "关闭菜单"}
          onClick={() => {
            setMenuOpen(false);
            setCopyMenuOpen(false);
          }}
        />
      )}

      <EditorWorkspace
        mode="desktop"
        desktopHeaderControls={desktopHeaderControls}
        latexFormatControl={keypadMode ? undefined : codeFormatControl}
        desktopTopToolsMount={desktopTopToolsMount}
        documentToolbarMount={keypadMode ? null : documentToolbarMount}
        keypadMode={keypadMode}
        showUpdateActions={APP_FEATURES.updates}
        showOfficeActions={false}
        showOcrActions
        onOpenImageOcr={() => setOcrOpen(true)}
        onKeypadToggle={APP_FEATURES.keypadWindow ? () => void handleKeypadModeToggle() : undefined}
        keypadShortcut={keypadShortcut}
        editorRef={editorRef}
        sidebarOpen={sidebarOpen}
        onSidebarOpenChange={setSidebarOpen}
        onPasteImage={handleEditorImagePaste}
        onCopyPng={handleCopyPng}
        onCopyMathMl={handleCopyMathMl}
        onCopy={async () => {
          await handleCopy();
        }}
        onReplaceDocument={replaceDocumentWithHistory}
        sourceDocumentRevision={sourceDocumentRevision}
        ocrRecognizer={selectedOcrRecognizer}
        ocrRecognizers={availableOcrRecognizerOptions()}
        ocrBusy={inlineOcrIsBusy || quickOcrCaptureBusy}
        onOcrRecognizerChange={(recognizer) =>
          void handleOcrRecognizerChange(recognizer)
        }
        onQuickOcr={APP_FEATURES.screenOcr ? () => void handleQuickOcr() : undefined}
        quickOcrCaptureMode={quickOcrCaptureMode}
        onQuickOcrCaptureModeChange={APP_FEATURES.screenOcr ? handleQuickOcrCaptureModeChange : undefined}
        silentOcrEnabled={silentOcrEnabled}
        silentOcrShortcut={silentOcrShortcut}
        onSilentOcrEnabledChange={handleSilentOcrEnabledChange}
        keepEquationNumbers={keepEquationNumbers}
        onKeepEquationNumbersChange={isTauriEnvironment() ? (keep) => void handleKeepEquationNumbersChange(keep) : undefined}
        ocrOverlay={
          inlineOcr ? (
            <div
              className={`inline-ocr-progress is-${inlineOcr.status}`}
              role="status"
              aria-live="polite"
            >
              <span className="inline-ocr-progress-icon">
                {inlineOcr.status === "running" ||
                inlineOcr.status === "cancelling" ? (
                  <LoaderCircle size={17} className="is-spinning" />
                ) : inlineOcr.status === "success" ? (
                  <Check size={17} />
                ) : inlineOcr.status === "error" ? (
                  <AlertCircle size={17} />
                ) : (
                  <X size={17} />
                )}
              </span>
              <div>
                <strong>{inlineOcr.message}</strong>
                <span>
                  {inlineOcr.sourceLabel ??
                    (isEn ? LOCAL_OCR_MODEL.labelEn : LOCAL_OCR_MODEL.labelZh)}
                  {" · "}
                  {inlineOcr.seconds}
                  {isEn ? "s" : " 秒"}
                </span>
              </div>
              {inlineOcrIsBusy ? (
                <button
                  type="button"
                  className="inline-ocr-cancel"
                  onClick={cancelInlineOcr}
                  disabled={inlineOcr.status === "cancelling"}
                >
                  <X size={13} />
                  {isEn ? "Cancel" : "取消"}
                </button>
              ) : (
                <button
                  type="button"
                  className="inline-ocr-dismiss"
                  onClick={() => setInlineOcr(null)}
                  aria-label={isEn ? "Dismiss OCR status" : "关闭 OCR 状态"}
                >
                  <X size={13} />
                </button>
              )}
            </div>
          ) : null
        }
      />

      <ExportDialog
        open={exportOpen}
        title={title}
        formulas={lines.map((line) => line.latex)}
        language={language}
        onClose={() => setExportOpen(false)}
        onNotify={setToast}
      />
      <HelpManualDialog
        open={helpOpen}
        language={language}
        onClose={() => setHelpOpen(false)}
      />
      <SettingsDialog
        open={settingsOpen}
        onClose={() => setSettingsOpen(false)}
        onCheckForUpdates={() => {
          setSettingsOpen(false);
          void runUpdateCheck(true);
        }}
      />
      <HistoryPanel
        open={historyOpen}
        onClose={() => setHistoryOpen(false)}
        onRestore={(item) => {
          const restored = item.lines?.length
            ? item.lines.map((line) => ({
                latex: normalizeChineseLatex(line.latex),
                mode: line.mode,
              }))
            : item.latex
                .replace(/\r\n?/g, "\n")
                .split("\n")
                .map((latex) => ({ latex: normalizeChineseLatex(latex), mode: undefined }));
          const nextLines = reconcileFormulaLines(
            restored.map((line) => line.latex),
            lines,
            restored.map((line) => line.mode),
          );
          const nextActiveLineId = nextLines.some(
            (line) => line.id === activeLineId,
          )
            ? activeLineId
            : nextLines[0]?.id ?? null;
          replaceDocumentWithHistory(
            {
              title,
              lines: nextLines,
              activeLineId: nextActiveLineId,
              formulaAlignment,
              selectionByLineId:
                editorRef.current?.getSelectionMap() ?? {},
            },
            "history-restore",
          );
          setHistoryOpen(false);
          setToast(isEn ? "Formula restored" : "已恢复历史公式");
        }}
      />
      <OcrDialog
        open={ocrOpen}
        language={language}
        onClose={() => setOcrOpen(false)}
        onInsert={(value) => editorRef.current?.insertLatex(value, "ocr")}
        onAppend={(value) => editorRef.current?.appendLatex(value, "ocr")}
        onInsertRows={editorRef.current?.insertRows ? (rows) => editorRef.current?.insertRows?.(rows, "ocr") : undefined}
        onAppendRows={editorRef.current?.appendRows ? (rows) => editorRef.current?.appendRows?.(rows, "ocr") : undefined}
        onInsertMarkdown={
          workspaceContent === "document"
            ? (markdown) => editorRef.current?.insertMarkdownAt?.(null, markdown) === true
            : undefined
        }
        onNotify={setToast}
        onProviderConfigurationChange={(configuration) =>
          setActiveOcrProviderId(configuration.activeProvider)
        }
      />
      <AppOfficeIntegration
        language={language}
        onToast={setToast}
        onModalOpenChange={setPlatformModalOpen}
      />
      <UpdateDialog
        open={updateOpen}
        language={language}
        checking={updateChecking}
        error={updateError}
        result={updateResult}
        checkOnStartup={checkUpdatesOnStartup}
        automaticPrompt={automaticUpdatePrompt}
        onCheckOnStartupChange={setCheckUpdatesOnStartup}
        onRetry={() => void runUpdateCheck(true)}
        onOpenRelease={() => {
          if (!updateResult) return;
          void openReleasePage(updateResult.releaseUrl).catch((error) => {
            setUpdateError(
              error instanceof Error
                ? error.message
                : isEn
                  ? "Unable to open the download page"
                  : "无法打开下载页面",
            );
          });
        }}
        onOpenWebsite={() => {
          void openWebsiteDownload().catch((error) => {
            setUpdateError(
              error instanceof Error
                ? error.message
                : isEn
                  ? "Unable to open the download page"
                  : "无法打开下载页面",
            );
          });
        }}
        onSkipVersion={() => {
          if (updateResult) skipUpdateVersion(updateResult.latestVersion);
          setUpdateOpen(false);
          setUpdateUnfinished(false);
        }}
        onOpenProject={() => {
          void openReleasePage(PROJECT_URL).catch((error) => {
            setUpdateError(
              error instanceof Error
                ? error.message
                : isEn
                  ? "Unable to open the project page"
                  : "无法打开项目页面",
            );
          });
        }}
        onClose={() => {
          setUpdateOpen(false);
          setUpdateUnfinished(false);
        }}
        install={
          nativeUpdater
            ? {
                status: nativeUpdateStatus,
                runningApps: updateRunningApps,
                unfinished: updateUnfinished,
                onDownload: () => {
                  setUpdateRunningApps([]);
                  setUpdateUnfinished(false);
                  void nativeUpdater?.download().then(setNativeUpdateStatus, nativeUpdateFailed);
                },
                onCancel: () => {
                  void nativeUpdater?.cancel().then(setNativeUpdateStatus, nativeUpdateFailed);
                },
                onInstall: (force) => {
                  void nativeUpdater
                    ?.install(force)
                    .then(
                      (start) => setUpdateRunningApps(start.started ? [] : start.runningApps),
                      nativeUpdateFailed,
                    );
                },
              }
            : null
        }
      />

      {historyOpen && (
        <div className="panel-backdrop" onClick={() => setHistoryOpen(false)} />
      )}
      {customSymbolDesigner.activated ? (
        <Suspense fallback={null}>
          <LazyCustomSymbolDesignerDialog
            open={customSymbolDesigner.open}
            language={language}
            onClose={customSymbolDesigner.closeDesigner}
          />
        </Suspense>
      ) : null}
      {toast && (
        <div className="toast">
          <Check size={15} />
          {toast}
        </div>
      )}
    </div>
  );
}

export default App;
