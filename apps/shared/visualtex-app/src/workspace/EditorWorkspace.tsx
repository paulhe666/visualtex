import {
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
  type PointerEvent as ReactPointerEvent,
  type ReactNode,
} from "react";
import { createPortal } from "react-dom";
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  Braces,
  Camera,
  Code2,
  Copy,
  EyeOff,
  FileDown,
  Italic,
  Minus,
  MoveHorizontal,
  PanelBottomClose,
  PanelBottomOpen,
  PanelRightOpen,
  Paintbrush,
  Plus,
  ScanLine,
  X,
} from "lucide-react";
import {
  MathEditor,
  type MathEditorSelectionFormat,
  type MathEditorSelectionTarget,
} from "../editor/MathEditor";
import { DocumentWorkspace } from "../document/DocumentWorkspace";
import { DocumentControls } from "../document/DocumentControls";
import { DocumentSourceView } from "../document/DocumentSourceView";
import { DOCUMENT_COPY_MARKDOWN_EVENT } from "../document/documentEvents";
import { useDocumentModeStore } from "../stores/documentModeStore";
import { stepDocumentZoom, useDocumentEditorStore, DOCUMENT_ZOOMS } from "../stores/documentEditorStore";
import { InputBehaviorMenu } from "../components/InputBehaviorMenu";
import { trackHorizontalOverflow } from "../runtime/horizontalOverflowState";
import { trackPriorityCollapse } from "../runtime/priorityCollapse";
import { readLocalStorage, writeLocalStorage } from "../runtime/safeStorage";
import { FormulaToolbar } from "../toolbar/FormulaToolbar";
import { LatexSourceEditor } from "../source-editor/LatexSourceEditor";
import { formatLatexSourceForEditor } from "../source-editor/latexSourceEditorSupport";
import {
  DEFAULT_CLASSIC_DOCK_HEIGHT,
  DEFAULT_CLASSIC_TILE_WIDTH,
  EDITOR_ZOOM_STEP,
  MAX_CLASSIC_DOCK_HEIGHT,
  MAX_CLASSIC_TILE_WIDTH,
  MAX_EDITOR_ZOOM,
  MIN_CLASSIC_DOCK_HEIGHT,
  MIN_CLASSIC_TILE_WIDTH,
  MIN_EDITOR_ZOOM,
  useEditorStore,
} from "../stores/editorStore";
import { onButtonShortcut } from "../shortcuts/buttonShortcuts";
import {
  formatFormulaLinesUniversal,
  parseUniversalLatexSourceDraft,
} from "../clipboard/LatexCopyService";
import { normalizeChineseLatex } from "../editor/normalizeChineseLatex";
import { storedLatexToUser, userLatexToStored } from "../math/examZhSymbols";
import { reconcileFormulaLines } from "../history/documentHistory";
import { useHistorySnapshot } from "../history/EditorSession";
import type { FormulaAlignment, FormulaLine } from "../types/formula";
import { normalizeCustomFormulaColor } from "./formulaColor";
import type { EditorWorkspaceProps } from "./workspaceTypes";
import { onPlatform, primaryModifierOnly } from "../runtime/platformConventions";
import { QUICK_OCR_CAPTURE_MODES, SILENT_OCR_SHORTCUT } from "@platform/quickOcr";
import {
  readWorkspacePanelOpen,
  writeWorkspacePanelOpen,
} from "./workspacePanelPreferences";

const formulaTextColorPresets = [
  "#111827",
  "#dc2626",
  "#ea580c",
  "#ca8a04",
  "#16a34a",
  "#0891b2",
  "#2563eb",
  "#7c3aed",
  "#db2777",
] as const;

type ClassicResizeTarget = "tiles" | "dock";

const compactOfficeTileBreakpoint = 760;
const compactOfficeEditorReserve = 220;
const officeTileShare = 0.45;

// The formula canvas is the primary surface. In the Office editor the tile
// rail may take at most 45% of the workspace (never less than its minimum
// width), so the canvas is not squeezed narrower than the rail; a rail
// widened in a large window is narrowed again when the window shrinks.
function classicTileWidthMaximum(
  workspaceWidth: number,
  isOfficeWorkspace: boolean,
) {
  const compactOffice =
    isOfficeWorkspace && window.innerWidth <= compactOfficeTileBreakpoint;
  const byReserve =
    workspaceWidth - (compactOffice ? compactOfficeEditorReserve : 360);
  const limit = isOfficeWorkspace
    ? Math.min(byReserve, Math.floor(workspaceWidth * officeTileShare))
    : byReserve;
  return Math.max(MIN_CLASSIC_TILE_WIDTH, limit);
}

// Bottom bar (formatting strip | panel tabs | actions). Level 0 keeps the
// labelled tabs (centred in the desktop classic layout), level 1 puts the
// labelled tabs next to the actions, level 2 turns them into icons; after
// that the formatting strip scrolls sideways.
const BOTTOM_BAR_COLLAPSE_LEVELS = 2;
const bottomBarGap = 10;

function bottomBarFits(bar: HTMLElement, level: number) {
  const width = (element: Element | null | undefined) =>
    element?.getBoundingClientRect().width ?? 0;
  const style = window.getComputedStyle(bar);
  const inner =
    bar.clientWidth -
    (Number.parseFloat(style.paddingLeft) || 0) -
    (Number.parseFloat(style.paddingRight) || 0);
  const strip = width(bar.querySelector("[data-vt-bar-strip]")?.firstElementChild);
  const tabs = width(bar.querySelector("[data-vt-bar-tabs]"));
  const actions = width(bar.querySelector("[data-vt-bar-actions]"));
  if (level === 0 && bar.dataset.vtBarCentred === "true") {
    const side = (inner - tabs) / 2 - bottomBarGap;
    return strip <= side && actions <= side;
  }
  return strip + tabs + actions + bottomBarGap * 2 <= inner;
}

// Standard layout: width of the formula tools / tiles panel, set by dragging
// the divider beside it. The editor always keeps standardEditorReserve.
const DEFAULT_STANDARD_PANEL_WIDTH = 252;
const MIN_STANDARD_PANEL_WIDTH = 200;
const standardEditorReserve = 300;
const standardPanelWidthStorageKey = (mode: string) =>
  `visualtex.standard-panel-width.${mode}`;

function readStandardPanelWidth(mode: string) {
  const stored = Number(readLocalStorage(standardPanelWidthStorageKey(mode)));
  return Number.isFinite(stored) && stored >= MIN_STANDARD_PANEL_WIDTH
    ? Math.round(stored)
    : DEFAULT_STANDARD_PANEL_WIDTH;
}

// Office editor header (font size | tools | undo, cancel, apply). Its groups
// stretch, so the needed width is the sum of the individual controls.
// levels 1-6: responsive.css; 7: a platform's own header controls (src/platform/styles.css)
const OFFICE_HEADER_COLLAPSE_LEVELS = 7;
const officeHeaderItems =
  ".pane-title-group > *, .canvas-tool-group > *, .office-inline-actions";

function officeHeaderFits(header: HTMLElement) {
  const style = window.getComputedStyle(header);
  const gap = Number.parseFloat(style.columnGap) || 0;
  let required =
    (Number.parseFloat(style.paddingLeft) || 0) +
    (Number.parseFloat(style.paddingRight) || 0);
  let count = 0;
  header.querySelectorAll<HTMLElement>(officeHeaderItems).forEach((item) => {
    const width = item.getBoundingClientRect().width;
    if (width <= 0) return;
    required += width;
    count += 1;
  });
  required += gap * Math.max(0, count - 1);
  return required <= header.clientWidth + 0.5;
}

const customFormulaTextColorsStorageKey = "visualtex-custom-formula-text-colors";
const maximumCustomFormulaColors = 8;

/** A formatting button's tooltip: its name, then what Ctrl+click (Command+click on macOS) turns on. */
function formulaModeTitle(isEn: boolean, name: string, mode: string) {
  return isEn
    ? `${name}\n${onPlatform("Ctrl", "⌘")}+click: ${mode}`
    : `${name}\n${onPlatform("Ctrl", "⌘")}+左键：${mode}`;
}

/** "A" over a bar in the chosen font color (the bar's color: --formula-format-color). */
function FontColorIcon() {
  return (
    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path d="m6 15 6-12 6 12" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" />
      <path d="M8.2 11h7.6" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" />
      <rect x="3" y="18.5" width="18" height="3.5" rx="1" fill="var(--formula-format-color, currentColor)" />
    </svg>
  );
}

function PortalOrInline({
  target,
  children,
}: {
  target: HTMLElement | null;
  children: ReactNode;
}) {
  return target ? createPortal(children, target) : children;
}

function clampPanelSize(value: number, minimum: number, maximum: number) {
  return Math.min(maximum, Math.max(minimum, value));
}

function loadCustomFormulaColors(storageKey: string) {
  try {
    const parsed = JSON.parse(localStorage.getItem(storageKey) ?? "[]");
    if (!Array.isArray(parsed)) return [];
    return Array.from(
      new Set(parsed.map(normalizeCustomFormulaColor).filter(Boolean)),
    ).slice(0, maximumCustomFormulaColors) as string[];
  } catch {
    return [];
  }
}

function persistCustomFormulaColors(storageKey: string, colors: string[]) {
  try {
    localStorage.setItem(storageKey, JSON.stringify(colors));
  } catch {
    // Custom colors still work for the current session without storage.
  }
}

export function EditorWorkspace({
  mode,
  showFileActions,
  showOfficeActions,
  showOcrActions,
  officeHeaderLeadingControls,
  officeHeaderTrailingActions,
  desktopHeaderControls,
  desktopTopToolsMount,
  keypadMode = false,
  onOpenExport,
  editorRef,
  editorInstanceKey,
  sourceDocumentRevision = 0,
  reuseEditorLineSlots = false,
  sidebarOpen,
  onSidebarOpenChange,
  onPasteImage,
  onCopyPng,
  onCopyMathMl,
  onCopy,
  onReplaceDocument,
  ocrRecognizer,
  ocrRecognizers = [],
  ocrBusy = false,
  onOcrRecognizerChange,
  onQuickOcr,
  quickOcrCaptureMode = QUICK_OCR_CAPTURE_MODES[0].id,
  onQuickOcrCaptureModeChange,
  silentOcrEnabled = false,
  silentOcrShortcut = SILENT_OCR_SHORTCUT,
  onSilentOcrEnabledChange,
  ocrOverlay,
}: EditorWorkspaceProps) {
  const [quickOcrModeMenuOpen, setQuickOcrModeMenuOpen] = useState(false);
  const quickOcrModeMenuRef = useRef<HTMLDivElement>(null);
  const [classicDockOpen, setClassicDockOpenState] = useState(() =>
    readWorkspacePanelOpen(mode, "toolbar"),
  );
  const setClassicDockOpen = (
    next: boolean | ((current: boolean) => boolean),
  ) => {
    setClassicDockOpenState((current) => {
      const resolved = typeof next === "function" ? next(current) : next;
      writeWorkspacePanelOpen(mode, "toolbar", resolved);
      return resolved;
    });
  };
  const [officeFormattingMount, setOfficeFormattingMount] =
    useState<HTMLDivElement | null>(null);
  const [desktopClassicControlsMount, setDesktopClassicControlsMount] =
    useState<HTMLDivElement | null>(null);
  const [bottomBar, setBottomBar] = useState<HTMLElement | null>(null);
  const [officeHeader, setOfficeHeader] = useState<HTMLElement | null>(null);
  const [standardPanelWidth, setStandardPanelWidth] = useState(() =>
    readStandardPanelWidth(mode),
  );
  const [formulaColorMenu, setFormulaColorMenu] = useState(false);
  const formulaColorMenuRef = useRef<HTMLDivElement>(null);
  const formulaColorPopoverRef = useRef<HTMLDivElement>(null);
  const [formulaColorPopoverStyle, setFormulaColorPopoverStyle] =
    useState<CSSProperties>();
  const formulaSelectionTargetRef = useRef<MathEditorSelectionTarget | null>(null);
  // the armed format brush: the format it paints, whether it stays on, and the selection it was taken from
  const [formatBrush, setFormatBrush] = useState<{
    format: MathEditorSelectionFormat;
    sticky: boolean;
    source: MathEditorSelectionTarget | null;
  } | null>(null);
  const workspaceTheme = useEditorStore((state) => state.theme);
  const documentContent = useDocumentModeStore((state) => state.content === "document");
  // Document mode (docs/document-editor/DESIGN.md §6.4): the document takes the rows' place in the same workspace —
  // the bottom bar (its formatting strip shows the document's controls), the formula tools, the tiles, the LaTeX
  // source (the document's, read-only) and quick OCR are the formula mode's.
  const documentMode = documentContent && mode === "desktop" && !keypadMode;
  // the page's zoom: fitted to the window's width (the default) or the one + / - chose
  const documentZoom = useDocumentEditorStore((store) => store.effectiveZoom);
  const documentFitWidth = useDocumentEditorStore((store) => store.fitWidth);
  const setDocumentFitWidth = useDocumentEditorStore((store) => store.setFitWidth);
  const setDocumentZoom = useDocumentEditorStore((store) => store.setZoom);
  const customFormulaColorDraftRef = useRef<string | null>(null);
  const workspaceRef = useRef<HTMLElement>(null);
  const classicEditorBodyRef = useRef<HTMLDivElement>(null);
  const activeResizeCleanupRef = useRef<(() => void) | null>(null);
  const resizeFrameRef = useRef<number | null>(null);
  const persistedClassicTileWidth = useEditorStore(
    (state) => state.classicTileWidth,
  );
  const persistClassicTileWidth = useEditorStore(
    (state) => state.setClassicTileWidth,
  );
  const persistedClassicDockHeight = useEditorStore(
    (state) => state.classicDockHeight,
  );
  const persistClassicDockHeight = useEditorStore(
    (state) => state.setClassicDockHeight,
  );
  const [classicTileWidth, setClassicTileWidth] = useState(
    persistedClassicTileWidth,
  );
  const [classicDockHeight, setClassicDockHeight] = useState(
    persistedClassicDockHeight,
  );
  const [formulaTextColor, setFormulaTextColor] = useState("#2563eb");
  const [persistentFormulaBold, setPersistentFormulaBold] = useState(false);
  const [persistentFormulaItalic, setPersistentFormulaItalic] = useState(false);
  const [
    persistentFormulaTextColorEnabled,
    setPersistentFormulaTextColorEnabled,
  ] = useState(false);
  const [formulaTextColorPickerValue, setFormulaTextColorPickerValue] =
    useState("#2563eb");
  const [customFormulaTextColors, setCustomFormulaTextColors] = useState(() =>
    loadCustomFormulaColors(customFormulaTextColorsStorageKey),
  );
  const [sourceDraftFallback, setSourceDraftFallback] = useState<{
    source: string;
    error: string;
    previewLines: FormulaLine[] | null;
  } | null>(null);
  const [sourceFocused, setSourceFocused] = useState(false);
  const sourceFocusedRef = useRef(false);
  const title = useEditorStore((state) => state.title);
  const lines = useEditorStore((state) => state.lines);
  const activeLineId = useEditorStore((state) => state.activeLineId);
  const historyReplayActive = useHistorySnapshot().isReplaying;
  const sourceShortcut = onPlatform("Ctrl+\\", "⌘\\");
  const sourceShortcutKeys = onPlatform("Control+Backslash", "Meta+Backslash");
  const language = useEditorStore((state) => state.language);
  const zoom = useEditorStore((state) => state.zoom);
  const setZoom = useEditorStore((state) => state.setZoom);
  const formulaAlignment = useEditorStore((state) => state.formulaAlignment);
  const setFormulaAlignment = useEditorStore(
    (state) => state.setFormulaAlignment,
  );
  const editorLayout = useEditorStore((state) => state.editorLayout);
  const highlightActiveLine = useEditorStore(
    (state) => state.highlightActiveLine,
  );
  const sourceOpen = useEditorStore((state) => state.sourceOpen);
  const setStoredSourceOpen = useEditorStore((state) => state.setSourceOpen);
  const setSourceOpen = (open: boolean) => {
    writeWorkspacePanelOpen(mode, "source", open);
    setStoredSourceOpen(open);
  };
  // the button shortcut "show / hide source" (Settings > Keyboard shortcuts)
  useEffect(() =>
    onButtonShortcut((action) => {
      if (action === "toggle-source") setSourceOpen(!sourceOpen);
    }),
  );
  const latexCodeFormat = useEditorStore((state) => state.latexCodeFormat);
  const latexFormatProfile = useEditorStore((state) => state.latexFormatProfile);
  // the source pane is written in the user's spelling of the congruence and similarity signs
  const examZhSymbols = useEditorStore((state) => state.examZhSymbols);
  const isEn = language === "en";
  const localOcrRecognizers = ocrRecognizers.filter(
    (item) => item.group !== "api",
  );
  const apiOcrRecognizers = ocrRecognizers.filter(
    (item) => item.group === "api",
  );
  const isOfficeWorkspace = mode !== "desktop";
  const sourceLatex = useMemo(
    () => storedLatexToUser(formatLatexSourceForEditor(formatFormulaLinesUniversal(lines, latexFormatProfile))),
    // examZhSymbols: storedLatexToUser reads the setting
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [lines, latexFormatProfile, examZhSymbols],
  );

  const handleSourceFocusChange = (focused: boolean) => {
    sourceFocusedRef.current = focused;
    document.documentElement.classList.toggle(
      "visualtex-source-editor-focused",
      focused,
    );
    setSourceFocused(focused);
  };

  useLayoutEffect(() => {
    setSourceDraftFallback(null);
    handleSourceFocusChange(false);
  }, [editorInstanceKey, sourceDocumentRevision]);

  useLayoutEffect(() => {
    if (!historyReplayActive) return;
    setSourceDraftFallback(null);
    handleSourceFocusChange(false);
  }, [historyReplayActive]);

  useEffect(() => {
    document.documentElement.classList.toggle(
      "visualtex-source-editor-focused",
      sourceFocused,
    );
    return () => {
      document.documentElement.classList.remove(
        "visualtex-source-editor-focused",
      );
    };
  }, [sourceFocused]);

  useLayoutEffect(() => {
    // The desktop app and Office editor are separate workspaces. Remember the
    // user's last tools/source tab independently for each one, and default new
    // users to the formula tools instead of the source panel.
    setStoredSourceOpen(readWorkspacePanelOpen(mode, "source", false));
  }, [mode, setStoredSourceOpen]);

  // Ctrl+\ (Command+\ on macOS) moves focus between the formula and the LaTeX
  // source, opening the source panel when needed.
  useEffect(() => {
    const toggleFormulaSourceFocus = (event: KeyboardEvent) => {
      if (
        event.isComposing ||
        !primaryModifierOnly(event) ||
        event.altKey ||
        event.shiftKey ||
        event.code !== "Backslash"
      ) {
        return;
      }
      const workspace = workspaceRef.current;
      if (
        !workspace ||
        !event.composedPath().some((node) => node === workspace)
      ) {
        return;
      }
      // the document's own Ctrl+\ / Command+\ (Markdown input: clear the formatting, as in Typora)
      if (event.target instanceof Element && event.target.closest(".vtx-document")) return;

      event.preventDefault();
      event.stopImmediatePropagation();

      if (sourceFocusedRef.current) {
        handleSourceFocusChange(false);
        window.requestAnimationFrame(() => {
          editorRef.current?.focus();
        });
        return;
      }

      setSourceOpen(true);
      if (editorLayout === "classic") setClassicDockOpen(true);
      const focusSource = () => {
        const sourceContent =
          workspaceRef.current?.querySelector<HTMLElement>(
            ".source-panel .cm-content",
          );
        if (sourceContent) {
          sourceContent.focus({ preventScroll: true });
          return;
        }
        window.requestAnimationFrame(() => {
          workspaceRef.current
            ?.querySelector<HTMLElement>(".source-panel .cm-content")
            ?.focus({ preventScroll: true });
        });
      };
      window.requestAnimationFrame(focusSource);
    };

    document.addEventListener("keydown", toggleFormulaSourceFocus, true);
    return () =>
      document.removeEventListener("keydown", toggleFormulaSourceFocus, true);
  }, [editorLayout, editorRef, mode]);

  useEffect(() => {
    setClassicTileWidth(persistedClassicTileWidth);
  }, [persistedClassicTileWidth]);

  useEffect(() => {
    setClassicDockHeight(persistedClassicDockHeight);
  }, [persistedClassicDockHeight]);

  useEffect(() => {
    if (!sourceOpen) setSourceDraftFallback(null);
  }, [sourceOpen]);

  useEffect(() => {
    setSourceDraftFallback(null);
  }, [latexCodeFormat]);

  useEffect(() => {
    if (!quickOcrModeMenuOpen) return;
    const close = (event: PointerEvent) => {
      if (
        event.target instanceof Node &&
        quickOcrModeMenuRef.current?.contains(event.target)
      ) {
        return;
      }
      setQuickOcrModeMenuOpen(false);
    };
    const closeFromKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") setQuickOcrModeMenuOpen(false);
    };
    document.addEventListener("pointerdown", close, true);
    document.addEventListener("keydown", closeFromKey, true);
    return () => {
      document.removeEventListener("pointerdown", close, true);
      document.removeEventListener("keydown", closeFromKey, true);
    };
  }, [quickOcrModeMenuOpen]);

  // The armed brush paints the next selection made with the mouse (every one while it stays on); Escape puts it down.
  useEffect(() => {
    if (!formatBrush) return;
    const fields = [...document.querySelectorAll<HTMLElement>("math-field")];
    document.body.dataset.formatBrush = "";
    for (const field of fields) field.toggleAttribute("data-format-brush", true);
    let source = formatBrush.source;
    const same = (a: MathEditorSelectionTarget | null, b: MathEditorSelectionTarget | null) =>
      JSON.stringify(a?.selections ?? null) === JSON.stringify(b?.selections ?? null);
    let timer = 0;
    const paint = (event: PointerEvent) => {
      if (event.button !== 0) return;
      if (event.target instanceof Element && event.target.closest("[data-formula-format-brush]")) return;
      window.clearTimeout(timer);
      // after the editor has settled the selection the press made
      timer = window.setTimeout(() => {
        const target = editorRef.current?.captureSelectionTarget() ?? null;
        if (!target || same(target, source)) return;
        source = target;
        editorRef.current?.applySelectionFormat(formatBrush.format, target);
        if (!formatBrush.sticky) setFormatBrush(null);
      }, 0);
    };
    const putDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") setFormatBrush(null);
    };
    document.addEventListener("pointerup", paint, true);
    document.addEventListener("keydown", putDown, true);
    return () => {
      window.clearTimeout(timer);
      document.removeEventListener("pointerup", paint, true);
      document.removeEventListener("keydown", putDown, true);
      delete document.body.dataset.formatBrush;
      for (const field of fields) field.removeAttribute("data-format-brush");
    };
  }, [formatBrush]);

  useEffect(() => {
    if (!formulaColorMenu) return;
    const close = (event: PointerEvent) => {
      if (
        event.target instanceof Node &&
        (formulaColorMenuRef.current?.contains(event.target) ||
          formulaColorPopoverRef.current?.contains(event.target))
      ) {
        return;
      }
      setFormulaColorMenu(false);
      formulaSelectionTargetRef.current = null;
    };
    const closeFromKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        setFormulaColorMenu(false);
        formulaSelectionTargetRef.current = null;
      }
    };
    document.addEventListener("pointerdown", close, true);
    document.addEventListener("keydown", closeFromKey, true);
    return () => {
      document.removeEventListener("pointerdown", close, true);
      document.removeEventListener("keydown", closeFromKey, true);
    };
  }, [formulaColorMenu]);

  useEffect(() => {
    const strip = isOfficeWorkspace
      ? officeFormattingMount
      : desktopClassicControlsMount;
    return strip ? trackHorizontalOverflow(strip) : undefined;
  }, [desktopClassicControlsMount, isOfficeWorkspace, officeFormattingMount]);

  useEffect(() => {
    if (!officeHeader) return;
    return trackPriorityCollapse(officeHeader, {
      maxLevel: OFFICE_HEADER_COLLAPSE_LEVELS,
      fits: officeHeaderFits,
    });
  }, [officeHeader]);

  useEffect(() => {
    if (!bottomBar) return;
    return trackPriorityCollapse(bottomBar, {
      maxLevel: BOTTOM_BAR_COLLAPSE_LEVELS,
      fits: bottomBarFits,
    });
  }, [bottomBar]);

  // The color picker is rendered on <body> with fixed coordinates taken from
  // its trigger. Its toolbar strip scrolls horizontally on narrow windows, and
  // an absolutely positioned child would be clipped by that strip.
  useLayoutEffect(() => {
    if (!formulaColorMenu) {
      setFormulaColorPopoverStyle(undefined);
      return;
    }
    const place = () => {
      const trigger = formulaColorMenuRef.current?.querySelector<HTMLElement>(
        "[data-formula-font-color]",
      );
      if (!trigger) return;
      const rect = trigger.getBoundingClientRect();
      const width = formulaColorPopoverRef.current?.offsetWidth ?? 196;
      const left = Math.round(
        Math.max(10, Math.min(rect.left, window.innerWidth - width - 10)),
      );
      // Above the trigger or below it, wherever there is more room, and never
      // taller than that room (it scrolls inside). Both edges are set: the
      // stylesheet's top (100% + 7px, for the old in-strip popover) stayed
      // when only bottom was given, and the popover opened below the window's
      // bottom edge, out of reach (2026-11-11).
      const above = rect.top - 7 - 10;
      const below = window.innerHeight - rect.bottom - 7 - 10;
      const height = formulaColorPopoverRef.current?.scrollHeight ?? 0;
      const opensUpward = below < height && above > below;
      const room = Math.max(120, Math.round(opensUpward ? above : below));
      const next: CSSProperties = opensUpward
        ? { left, top: "auto", bottom: Math.round(window.innerHeight - rect.top + 7), maxHeight: room, overflowY: "auto" }
        : { left, top: Math.round(rect.bottom + 7), bottom: "auto", maxHeight: room, overflowY: "auto" };
      setFormulaColorPopoverStyle((current) =>
        current?.left === next.left &&
        current?.top === next.top &&
        current?.bottom === next.bottom &&
        current?.maxHeight === next.maxHeight
          ? current
          : next,
      );
    };
    place();
    window.addEventListener("resize", place);
    window.addEventListener("scroll", place, true);
    return () => {
      window.removeEventListener("resize", place);
      window.removeEventListener("scroll", place, true);
    };
  }, [formulaColorMenu]);

  useEffect(
    () => () => {
      activeResizeCleanupRef.current?.();
      if (resizeFrameRef.current !== null) {
        window.cancelAnimationFrame(resizeFrameRef.current);
        resizeFrameRef.current = null;
      }
    },
    [],
  );

  const classicTileWidthLimit = () => {
    const workspaceWidth = workspaceRef.current?.getBoundingClientRect().width;
    if (!workspaceWidth) return MAX_CLASSIC_TILE_WIDTH;
    return classicTileWidthMaximum(workspaceWidth, isOfficeWorkspace);
  };

  const classicDockHeightLimit = () => {
    const editorHeight =
      classicEditorBodyRef.current?.getBoundingClientRect().height;
    if (!editorHeight) return MAX_CLASSIC_DOCK_HEIGHT;
    return Math.max(MIN_CLASSIC_DOCK_HEIGHT, editorHeight - 120);
  };

  const commitClassicPanelSize = (
    target: ClassicResizeTarget,
    value: number,
    persist = false,
  ) => {
    if (target === "tiles") {
      const next = clampPanelSize(
        value,
        MIN_CLASSIC_TILE_WIDTH,
        classicTileWidthLimit(),
      );
      workspaceRef.current?.style.setProperty(
        "--classic-tile-width",
        `${next}px`,
      );
      setClassicTileWidth(next);
      if (persist) persistClassicTileWidth(next);
      return next;
    }

    const next = clampPanelSize(
      value,
      MIN_CLASSIC_DOCK_HEIGHT,
      classicDockHeightLimit(),
    );
    classicEditorBodyRef.current?.style.setProperty(
      "--classic-dock-height",
      `${next}px`,
    );
    setClassicDockHeight(next);
    if (persist) persistClassicDockHeight(next);
    return next;
  };

  const startClassicResize = (
    target: ClassicResizeTarget,
    event: ReactPointerEvent<HTMLDivElement>,
  ) => {
    if (event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    activeResizeCleanupRef.current?.();

    const handle = event.currentTarget;
    const pointerId = event.pointerId;
    let latestValue =
      target === "tiles" ? classicTileWidth : classicDockHeight;
    let finished = false;

    const applyLatestValue = () => {
      resizeFrameRef.current = null;
      commitClassicPanelSize(target, latestValue);
    };
    const scheduleValue = (value: number) => {
      latestValue = value;
      if (resizeFrameRef.current !== null) return;
      resizeFrameRef.current = window.requestAnimationFrame(applyLatestValue);
    };
    const move = (pointerEvent: PointerEvent) => {
      if (pointerEvent.pointerId !== pointerId) return;
      if (target === "tiles") {
        const bounds = workspaceRef.current?.getBoundingClientRect();
        if (bounds) scheduleValue(bounds.right - pointerEvent.clientX);
      } else {
        const bounds = classicEditorBodyRef.current?.getBoundingClientRect();
        if (bounds) scheduleValue(bounds.bottom - pointerEvent.clientY);
      }
      pointerEvent.preventDefault();
    };
    const finish = () => {
      if (finished) return;
      finished = true;
      document.removeEventListener("pointermove", move);
      document.removeEventListener("pointerup", finish);
      document.removeEventListener("pointercancel", finish);
      window.removeEventListener("blur", finish);
      if (resizeFrameRef.current !== null) {
        window.cancelAnimationFrame(resizeFrameRef.current);
        resizeFrameRef.current = null;
      }
      const finalValue = commitClassicPanelSize(target, latestValue, true);
      latestValue = finalValue;
      if (handle.hasPointerCapture(pointerId)) handle.releasePointerCapture(pointerId);
      delete document.body.dataset.workspaceResize;
      if (activeResizeCleanupRef.current === finish) {
        activeResizeCleanupRef.current = null;
      }
    };

    document.body.dataset.workspaceResize = target;
    handle.setPointerCapture(pointerId);
    document.addEventListener("pointermove", move, { passive: false });
    document.addEventListener("pointerup", finish);
    document.addEventListener("pointercancel", finish);
    window.addEventListener("blur", finish);
    activeResizeCleanupRef.current = finish;
  };

  const adjustClassicPanelFromKeyboard = (
    target: ClassicResizeTarget,
    delta: number,
  ) => {
    const current = target === "tiles" ? classicTileWidth : classicDockHeight;
    commitClassicPanelSize(target, current + delta, true);
  };

  const resetClassicPanelSize = (target: ClassicResizeTarget) => {
    commitClassicPanelSize(
      target,
      target === "tiles"
        ? DEFAULT_CLASSIC_TILE_WIDTH
        : DEFAULT_CLASSIC_DOCK_HEIGHT,
      true,
    );
  };

  useEffect(() => {
    if (editorLayout !== "classic") return;
    const workspace = workspaceRef.current;
    const editorBody = classicEditorBodyRef.current;
    if (!workspace || !editorBody) return;

    let frame = 0;
    const constrainPanelSizes = () => {
      window.cancelAnimationFrame(frame);
      frame = window.requestAnimationFrame(() => {
        const workspaceWidth = workspace.getBoundingClientRect().width;
        const tileMaximum = classicTileWidthMaximum(
          workspaceWidth,
          isOfficeWorkspace,
        );
        setClassicTileWidth((current) => {
          const next = clampPanelSize(
            current,
            MIN_CLASSIC_TILE_WIDTH,
            tileMaximum,
          );
          if (next !== current) persistClassicTileWidth(next);
          return next;
        });

        const editorHeight = editorBody.getBoundingClientRect().height;
        const dockMaximum = Math.max(
          MIN_CLASSIC_DOCK_HEIGHT,
          editorHeight - 120,
        );
        setClassicDockHeight((current) => {
          const next = clampPanelSize(
            current,
            MIN_CLASSIC_DOCK_HEIGHT,
            dockMaximum,
          );
          if (next !== current) persistClassicDockHeight(next);
          return next;
        });
      });
    };

    const observer = new ResizeObserver(constrainPanelSizes);
    observer.observe(workspace);
    observer.observe(editorBody);
    constrainPanelSizes();
    return () => {
      window.cancelAnimationFrame(frame);
      observer.disconnect();
    };
  }, [editorLayout, isOfficeWorkspace]);

  const standardPanelWidthLimit = () => {
    const workspaceWidth = workspaceRef.current?.getBoundingClientRect().width;
    return Math.max(
      MIN_STANDARD_PANEL_WIDTH,
      (workspaceWidth ?? 1200) - standardEditorReserve,
    );
  };

  const commitStandardPanelWidth = (value: number, persist = false) => {
    const next = clampPanelSize(
      value,
      MIN_STANDARD_PANEL_WIDTH,
      standardPanelWidthLimit(),
    );
    workspaceRef.current?.style.setProperty(
      "--standard-panel-width",
      `${next}px`,
    );
    setStandardPanelWidth(next);
    if (persist) {
      writeLocalStorage(standardPanelWidthStorageKey(mode), String(next));
    }
    return next;
  };

  // The panel is on the left in the desktop window and on the right in the
  // Office editor, so the width is measured from the matching workspace edge.
  const startStandardPanelResize = (
    event: ReactPointerEvent<HTMLDivElement>,
  ) => {
    if (event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    activeResizeCleanupRef.current?.();

    const handle = event.currentTarget;
    const pointerId = event.pointerId;
    let latestValue = standardPanelWidth;
    let finished = false;

    const move = (pointerEvent: PointerEvent) => {
      if (pointerEvent.pointerId !== pointerId) return;
      const bounds = workspaceRef.current?.getBoundingClientRect();
      if (!bounds) return;
      latestValue = isOfficeWorkspace
        ? bounds.right - pointerEvent.clientX
        : pointerEvent.clientX - bounds.left;
      if (resizeFrameRef.current === null) {
        resizeFrameRef.current = window.requestAnimationFrame(() => {
          resizeFrameRef.current = null;
          commitStandardPanelWidth(latestValue);
        });
      }
      pointerEvent.preventDefault();
    };
    const finish = () => {
      if (finished) return;
      finished = true;
      document.removeEventListener("pointermove", move);
      document.removeEventListener("pointerup", finish);
      document.removeEventListener("pointercancel", finish);
      window.removeEventListener("blur", finish);
      if (resizeFrameRef.current !== null) {
        window.cancelAnimationFrame(resizeFrameRef.current);
        resizeFrameRef.current = null;
      }
      commitStandardPanelWidth(latestValue, true);
      if (handle.hasPointerCapture(pointerId)) handle.releasePointerCapture(pointerId);
      delete document.body.dataset.workspaceResize;
      if (activeResizeCleanupRef.current === finish) {
        activeResizeCleanupRef.current = null;
      }
    };

    document.body.dataset.workspaceResize = "tiles";
    handle.setPointerCapture(pointerId);
    document.addEventListener("pointermove", move, { passive: false });
    document.addEventListener("pointerup", finish);
    document.addEventListener("pointercancel", finish);
    window.addEventListener("blur", finish);
    activeResizeCleanupRef.current = finish;
  };

  const preserveFormulaFocus = (event: ReactPointerEvent<HTMLButtonElement>) => {
    event.preventDefault();
    event.stopPropagation();
  };

  const rememberFormulaSelection = () => {
    formulaSelectionTargetRef.current =
      editorRef.current?.captureSelectionTarget() ?? null;
  };

  const preserveFormulaSelection = (
    event: ReactPointerEvent<HTMLButtonElement>,
  ) => {
    preserveFormulaFocus(event);
    const liveTarget = editorRef.current?.captureSelectionTarget() ?? null;
    if (liveTarget) formulaSelectionTargetRef.current = liveTarget;
  };

  /** Bold or italic on the selection; false when nothing is selected. */
  const applySelectedFormulaStyle = (kind: "bold" | "italic") => {
    const target =
      formulaSelectionTargetRef.current ??
      editorRef.current?.captureSelectionTarget() ??
      null;
    if (target) editorRef.current?.applySelectionStyle({ kind }, target);
    formulaSelectionTargetRef.current = null;
    return Boolean(target);
  };

  /**
   * Bold / italic: a click sets the selection bold (italic) or back; Ctrl+click (Command on macOS) turns the mode on
   * or off, in which what is typed next is bold (italic). A click with nothing selected ends the mode.
   */
  const pressFormulaStyle = (
    event: ReactPointerEvent<HTMLButtonElement> | null,
    kind: "bold" | "italic",
  ) => {
    if (event) preserveFormulaSelection(event);
    const setMode = kind === "bold" ? setPersistentFormulaBold : setPersistentFormulaItalic;
    if (event && primaryModifierOnly(event)) {
      formulaSelectionTargetRef.current = null;
      setMode((enabled) => !enabled);
      return;
    }
    if (!applySelectedFormulaStyle(kind)) setMode(false);
  };

  /**
   * The format brush: a click takes the format of the selection (else of the glyph before the caret) and paints it on
   * the next selection made with the mouse; Ctrl+click (Command on macOS) keeps painting until it is pressed again or
   * Escape is pressed.
   */
  const pressFormatBrush = (event: ReactPointerEvent<HTMLButtonElement> | null) => {
    if (event) preserveFormulaFocus(event);
    if (formatBrush) {
      setFormatBrush(null);
      return;
    }
    const format = editorRef.current?.captureSelectionFormat() ?? null;
    if (!format) return;
    setFormatBrush({
      format,
      sticky: Boolean(event && primaryModifierOnly(event)),
      source: editorRef.current?.captureSelectionTarget() ?? null,
    });
  };

  const toggleFormulaColorMenu = () => {
    const selection =
      formulaSelectionTargetRef.current ??
      editorRef.current?.captureSelectionTarget() ??
      null;
    // The palette is also the color chooser for typing. Opening it
    // without a selection must not synthesize or move a MathLive selection.
    formulaSelectionTargetRef.current = selection;
    setFormulaColorMenu((open) => {
      if (open) formulaSelectionTargetRef.current = null;
      return !open;
    });
  };

  /**
   * A color from the palette ("none": automatic): on the selection only when there is one; else the color of what is
   * typed next (automatic: typing in the formula's own color again).
   */
  const applySelectedFormulaColor = (value: string) => {
    const target = formulaSelectionTargetRef.current;
    if (target) {
      editorRef.current?.applySelectionStyle({ kind: "color", value }, target);
    } else {
      setPersistentFormulaTextColorEnabled(value !== "none");
    }
    if (value !== "none") {
      setFormulaTextColor(value);
      setFormulaTextColorPickerValue(value);
    }
    setFormulaColorMenu(false);
    formulaSelectionTargetRef.current = null;
  };

  const updateCustomFormulaColors = (updater: (colors: string[]) => string[]) => {
    setCustomFormulaTextColors((current) => {
      const next = updater(current);
      persistCustomFormulaColors(customFormulaTextColorsStorageKey, next);
      return next;
    });
  };

  const beginCustomFormulaColorSelection = () => {
    customFormulaColorDraftRef.current = null;
  };

  const saveCustomFormulaColor = (value: string) => {
    const normalized = normalizeCustomFormulaColor(value);
    if (!normalized) return;
    setFormulaTextColorPickerValue(normalized);
    if ((formulaTextColorPresets as readonly string[]).includes(normalized)) return;
    const previousDraft = customFormulaColorDraftRef.current;
    updateCustomFormulaColors((current) => [
      normalized,
      ...current.filter(
        (color) => color !== normalized && color !== previousDraft,
      ),
    ].slice(0, maximumCustomFormulaColors));
    customFormulaColorDraftRef.current = normalized;
  };

  const removeCustomFormulaColor = (color: string) => {
    updateCustomFormulaColors((current) =>
      current.filter((item) => item !== color),
    );
    if (customFormulaColorDraftRef.current === color) {
      customFormulaColorDraftRef.current = null;
    }
  };

  const applyFormulaAlignment = (alignment: FormulaAlignment) => {
    setFormulaAlignment(alignment);
    editorRef.current?.focus();
  };

  const applySource = (
    source: string,
    _sourceFormat: typeof latexCodeFormat,
  ) => {
    const parsed = parseUniversalLatexSourceDraft(source, latexFormatProfile);
    if (!parsed.valid) {
      const previewValues = (parsed.previewValues ?? parsed.values).map(
        (value) => normalizeChineseLatex(userLatexToStored(value)),
      );
      const fallback = {
        source,
        error: parsed.error ?? "invalid-latex",
        previewLines: previewValues.length
          ? reconcileFormulaLines(
              previewValues,
              lines,
              parsed.modes,
              parsed.displayStyles,
            )
          : null,
      };
      setSourceDraftFallback(fallback);
      return parsed;
    }

    setSourceDraftFallback(null);
    const values = parsed.values.map((value) => normalizeChineseLatex(userLatexToStored(value)));
    const nextLines = reconcileFormulaLines(
      values,
      lines,
      parsed.modes,
      parsed.displayStyles,
    );
    const nextActiveLineId = nextLines.some(
      (line) => line.id === activeLineId,
    )
      ? activeLineId
      : nextLines[0]?.id ?? null;
    onReplaceDocument(
      {
        title,
        lines: nextLines,
        activeLineId: nextActiveLineId,
        formulaAlignment,
        selectionByLineId: sourceFocusedRef.current
          ? {}
          : editorRef.current?.getSelectionMap() ?? {},
      },
      "source-apply",
    );
    return parsed;
  };

  const copySource = () => {
    if (documentMode) window.dispatchEvent(new Event(DOCUMENT_COPY_MARKDOWN_EVENT));
    else void onCopy();
  };

  const renderSourceEditor = ({
    showCollapseAction = true,
    showCopyAction = true,
    compact = false,
  }: {
    showCollapseAction?: boolean;
    showCopyAction?: boolean;
    compact?: boolean;
  } = {}) => documentMode ? (
    <DocumentSourceView theme={workspaceTheme} />
  ) : (
    <LatexSourceEditor
      key={`${editorInstanceKey ?? ""}:${sourceDocumentRevision}`}
      latex={sourceLatex}
      format={latexCodeFormat}
      onCollapse={() => setSourceOpen(false)}
      showCollapseAction={showCollapseAction}
      showCopyAction={showCopyAction}
      compact={compact}
      onLiveChange={applySource}
      onFocusChange={handleSourceFocusChange}
      onCopy={() => void onCopy()}
      forceExternalSync={historyReplayActive}
    />
  );

  const renderVisualEditor = () => {
    if (documentMode) {
      return (
        <section className="editor-surface document-editor-surface">
          {/* the document library, the document's own buttons and the page; the formula tools stay in the bottom dock */}
          <DocumentWorkspace editorRef={editorRef} onPasteImage={showOcrActions ? onPasteImage : undefined} />
          {/* OCR's progress, as over the formula rows */}
          {ocrOverlay}
        </section>
      );
    }
    const previewLines = sourceDraftFallback?.previewLines;
    if (sourceDraftFallback && !previewLines) {
      return (
        <section
          className="editor-surface source-draft-fallback"
          data-source-draft-error={sourceDraftFallback.error}
          aria-live="polite"
          aria-label={
            isEn
              ? "Unclosed LaTeX"
              : "LaTeX 未闭合"
          }
        >
          <div className="source-draft-fallback-heading">
            <Code2 size={16} />
            <span>
              {isEn
                ? "Incomplete LaTeX environment"
                : "LaTeX 环境未闭合"}
            </span>
          </div>
          <pre className="source-draft-fallback-code">
            {sourceDraftFallback.source || " "}
          </pre>
        </section>
      );
    }

    const visualLines = previewLines ?? lines;
    const visualActiveLineId = visualLines.some(
      (line) => line.id === activeLineId,
    )
      ? activeLineId
      : visualLines[0]?.id ?? null;
    return (
      <MathEditor
        key={editorInstanceKey}
        ref={editorRef}
        lines={visualLines}
        activeLineId={visualActiveLineId}
        reuseLineSlots={reuseEditorLineSlots}
        formulaAlignment={formulaAlignment}
        latexCodeFormat={latexCodeFormat}
        zoom={zoom}
        persistentTypingStyle={{
          bold: persistentFormulaBold,
          italic: persistentFormulaItalic ? true : null,
          color: persistentFormulaTextColorEnabled ? formulaTextColor : null,
          backgroundColor: null,
        }}
        readOnly={false}
        showLineModeControls={!isOfficeWorkspace}
        previewOnly={sourceFocused || Boolean(sourceDraftFallback)}
        onPreviewActivate={
          sourceDraftFallback ? undefined : () => handleSourceFocusChange(false)
        }
        draftError={sourceDraftFallback?.error}
        onPasteImage={
          previewLines ? undefined : showOcrActions ? onPasteImage : undefined
        }
        onCopyPng={previewLines ? undefined : onCopyPng}
        onCopyMathMl={previewLines ? undefined : onCopyMathMl}
        overlay={previewLines ? undefined : ocrOverlay}
      />
    );
  };

  return (
    <>
      <main
        ref={workspaceRef}
        className={
          `workspace ${editorLayout === "classic" ? "is-classic-layout" : "is-standard-layout"}` +
          (!keypadMode && sidebarOpen ? " has-sidebar" : "") +
          (isOfficeWorkspace ? " is-office-workspace" : "") +
          (keypadMode ? " is-keypad-mode" : "") +
          (highlightActiveLine ? " has-active-line-highlight" : "") +
          (sourceFocused ? " is-source-editor-focused" : "") +
          (documentMode ? " is-document-mode" : "")
        }
        style={
          {
            "--classic-tile-width": `${classicTileWidth}px`,
            "--standard-panel-width": `${standardPanelWidth}px`,
          } as CSSProperties
        }
        data-editor-layout={editorLayout}
        data-office-actions={showOfficeActions ? "true" : undefined}
      >
        {!keypadMode && editorLayout === "standard" && sidebarOpen && (
          <>
            <FormulaToolbar
              stabilizeTileLayout
              onInsert={(command) => editorRef.current?.insertCommand(command)}
            />
            <div
              className="workspace-panel-resizer standard-panel-resizer"
              role="separator"
              tabIndex={0}
              aria-orientation="vertical"
              aria-valuemin={MIN_STANDARD_PANEL_WIDTH}
              aria-valuemax={Math.round(standardPanelWidthLimit())}
              aria-valuenow={Math.round(standardPanelWidth)}
              aria-label={
                isEn
                  ? "Resize formula tools and tiles"
                  : "调整公式工具与磁贴区宽度"
              }
              title={
                isEn
                  ? "Resize"
                  : "调整宽度"
              }
              data-standard-panel-resizer
              onPointerDown={startStandardPanelResize}
              onDoubleClick={() =>
                commitStandardPanelWidth(DEFAULT_STANDARD_PANEL_WIDTH, true)
              }
              onKeyDown={(event) => {
                const grow = isOfficeWorkspace ? "ArrowLeft" : "ArrowRight";
                const shrink = isOfficeWorkspace ? "ArrowRight" : "ArrowLeft";
                if (event.key === grow) {
                  event.preventDefault();
                  commitStandardPanelWidth(standardPanelWidth + 16, true);
                } else if (event.key === shrink) {
                  event.preventDefault();
                  commitStandardPanelWidth(standardPanelWidth - 16, true);
                }
              }}
            />
          </>
        )}

        {!keypadMode && editorLayout === "classic" && !sidebarOpen && !documentMode && (
          <button
            type="button"
            className="classic-tile-expand-button"
            data-formula-tile-expand
            aria-label={isEn ? "Expand formula tiles" : "展开公式磁贴"}
            title={isEn ? "Expand formula tiles" : "展开公式磁贴"}
            onClick={() => onSidebarOpenChange(true)}
          >
            <PanelRightOpen size={16} />
          </button>
        )}

        <section className="formula-workspace editor-pane">
          <header
            ref={isOfficeWorkspace ? setOfficeHeader : undefined}
            className={
              "workspace-heading pane-header editor-pane-header" +
              (isOfficeWorkspace ? " is-office-editor-header" : "")
            }
          >
            <div className="editor-pane-header-controls">
              <PortalOrInline
                target={!isOfficeWorkspace ? desktopClassicControlsMount : null}
              >
                {documentMode ? (
                  <div className="pane-title-group">
                    <DocumentControls />
                  </div>
                ) : (
                <div className="pane-title-group">
              {isOfficeWorkspace && officeHeaderLeadingControls ? (
                <div className="office-inline-options">
                  {officeHeaderLeadingControls}
                </div>
              ) : null}
              {!isOfficeWorkspace || officeFormattingMount ? (
                <PortalOrInline
                  target={isOfficeWorkspace ? officeFormattingMount : null}
                >
                  <div
                    className="formula-alignment-controls"
                role="toolbar"
                aria-label={isEn ? "Formula alignment" : "公式对齐方式"}
              >
                {(
                  [
                    ["left", AlignLeft, isEn ? "Align left" : "左对齐"],
                    ["center", AlignCenter, isEn ? "Centre" : "居中"],
                    ["right", AlignRight, isEn ? "Align right" : "右对齐"],
                  ] as const
                ).map(([alignment, Icon, label]) => (
                  <button
                    key={alignment}
                    type="button"
                    className={
                      "icon-button compact formula-alignment-button" +
                      (formulaAlignment === alignment ? " is-active" : "")
                    }
                    aria-label={label}
                    title={label}
                    aria-pressed={formulaAlignment === alignment}
                    data-formula-alignment={alignment}
                    onMouseDown={(event) => event.preventDefault()}
                    onClick={() => applyFormulaAlignment(alignment)}
                  >
                    <Icon size={16} strokeWidth={2} />
                  </button>
                ))}
                <span className="formula-formatting-divider" aria-hidden="true" />
                    <div
                      ref={formulaColorMenuRef}
                      className="formula-formatting-controls"
                      role="group"
                      aria-label={isEn ? "Formula formatting" : "公式格式"}
                    >
                      <button
                        type="button"
                        className={
                          "icon-button compact formula-formatting-button" +
                          (persistentFormulaBold ? " is-active" : "")
                        }
                        aria-label={isEn ? "Bold" : "粗体"}
                        title={formulaModeTitle(isEn, isEn ? "Bold" : "粗体", isEn ? "bold mode" : "粗体模式")}
                        aria-pressed={persistentFormulaBold}
                        data-formula-bold
                        onPointerEnter={rememberFormulaSelection}
                        onPointerDown={(event) => pressFormulaStyle(event, "bold")}
                        onClick={(event) => {
                          if (event.detail === 0) pressFormulaStyle(null, "bold");
                        }}
                      >
                        <Bold size={15} strokeWidth={2.2} />
                      </button>
                      <button
                        type="button"
                        className={
                          "icon-button compact formula-formatting-button" +
                          (persistentFormulaItalic ? " is-active" : "")
                        }
                        aria-label={isEn ? "Italic" : "斜体"}
                        title={formulaModeTitle(isEn, isEn ? "Italic" : "斜体", isEn ? "italic mode" : "斜体模式")}
                        aria-pressed={persistentFormulaItalic}
                        data-formula-italic
                        onPointerEnter={rememberFormulaSelection}
                        onPointerDown={(event) => pressFormulaStyle(event, "italic")}
                        onClick={(event) => {
                          if (event.detail === 0) pressFormulaStyle(null, "italic");
                        }}
                      >
                        <Italic size={15} strokeWidth={2.2} />
                      </button>
                      <button
                        type="button"
                        className={
                          "icon-button compact formula-formatting-button" +
                          (formatBrush ? " is-active" : "")
                        }
                        aria-label={isEn ? "Format brush" : "格式刷"}
                        title={formulaModeTitle(isEn, isEn ? "Format brush" : "格式刷", isEn ? "brush mode" : "格式刷模式")}
                        aria-pressed={Boolean(formatBrush)}
                        data-formula-format-brush={formatBrush ? (formatBrush.sticky ? "sticky" : "once") : ""}
                        onPointerDown={(event) => pressFormatBrush(event)}
                        onClick={(event) => {
                          if (event.detail === 0) pressFormatBrush(null);
                        }}
                      >
                        <Paintbrush size={15} strokeWidth={2} />
                      </button>
                      <button
                        type="button"
                        className={
                          "icon-button compact formula-formatting-button" +
                          (formulaColorMenu || persistentFormulaTextColorEnabled ? " is-active" : "")
                        }
                        style={
                          {
                            "--formula-format-color": formulaTextColor,
                          } as CSSProperties
                        }
                        aria-label={isEn ? "Font color" : "字体颜色"}
                        title={isEn ? "Font color" : "字体颜色"}
                        aria-pressed={formulaColorMenu}
                        aria-haspopup="dialog"
                        data-formula-font-color={persistentFormulaTextColorEnabled ? "typing" : ""}
                        onPointerEnter={rememberFormulaSelection}
                        onPointerDown={preserveFormulaSelection}
                        onMouseDown={(event) => event.preventDefault()}
                        onClick={toggleFormulaColorMenu}
                      >
                        <FontColorIcon />
                      </button>

                      {formulaColorMenu && createPortal(
                        <div
                          ref={formulaColorPopoverRef}
                          className="formula-color-popover is-anchored"
                          style={formulaColorPopoverStyle}
                          data-formula-color-popover="color"
                          data-visualtex-floating-layer
                          role="dialog"
                          aria-label={isEn ? "Font color" : "字体颜色"}
                        >
                          <strong>{isEn ? "Font color" : "字体颜色"}</strong>
                          <div className="formula-color-content">
                            <section className="formula-color-presets">
                              <span className="formula-color-section-label">
                                {isEn ? "Preset" : "固定颜色"}
                              </span>
                              <button
                                type="button"
                                className="formula-color-none-action"
                                aria-label={isEn ? "Automatic" : "自动"}
                                title={isEn ? "Automatic" : "自动"}
                                data-formula-color-automatic
                                onMouseDown={(event) => event.preventDefault()}
                                onClick={() => applySelectedFormulaColor("none")}
                              >
                                <span className="formula-color-automatic-icon" aria-hidden="true" />
                                <span>{isEn ? "Automatic" : "自动"}</span>
                              </button>
                              <div className="formula-color-swatches" role="group">
                                {formulaTextColorPresets.map((color) => (
                                  <button
                                    key={color}
                                    type="button"
                                    className="formula-color-swatch"
                                    style={{ backgroundColor: color }}
                                    aria-label={`${isEn ? "Use" : "使用"} ${color}`}
                                    title={color}
                                    data-formula-color={color}
                                    onMouseDown={(event) => event.preventDefault()}
                                    onClick={() => applySelectedFormulaColor(color)}
                                  />
                                ))}
                                <label
                                  className="formula-custom-color"
                                  title={isEn ? "Add custom color" : "添加自定义颜色"}
                                >
                                  <input
                                    type="color"
                                    value={formulaTextColorPickerValue}
                                    aria-label={
                                      isEn ? "Add custom color" : "添加自定义颜色"
                                    }
                                    onPointerDown={(event) => {
                                      event.stopPropagation();
                                      beginCustomFormulaColorSelection();
                                    }}
                                    onInput={(event) => saveCustomFormulaColor(event.currentTarget.value)}
                                    onChange={(event) => saveCustomFormulaColor(event.currentTarget.value)}
                                  />
                                  <Plus size={13} />
                                </label>
                              </div>
                            </section>
                            <section className="formula-custom-colors-panel">
                              <div className="formula-custom-colors-heading">
                                <span>{isEn ? "Custom" : "自定义颜色"}</span>
                                <span className="setting-value">
                                  {customFormulaTextColors.length}/{maximumCustomFormulaColors}
                                </span>
                              </div>
                              {customFormulaTextColors.length > 0 ? (
                                <div className="formula-custom-colors-grid">
                                  {customFormulaTextColors.map((color) => (
                                    <div
                                      key={color}
                                      className="formula-custom-color-item"
                                      data-formula-custom-color={color}
                                    >
                                      <button
                                        type="button"
                                        className="formula-color-swatch"
                                        style={{ backgroundColor: color }}
                                        aria-label={`${isEn ? "Use custom" : "使用自定义颜色"} ${color}`}
                                        title={color}
                                        onMouseDown={(event) => event.preventDefault()}
                                        onClick={() => applySelectedFormulaColor(color)}
                                      />
                                      <button
                                        type="button"
                                        className="formula-custom-color-delete"
                                        aria-label={`${isEn ? "Delete custom" : "删除自定义颜色"} ${color}`}
                                        title={isEn ? "Delete" : "删除"}
                                        data-delete-formula-custom-color={color}
                                        onPointerDown={(event) => {
                                          event.preventDefault();
                                          event.stopPropagation();
                                        }}
                                        onClick={(event) => {
                                          event.stopPropagation();
                                          removeCustomFormulaColor(color);
                                        }}
                                      >
                                        <X size={9} strokeWidth={2.4} />
                                      </button>
                                    </div>
                                  ))}
                                </div>
                              ) : null}
                            </section>
                          </div>
                        </div>,
                        document.body,
                      )}
                    </div>
                  </div>
                </PortalOrInline>
              ) : null}
                </div>
                )}
              </PortalOrInline>
              <PortalOrInline
                target={
                  !isOfficeWorkspace && !keypadMode
                    ? desktopTopToolsMount ?? null
                    : null
                }
              >
                <div className="editor-pane-header-trailing">
              {!isOfficeWorkspace && desktopHeaderControls ? (
                <div className="desktop-editor-header-controls">
                  {desktopHeaderControls}
                </div>
              ) : null}
            <div className="canvas-tool-group">
              {showFileActions && onOpenExport && !documentMode && (
                <button
                  type="button"
                  className="export-trigger-button workspace-export-trigger"
                  onClick={onOpenExport}
                  aria-label={isEn ? "Export" : "导出"}
                  title={isEn ? "Export" : "导出"}
                >
                  <FileDown size={16} />
                  <span>{isEn ? "Export" : "导出"}</span>
                </button>
              )}
              <InputBehaviorMenu />
              {showOcrActions && onQuickOcr && (
                <div className="quick-ocr-controls">
                  <div className="quick-ocr-split" ref={quickOcrModeMenuRef}>
                    <button
                      type="button"
                      className={`quick-ocr-button quick-ocr-primary quick-ocr-icon-trigger${quickOcrModeMenuOpen ? " is-open" : ""}`}
                      onClick={() => {
                        if (onQuickOcrCaptureModeChange) {
                          setQuickOcrModeMenuOpen((open) => !open);
                        } else {
                          onQuickOcr();
                        }
                      }}
                      disabled={ocrBusy}
                      data-quick-ocr-button
                      aria-label={isEn ? "Quick OCR" : "快捷 OCR"}
                      aria-expanded={quickOcrModeMenuOpen}
                      title={isEn ? "Quick OCR" : "快捷 OCR"}
                    >
                      <Camera size={16} />
                    </button>
                    {quickOcrModeMenuOpen && onQuickOcrCaptureModeChange && (
                      <div className="quick-ocr-mode-menu" role="menu" data-quick-ocr-mode-menu>
                        <button
                          type="button"
                          className="quick-ocr-run-current"
                          onClick={() => {
                            setQuickOcrModeMenuOpen(false);
                            onQuickOcr();
                          }}
                          role="menuitem"
                        >
                          <Camera size={14} />
                          <strong>{isEn ? "Run Quick OCR" : "开始快捷 OCR"}</strong>
                          <span>
                            {(QUICK_OCR_CAPTURE_MODES.find((item) => item.id === quickOcrCaptureMode) ??
                              QUICK_OCR_CAPTURE_MODES[0]).current[isEn ? 1 : 0]}
                          </span>
                        </button>
                        {QUICK_OCR_CAPTURE_MODES.map((item) => (
                          <button
                            key={item.id}
                            type="button"
                            className={quickOcrCaptureMode === item.id ? "is-active" : ""}
                            onClick={() => {
                              onQuickOcrCaptureModeChange(item.id);
                              setQuickOcrModeMenuOpen(false);
                            }}
                            role="menuitemradio"
                            aria-checked={quickOcrCaptureMode === item.id}
                            data-quick-ocr-mode-option={item.id}
                          >
                            <strong>{item.option[isEn ? 1 : 0]}</strong>
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                  {onSilentOcrEnabledChange && (
                    <label
                      className={`silent-ocr-toggle${silentOcrEnabled ? " is-active" : ""}`}
                      title={
                        isEn
                          ? `Background OCR (${silentOcrShortcut})`
                          : `后台识别（${silentOcrShortcut}）`
                      }
                    >
                      <input
                        type="checkbox"
                        checked={silentOcrEnabled}
                        onChange={(event) =>
                          onSilentOcrEnabledChange(event.target.checked)
                        }
                        data-silent-ocr-toggle
                      />
                      <EyeOff size={16} aria-hidden="true" />
                    </label>
                  )}
                </div>
              )}
              {!keypadMode &&
                showOcrActions &&
                ocrRecognizers.length > 0 &&
                ocrRecognizer && (
                <label
                  className="canvas-ocr-model"
                  title={
                    isEn
                      ? "OCR recognizer"
                      : "OCR 识别器"
                  }
                >
                  <ScanLine size={14} />
                  <select
                    value={ocrRecognizer}
                    disabled={ocrBusy}
                    onChange={(event) =>
                      onOcrRecognizerChange?.(event.target.value)
                    }
                    aria-label={isEn ? "OCR recognizer" : "OCR 识别器"}
                  >
                    {localOcrRecognizers.length > 0 && (
                      <optgroup label={isEn ? "Local models" : "本地模型"}>
                        {localOcrRecognizers.map((item) => (
                          <option key={item.id} value={item.id}>
                            {isEn ? item.labelEn : item.labelZh}
                          </option>
                        ))}
                      </optgroup>
                    )}
                    {apiOcrRecognizers.length > 0 && (
                      <optgroup label={isEn ? "OCR APIs" : "OCR API"}>
                        {apiOcrRecognizers.map((item) => (
                          <option key={item.id} value={item.id}>
                            {isEn ? item.labelEn : item.labelZh}
                          </option>
                        ))}
                      </optgroup>
                    )}
                  </select>
                </label>
              )}
              {!keypadMode && <div className="canvas-controls">
                <button
                  type="button"
                  className="icon-button compact"
                  onClick={() =>
                    documentMode
                      ? setDocumentZoom(stepDocumentZoom(documentZoom, -1))
                      : setZoom(zoom - EDITOR_ZOOM_STEP)
                  }
                  disabled={
                    documentMode
                      ? documentZoom <= DOCUMENT_ZOOMS[0]
                      : zoom <= MIN_EDITOR_ZOOM + 0.0001
                  }
                  aria-label={isEn ? "Zoom out" : "缩小公式"}
                  title={
                    zoom <= MIN_EDITOR_ZOOM + 0.0001
                      ? isEn
                        ? "Minimum zoom: 20%"
                        : "最小缩放：20%"
                      : undefined
                  }
                >
                  <Minus size={14} />
                </button>
                <span aria-live="polite" aria-atomic="true">
                  {Math.round((documentMode ? documentZoom : zoom) * 100)}%
                </span>
                {documentMode && (
                  <button
                    type="button"
                    className={"icon-button compact document-fit-width" + (documentFitWidth ? " is-active" : "")}
                    aria-pressed={documentFitWidth}
                    onClick={() => setDocumentFitWidth(!documentFitWidth)}
                    aria-label={isEn ? "Fit width" : "适应宽度"}
                    title={isEn ? "Fit width" : "适应宽度"}
                  >
                    <MoveHorizontal size={14} />
                  </button>
                )}
                <button
                  type="button"
                  className="icon-button compact"
                  onClick={() =>
                    documentMode
                      ? setDocumentZoom(stepDocumentZoom(documentZoom, 1))
                      : setZoom(zoom + EDITOR_ZOOM_STEP)
                  }
                  disabled={
                    documentMode
                      ? documentZoom >= DOCUMENT_ZOOMS[DOCUMENT_ZOOMS.length - 1]
                      : zoom >= MAX_EDITOR_ZOOM - 0.0001
                  }
                  aria-label={isEn ? "Zoom in" : "放大公式"}
                  title={
                    zoom >= MAX_EDITOR_ZOOM - 0.0001
                      ? isEn
                        ? "Maximum zoom: 160%"
                        : "最大缩放：160%"
                      : undefined
                  }
                >
                  <Plus size={14} />
                </button>
              </div>}
              {/* Document mode: the collapsed tiles' button sits in the top bar, not over the page. */}
              {documentMode && !keypadMode && editorLayout === "classic" && !sidebarOpen && (
                <button
                  type="button"
                  className="icon-button document-tile-expand"
                  data-formula-tile-expand
                  aria-label={isEn ? "Expand formula tiles" : "展开公式磁贴"}
                  title={isEn ? "Expand formula tiles" : "展开公式磁贴"}
                  onClick={() => onSidebarOpenChange(true)}
                >
                  <PanelRightOpen size={17} />
                </button>
              )}
            </div>
            {isOfficeWorkspace && officeHeaderTrailingActions ? (
              <div className="office-inline-actions">
                {officeHeaderTrailingActions}
              </div>
            ) : null}
                </div>
              </PortalOrInline>
            </div>
          </header>

          {keypadMode ? (
            <div className="keypad-editor-pane-body">
              <div className="editor-pane-scroll">
                {renderVisualEditor()}
              </div>
            </div>
          ) : editorLayout === "classic" ? (
            <div
              ref={classicEditorBodyRef}
              className={
                "classic-editor-pane-body" +
                (classicDockOpen ? "" : " is-dock-collapsed")
              }
              style={
                {
                  "--classic-dock-height": `${classicDockHeight}px`,
                } as CSSProperties
              }
            >
              <div className="editor-pane-scroll">
                {renderVisualEditor()}
              </div>

              {classicDockOpen && (
                <div
                  className="workspace-panel-resizer classic-dock-resizer"
                  role="separator"
                  tabIndex={0}
                  aria-orientation="horizontal"
                  aria-valuemin={MIN_CLASSIC_DOCK_HEIGHT}
                  aria-valuemax={Math.round(classicDockHeightLimit())}
                  aria-valuenow={Math.round(classicDockHeight)}
                  aria-label={
                    isEn
                      ? "Resize formula tools and source panel"
                      : "调整公式工具与源码区高度"
                  }
                  title={
                    isEn
                      ? "Resize"
                      : "调整高度"
                  }
                  onPointerDown={(event) => startClassicResize("dock", event)}
                  onDoubleClick={() => resetClassicPanelSize("dock")}
                  onKeyDown={(event) => {
                    if (event.key === "ArrowUp") {
                      event.preventDefault();
                      adjustClassicPanelFromKeyboard("dock", 16);
                    } else if (event.key === "ArrowDown") {
                      event.preventDefault();
                      adjustClassicPanelFromKeyboard("dock", -16);
                    } else if (event.key === "Home") {
                      event.preventDefault();
                      commitClassicPanelSize(
                        "dock",
                        MIN_CLASSIC_DOCK_HEIGHT,
                        true,
                      );
                    } else if (event.key === "End") {
                      event.preventDefault();
                      commitClassicPanelSize(
                        "dock",
                        classicDockHeightLimit(),
                        true,
                      );
                    }
                  }}
                />
              )}

              <section
                className={
                  "classic-bottom-dock" +
                  (classicDockOpen ? "" : " is-collapsed") +
                  (sourceOpen ? " is-source-panel" : " is-tools-panel")
                }
                aria-label={
                  documentMode
                    ? isEn ? "Formula tools and source" : "公式工具与源码"
                    : isEn ? "Formula tools and LaTeX source" : "公式工具与 LaTeX 源码"
                }
              >
                <nav
                  ref={setBottomBar}
                  className="classic-bottom-tabs"
                  data-vt-bar-centred={isOfficeWorkspace ? undefined : "true"}
                  aria-label={isEn ? "Bottom editor panel" : "底部编辑面板"}
                >
                  {isOfficeWorkspace ? (
                    <div
                      ref={setOfficeFormattingMount}
                      className="classic-bottom-formatting-slot"
                      data-vt-bar-strip
                      aria-label={
                        isEn
                          ? "Formula alignment and formatting"
                          : "公式对齐与格式"
                      }
                    />
                  ) : (
                    <div
                      ref={setDesktopClassicControlsMount}
                      className="classic-bottom-workspace-controls"
                      data-vt-bar-strip
                      aria-label={
                        isEn
                          ? "Formula controls"
                          : "公式控制"
                      }
                    />
                  )}
                  <div
                    className="classic-bottom-tab-group"
                    data-vt-bar-tabs
                    role="tablist"
                    aria-label={isEn ? "Bottom editor panel" : "底部编辑面板"}
                  >
                    <button
                      type="button"
                      role="tab"
                      className={!sourceOpen ? "is-active" : ""}
                      aria-selected={!sourceOpen}
                      data-classic-bottom-view="tools"
                      onClick={() => {
                        setSourceOpen(false);
                        setClassicDockOpen(true);
                      }}
                    >
                      <Braces size={16} />
                      <span className="classic-bottom-tab-label">
                        {isEn ? "Formula tools" : "公式工具"}
                      </span>
                    </button>
                    <button
                      type="button"
                      role="tab"
                      className={sourceOpen ? "is-active" : ""}
                      aria-selected={sourceOpen}
                      data-classic-bottom-view="source"
                      onClick={() => {
                        setSourceOpen(true);
                        setClassicDockOpen(true);
                      }}
                      aria-keyshortcuts={sourceShortcutKeys}
                      title={
                        documentMode
                          ? isEn
                            ? `Source (${sourceShortcut})`
                            : `源码（${sourceShortcut}）`
                          : isEn
                            ? `LaTeX source (${sourceShortcut})`
                            : `LaTeX 源码（${sourceShortcut}）`
                      }
                    >
                      <Code2 size={16} />
                      <span className="classic-bottom-tab-label">
                        {documentMode
                          ? isEn ? "Source" : "源码"
                          : isEn ? "LaTeX source" : "LaTeX 源码"}
                      </span>
                    </button>
                  </div>
                  <div className="classic-bottom-actions" data-vt-bar-actions>
                    <button
                      type="button"
                      className="icon-button compact classic-bottom-copy"
                      data-classic-bottom-copy
                      onClick={copySource}
                      aria-label={documentMode ? (isEn ? "Copy Markdown" : "复制 Markdown") : isEn ? "Copy LaTeX source" : "复制 LaTeX 源码"}
                      title={documentMode ? (isEn ? "Copy the document as Markdown" : "复制文档的 Markdown") : isEn ? "Copy LaTeX source" : "复制 LaTeX 源码"}
                    >
                      <Copy size={14} />
                    </button>
                    <button
                      type="button"
                      className="icon-button compact classic-bottom-collapse"
                      data-classic-bottom-collapse
                      aria-expanded={classicDockOpen}
                      aria-label={
                        classicDockOpen
                          ? isEn
                            ? "Collapse formula tools and source"
                            : "收起公式工具与源码"
                          : isEn
                            ? "Expand formula tools and source"
                            : "展开公式工具与源码"
                      }
                      title={
                        classicDockOpen
                          ? isEn
                            ? "Collapse bottom panel"
                            : "收起底部面板"
                          : isEn
                            ? "Expand bottom panel"
                            : "展开底部面板"
                      }
                      onClick={() => setClassicDockOpen((open) => !open)}
                    >
                      {classicDockOpen ? (
                        <PanelBottomClose size={14} />
                      ) : (
                        <PanelBottomOpen size={14} />
                      )}
                    </button>
                  </div>
                </nav>
                {classicDockOpen && (
                  <div className="classic-bottom-content">
                    {sourceOpen ? (
                      <div className="source-pane-slot classic-source-pane-slot">
                        {renderSourceEditor({
                          showCollapseAction: false,
                          showCopyAction: false,
                          compact: true,
                        })}
                      </div>
                    ) : (
                      <FormulaToolbar
                        view="tools"
                        layout="horizontal"
                        className="classic-bottom-toolbar"
                        compactDensity={isOfficeWorkspace}
                        onInsert={(command) =>
                          editorRef.current?.insertCommand(command)
                        }
                      />
                    )}
                  </div>
                )}
              </section>
            </div>
          ) : (
            <div
              className={
                "editor-pane-body standard-editor-pane-body" +
                (sourceOpen ? " has-source" : "")
              }
            >
              <div className="editor-pane-scroll">
                {renderVisualEditor()}
              </div>

              <section
                className={"standard-source-dock" + (sourceOpen ? " is-open" : "")}
                aria-label={
                  documentMode
                    ? isEn ? "Formatting and source" : "公式格式与源码"
                    : isEn ? "Formatting and LaTeX source" : "公式格式与 LaTeX 源码"
                }
              >
                <nav
                  ref={setBottomBar}
                  className="standard-source-bar"
                  aria-label={isEn ? "Source bar" : "源码栏"}
                >
                  <div
                    ref={
                      isOfficeWorkspace
                        ? setOfficeFormattingMount
                        : setDesktopClassicControlsMount
                    }
                    className="standard-source-bar-controls"
                    data-vt-bar-strip
                    aria-label={isEn ? "Formula controls" : "公式控制"}
                  />
                  <div
                    className="classic-bottom-tab-group standard-source-bar-tabs"
                    data-vt-bar-tabs
                  >
                    <button
                      type="button"
                      className={
                        "standard-source-toggle" + (sourceOpen ? " is-active" : "")
                      }
                      data-source-toggle
                      aria-expanded={sourceOpen}
                      aria-keyshortcuts={sourceShortcutKeys}
                      title={
                        documentMode
                          ? sourceOpen
                            ? isEn
                              ? `Hide the source (${sourceShortcut})`
                              : `收起源码（${sourceShortcut}）`
                            : isEn
                              ? `Show the source (${sourceShortcut})`
                              : `展开源码（${sourceShortcut}）`
                          : sourceOpen
                            ? isEn
                              ? `Hide LaTeX source (${sourceShortcut})`
                              : `收起 LaTeX 源码（${sourceShortcut}）`
                            : isEn
                              ? `Show LaTeX source (${sourceShortcut})`
                              : `展开 LaTeX 源码（${sourceShortcut}）`
                      }
                      onClick={() => setSourceOpen(!sourceOpen)}
                    >
                      <Code2 size={16} />
                      <span className="classic-bottom-tab-label">
                        {documentMode
                          ? isEn ? "Source" : "源码"
                          : isEn ? "LaTeX source" : "LaTeX 源码"}
                      </span>
                    </button>
                  </div>
                  <div className="standard-source-bar-actions" data-vt-bar-actions>
                    <button
                      type="button"
                      className="icon-button compact classic-bottom-copy"
                      data-standard-source-copy
                      onClick={copySource}
                      aria-label={documentMode ? (isEn ? "Copy Markdown" : "复制 Markdown") : isEn ? "Copy LaTeX source" : "复制 LaTeX 源码"}
                      title={documentMode ? (isEn ? "Copy the document as Markdown" : "复制文档的 Markdown") : isEn ? "Copy LaTeX source" : "复制 LaTeX 源码"}
                    >
                      <Copy size={14} />
                    </button>
                    <button
                      type="button"
                      className="icon-button compact classic-bottom-collapse"
                      data-standard-source-collapse
                      aria-expanded={sourceOpen}
                      aria-label={
                        documentMode
                          ? sourceOpen
                            ? isEn ? "Hide the source" : "收起源码"
                            : isEn ? "Show the source" : "展开源码"
                          : sourceOpen
                            ? isEn
                              ? "Hide LaTeX source"
                              : "收起 LaTeX 源码"
                            : isEn
                              ? "Show LaTeX source"
                              : "展开 LaTeX 源码"
                      }
                      onClick={() => setSourceOpen(!sourceOpen)}
                    >
                      {sourceOpen ? (
                        <PanelBottomClose size={14} />
                      ) : (
                        <PanelBottomOpen size={14} />
                      )}
                    </button>
                  </div>
                </nav>
                {sourceOpen && (
                  <div className="source-pane-slot standard-source-pane-slot">
                    {renderSourceEditor({
                      showCollapseAction: false,
                      showCopyAction: false,
                      compact: true,
                    })}
                  </div>
                )}
              </section>
            </div>
          )}
        </section>

        {!keypadMode && editorLayout === "classic" && sidebarOpen && (
          <>
            <div
              className="workspace-panel-resizer classic-tile-resizer"
              role="separator"
              tabIndex={0}
              aria-orientation="vertical"
              aria-valuemin={MIN_CLASSIC_TILE_WIDTH}
              aria-valuemax={Math.round(classicTileWidthLimit())}
              aria-valuenow={Math.round(classicTileWidth)}
              aria-label={isEn ? "Resize formula tiles" : "调整公式磁贴区宽度"}
              title={
                isEn
                  ? "Resize"
                  : "调整宽度"
              }
              onPointerDown={(event) => startClassicResize("tiles", event)}
              onDoubleClick={() => resetClassicPanelSize("tiles")}
              onKeyDown={(event) => {
                if (event.key === "ArrowLeft") {
                  event.preventDefault();
                  adjustClassicPanelFromKeyboard("tiles", 16);
                } else if (event.key === "ArrowRight") {
                  event.preventDefault();
                  adjustClassicPanelFromKeyboard("tiles", -16);
                } else if (event.key === "Home") {
                  event.preventDefault();
                  commitClassicPanelSize(
                    "tiles",
                    MIN_CLASSIC_TILE_WIDTH,
                    true,
                  );
                } else if (event.key === "End") {
                  event.preventDefault();
                  commitClassicPanelSize(
                    "tiles",
                    classicTileWidthLimit(),
                    true,
                  );
                }
              }}
            />
            <FormulaToolbar
              view="tiles"
              className="classic-tile-toolbar"
              stabilizeTileLayout
              onCollapseTiles={() => onSidebarOpenChange(false)}
              onInsert={(command) => editorRef.current?.insertCommand(command)}
            />
          </>
        )}
      </main>

    </>
  );
}
