import type { ReactNode, RefObject } from "react";
import type { QuickOcrCaptureMode } from "@platform/quickOcr";
import type {
  MathEditorHandle,
  MathEditorInsertionTarget,
} from "../editor/MathEditor";
import type { ReplaceDocumentEntry } from "../history/historyTypes";
import type { MathMlFormula } from "../export/mathMlClipboard";
import type { DocumentSnapshot } from "../history/historyTypes";

export type WorkspaceMode =
  | "desktop"
  | "office-create"
  | "office-edit";

export type WorkspaceExportFormat = "markdown" | "svg" | "png";

export interface WorkspaceOcrRecognizerOption {
  id: string;
  group?: "local" | "api";
  labelZh: string;
  labelEn: string;
}

export interface EditorWorkspaceProps {
  mode: WorkspaceMode;

  showUpdateActions: boolean;
  showOfficeActions: boolean;
  showOcrActions: boolean;

  primaryActionLabel?: string;
  officeHeaderLeadingControls?: ReactNode;
  officeHeaderTrailingActions?: ReactNode;
  desktopHeaderControls?: ReactNode;
  desktopTopToolsMount?: HTMLElement | null;
  /** Document mode: where the document's toolbar goes (the app header); none = above the document. */
  documentToolbarMount?: HTMLElement | null;
  keypadMode?: boolean;

  onPrimaryAction?: () => Promise<void>;
  onCancel?: () => Promise<void>;
  /** 识别▾ > image file: the app's OCR dialog */
  onOpenImageOcr?: () => void;
  /** 视图▾ > keypad: switch the main window to the keypad */
  onKeypadToggle?: () => void;
  keypadShortcut?: string;
  /** the LaTeX format button: in the formula dock beside copy (main window) */
  latexFormatControl?: ReactNode;

  editorRef: RefObject<MathEditorHandle | null>;
  editorInstanceKey?: string;
  sourceDocumentRevision?: number;
  reuseEditorLineSlots?: boolean;
  sidebarOpen: boolean;
  onSidebarOpenChange: (open: boolean) => void;
  onPasteImage?: (
    file: File,
    target: MathEditorInsertionTarget,
  ) => Promise<void>;
  onCopyPng?: () => Promise<void>;
  /** Formulas copied as MathML from the rows' right-click menu (the app copies them and says so). */
  onCopyMathMl?: (formulas: MathMlFormula[]) => Promise<void>;
  onCopy: () => Promise<void>;
  onReplaceDocument: (
    snapshot: DocumentSnapshot,
    source: ReplaceDocumentEntry["source"],
  ) => boolean;

  ocrRecognizer?: string;
  ocrRecognizers?: readonly WorkspaceOcrRecognizerOption[];
  ocrBusy?: boolean;
  onOcrRecognizerChange?: (recognizer: string) => void;
  onQuickOcr?: () => void;
  quickOcrCaptureMode?: QuickOcrCaptureMode;
  onQuickOcrCaptureModeChange?: (mode: QuickOcrCaptureMode) => void;
  silentOcrEnabled?: boolean;
  silentOcrShortcut?: string;
  onSilentOcrEnabledChange?: (enabled: boolean) => void;
  /** 保留编号: OCR results keep their equation numbers (\\tag). */
  keepEquationNumbers?: boolean;
  onKeepEquationNumbersChange?: (keep: boolean) => void;
  ocrOverlay?: ReactNode;
}
