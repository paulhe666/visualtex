// The file formula mode saves (.visualtex.json: the formula lines and their settings, types/formula.ts). Both modes'
// Open take it; document mode hands it to formula mode.
import { DOCUMENT_FILE_FORMAT } from "../../../visualtex-document/src/index.ts";
import type { FormulaDocument } from "../types/formula";

/** Dispatched on the window with the formula document to open (detail). */
export const FORMULA_FILE_OPEN_EVENT = "visualtex-formula-file-open";

/** The formula document a file's text holds; null when it is something else. */
export function readFormulaFile(text: string): FormulaDocument | null {
  try {
    const file = JSON.parse(text) as Partial<FormulaDocument> | null;
    return file && Array.isArray(file.formulas) ? (file as FormulaDocument) : null;
  } catch {
    return null;
  }
}

/** Whether a file's name alone does not say which mode it belongs to (its text does). */
export function isJsonFile(name: string): boolean {
  return /\.(json|visualtex)$/i.test(name);
}

/** Whether a JSON file's text is a document of document mode (an earlier version's file). */
export function isDocumentJson(text: string): boolean {
  try {
    return (JSON.parse(text) as { format?: unknown } | null)?.format === DOCUMENT_FILE_FORMAT;
  } catch {
    return false;
  }
}

/** Shows formula mode with the document. */
export function requestOpenFormulaFile(document: FormulaDocument): void {
  window.dispatchEvent(new CustomEvent(FORMULA_FILE_OPEN_EVENT, { detail: document }));
}
