// VisualTeX editing core (docs/editing-core/DESIGN.md): the one owner of where
// the caret is shown and where things are on the page. The layout engine
// computes the geometry of every caret stop, empty slot and atom while it lays
// the formula out; the kernel and the app ask this module instead of
// measuring the drawn page.
import { caretReach, stopAt, type CaretState, type EditorGeometry, type GeometryRect } from "../../tex-layout/src/index.ts";
import { enterSlot, firstEmptySlotStop, goToStop, moveHorizontal, moveToSlotEdge, space, tab, vertical, type EditingHost, type SelectionDragHost, type SpaceKernel } from "./navigation.ts";
import { itemAt, type FormulaPoint } from "./pointer.ts";
import { rectHitTest, type RectHitView } from "./rectHit.ts";
import { extend, extendTo, select, selectGroup, selectItem, selectSlot } from "./selection.ts";
import { caretMode, inTextRun } from "./text.ts";
import { ampersandAction, collapseToEnd, enterAction, escapeAction, type AmpersandAction, type EnterAction, type EscapeAction, type KeyModifiers } from "./keys.ts";
import { bracedScriptOffsets, captureCaret, markBracedScripts, restoreCaret, type CaretSnapshot } from "./restore.ts";
import { allowedStops, isAllowedStop, type CoreModel } from "./stops.ts";
import { isTransparentWrapper, slotOrder, type CoreAtom, type FractionOrder, type Slot, type SlotKey } from "./structures.ts";

export type { EditingHost, SelectionDragHost, SpaceKernel } from "./navigation.ts";
export type { AmpersandAction, EnterAction, EscapeAction, KeyModifiers } from "./keys.ts";
export type { CaretSnapshot } from "./restore.ts";
export type { CoreAtom, SlotKey } from "./structures.ts";

const TEN_PT = 10 * 65536;

/** A rectangle in page (client) pixels. */
export interface ClientRect {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

interface Frame {
  left: number;
  baselineTop: number;
  /** page pixels per sp */
  px: number;
  /** horizontal space (px) the editor's row alignment adds before x */
  align: (x: number) => number;
  /** the alignment markers (sp) and the space (px) added at each */
  markers: number[];
  spaces: number[];
}

// The minimal shape of the kernel mathfield the core reads.
interface KernelMathfield {
  model: CoreModel;
  field?: HTMLElement | null;
  host?: HTMLElement | null;
  visualTexGeometry?: EditorGeometry;
  /** which way of standing at a stop the caret has (navigation.ts caretLevel) */
  visualTexCaretLevel?: { offset: number; level: number };
}

export interface EditingCore {
  /** Where the caret is shown: a stop, an empty slot, or nowhere (a range is selected). */
  caretState(mathfield: KernelMathfield): CaretState;
  /** The geometry of the field's last render. */
  geometry(mathfield: KernelMathfield): EditorGeometry | null;
  /** A formula-unit rectangle (sp, y down from the baseline) in page pixels. */
  toClient(mathfield: KernelMathfield, rect: GeometryRect): ClientRect | null;
  /** The page rectangle of an atom (its own material and its descendants'). */
  atomBounds(mathfield: KernelMathfield, atom: unknown): ClientRect | null;
  /** The page rectangle of the caret bar's boundary (zero width), or null. */
  caretRect(mathfield: KernelMathfield): ClientRect | null;
  /** The page rectangle of the whole caret (zero width): the bar as tall as its region, and the line below it. */
  caretReachRect(mathfield: KernelMathfield): ClientRect | null;
  /** The page rectangle of a caret stop (zero width; an empty slot's marker edge), or null: a drop caret. */
  stopRect(mathfield: KernelMathfield, offset: number): ClientRect | null;
  /** The app's side of dragging a field's selection (EditingHost.selectionDrag), if any. */
  selectionDragHost(field: Element | undefined): SelectionDragHost | undefined;
  /** The caret point popovers and menus anchor to: right/bottom of the caret. */
  caretPoint(mathfield: KernelMathfield): { x: number; y: number; height: number } | null;
  /** Where text input lands (the IME candidate window opens beside it): the caret, or a selection's moving end. */
  imeAnchor(mathfield: KernelMathfield): ClientRect | null;

  // --- pointer and selection (DESIGN §6.9) ---
  /** The caret stop a page point means (null: the field has no geometry yet). */
  hitTest(mathfield: KernelMathfield, clientX: number, clientY: number): number | null;
  /** Select from one stop to another, widened to a run of siblings. */
  select(model: CoreModel, anchor: number, focus: number): boolean;
  /** Shift+Left/Right. */
  extend(model: CoreModel, direction: -1 | 1): boolean;
  /** Extend the selection from its anchor to a stop (Shift+click, drags, Shift+Home/End, word steps). */
  extendTo(model: CoreModel, focus: number): boolean;
  /** Double click: select the word or structure at a page point. */
  selectItemAt(mathfield: KernelMathfield, clientX: number, clientY: number): boolean;
  /** Triple click: select the slot at a page point. */
  selectSlotAt(mathfield: KernelMathfield, clientX: number, clientY: number): boolean;
  /** The selectGroup command: the item at the caret. */
  selectGroup(model: CoreModel): boolean;

  // --- structure and movement (DESIGN §4, §6) ---
  /** The keyboard order of an atom's slots (the kernel derives its atom order from it). */
  slotOrder(atom: CoreAtom, fractionOrder: FractionOrder): SlotKey[];
  /** Whether the caret may stand at a kernel offset. */
  isAllowedStop(model: CoreModel, offset: number): boolean;
  /** A bare group or a style switch: no stops of its own, keys reach through it (structures.ts). */
  isTransparentWrapper(atom: CoreAtom | undefined): boolean;
  /** Every allowed stop, in keyboard order. */
  allowedStops(model: CoreModel): number[];
  moveHorizontal(model: CoreModel, direction: -1 | 1): boolean;
  /** Home/End (thenFormula: a second press goes to the formula's start/end) and Ctrl+Arrow. */
  moveToSlotEdge(model: CoreModel, direction: -1 | 1, thenFormula: boolean): boolean;
  tab(model: CoreModel, direction: -1 | 1, fractionOrder: FractionOrder): boolean;
  vertical(model: CoreModel, direction: -1 | 1, fractionOrder: FractionOrder, extend?: boolean): boolean;
  /** Space in math: a word space beside text, else a visible space (\ ); it never moves the caret. */
  space(model: CoreModel, kernel: SpaceKernel): boolean;

  // --- text runs (DESIGN §6.6) ---
  /** Whether the caret at a stop stands inside a text run (between two of its characters). */
  inTextRun(model: CoreModel, offset: number): boolean;
  /** The input mode at a stop: text inside a text run, else that of the material there. */
  caretMode(model: CoreModel, offset: number): string;

  // --- Enter and Escape (DESIGN §6.11) ---
  /** What Enter does (rawLatex: the LaTeX box holds typed text). */
  enterAction(model: CoreModel, keys: KeyModifiers, rawLatex: boolean): EnterAction;
  /** What Escape does (rawLatex: the LaTeX box holds typed text). */
  escapeAction(model: CoreModel, keys: KeyModifiers, rawLatex: boolean): EscapeAction;
  /** What & does (alignRows: multi-line formulas are written as align). */
  ampersandAction(model: CoreModel, keys: KeyModifiers, rawLatex: boolean, alignRows: boolean): AmpersandAction;
  /** Collapse the selection to its end. */
  collapseToEnd(model: CoreModel): boolean;

  // --- restore after a rewrite (DESIGN §6.10) ---
  /** The caret and the formula around it, before the formula is replaced. */
  captureCaret(model: CoreModel): CaretSnapshot;
  /** After the replacement: the caret where its atom went (after the replacement when that atom was rewritten). */
  restoreCaret(model: CoreModel, snapshot: CaretSnapshot): boolean;

  /** The scripts around the caret opened with a typed "{" (§6.13), as offsets: for a saved state. */
  bracedScriptOffsets(model: CoreModel): number[];
  /** Mark them again in the state read back. */
  markBracedScripts(model: CoreModel, offsets: readonly number[]): void;

  // --- empty slots (DESIGN §6.7) ---
  /** Put the caret at an offset; a placeholder's offset means its empty slot. */
  goToStop(model: CoreModel, offset: number): boolean;
  /** The first empty slot within freshly inserted atoms (keyboard order), if any. */
  firstEmptySlotStop(model: CoreModel, atoms: readonly CoreAtom[]): number | undefined;
  /** Enter a slot (a matrix cell for &): at its first empty slot, else at its end. */
  enterSlot(model: CoreModel, slot: Slot, direction: -1 | 1): boolean;
  /** The app's handlers for a field (Up/Down leaving the formula, key commands, ...). */
  setHost(field: Element, host: EditingHost | null): void;
  /** The field's key entry: offer a keydown to the app's key commands; true when one handled it. */
  offerKey(field: Element | undefined, event: KeyboardEvent): boolean;
}

function frameOf(mathfield: KernelMathfield, geometry: EditorGeometry): Frame | null {
  const root = mathfield.field?.querySelector<HTMLElement>(".ML__vtx");
  if (!root) return null;
  const box = root.getBoundingClientRect();
  // The scale and the baseline are read from what is drawn: the root's font size and its strut, whose bottom is the
  // baseline (painter.ts formulaHtml). They used to come from the box's height taken as the geometry's, which covers
  // the caret's room — but a document's formula is drawn without that room (visualTexNoCaretRoom: the size of its
  // picture), so its scale came out 10-20% small and every click landed further right of its caret the further right
  // it was in the formula (2026-11-29, the user: "off by a fixed distance").
  const fontPx = parseFloat(getComputedStyle(root).fontSize) || 0;
  const strut = root.querySelector<HTMLElement>(":scope > .ML__strut");
  const strutEm = strut ? parseFloat(strut.style.height) : NaN;
  const strutBox = strut?.getBoundingClientRect();
  // (a transform or a zoom scales the strut with the rest)
  const drawn = strutBox && strutEm > 0 && fontPx > 0 ? strutBox.height / (strutEm * fontPx) : 1;
  const total = geometry.height + geometry.depth;
  const px = fontPx > 0 ? (fontPx * drawn) / TEN_PT : box.height > 0 && total > 0 ? box.height / total : 0;
  const baselineTop = strutBox && strutEm > 0 ? strutBox.bottom : box.top + geometry.height * px;
  const markers = geometry.alignMarkers;
  let spaces: number[] = [];
  if (markers.length > 0) {
    const style = getComputedStyle(mathfield.host ?? root);
    const read = (name: string) => parseFloat(style.getPropertyValue(name)) || 0;
    spaces = markers.map(
      (_, j) => read(`--visualtex-align-marker-${j}-left`) + read(`--visualtex-align-marker-${j}-right`),
    );
  }
  const align = (x: number) => {
    let s = 0;
    for (let j = 0; j < markers.length && markers[j] <= x; j++) s += spaces[j];
    return s;
  };
  return { left: box.left, baselineTop, px, align, markers, spaces };
}

/** A page point in formula units (a point inside an alignment space is at its marker). */
function fromClient(frame: Frame, clientX: number, clientY: number): FormulaPoint {
  const y = (clientY - frame.baselineTop) / frame.px;
  let shift = 0;
  for (let j = 0; j < frame.markers.length; j++) {
    const at = frame.left + frame.markers[j] * frame.px + shift;
    if (clientX < at) break;
    if (clientX < at + frame.spaces[j]) return { x: frame.markers[j], y };
    shift += frame.spaces[j];
  }
  return { x: (clientX - frame.left - shift) / frame.px, y };
}

/**
 * What the rectangle hit test (rectHit.ts) reads of a field: its geometry in
 * page pixels, the row it stands in (the field's box: a formula row, an inline
 * formula's line) and the pixels and font size it is drawn with.
 */
function rectHitView(mathfield: KernelMathfield): RectHitView | null {
  const geometry = mathfield.visualTexGeometry;
  const frame = geometry && frameOf(mathfield, geometry);
  const row = (mathfield.host ?? mathfield.field) as HTMLElement | null | undefined;
  if (!geometry || !frame || !row) return null;
  const band = row.getBoundingClientRect();
  return {
    model: mathfield.model,
    geometry,
    toPage: (box) => ({
      left: frame.left + box.x0 * frame.px + frame.align(box.x0),
      right: frame.left + box.x1 * frame.px + frame.align(box.x0),
      top: frame.baselineTop + box.y0 * frame.px,
      bottom: frame.baselineTop + box.y1 * frame.px,
    }),
    band: { top: band.top, bottom: band.bottom },
    scale: globalThis.devicePixelRatio || 1,
    fontPx: frame.px * TEN_PT,
  };
}

export function createEditingCore(): EditingCore {
  const hosts = new WeakMap<Element, EditingHost>();
  const pointOf = (mathfield: KernelMathfield, clientX: number, clientY: number) => {
    const geometry = core.geometry(mathfield);
    const frame = geometry && frameOf(mathfield, geometry);
    return geometry && frame ? { geometry, point: fromClient(frame, clientX, clientY) } : null;
  };
  const hostOf = (model: CoreModel) => {
    const field = model.mathfield.host;
    return field ? hosts.get(field) : undefined;
  };
  const core: EditingCore = {
    caretState(mathfield) {
      const model = mathfield.model;
      if (model.selectionIsCollapsed) {
        const held = mathfield.visualTexCaretLevel;
        return { kind: "stop", offset: model.position, level: held && held.offset === model.position ? held.level : 0 };
      }
      if (model.selectionIsPlaceholder) {
        const p = model.at(Math.max(model.position, model.anchor));
        if (p && (p.type === "placeholder" || p.type === "prompt")) return { kind: "empty", placeholder: p as never };
      }
      return { kind: "none" };
    },

    geometry(mathfield) {
      return mathfield.visualTexGeometry ?? null;
    },

    toClient(mathfield, rect) {
      const geometry = core.geometry(mathfield);
      if (!geometry) return null;
      const frame = frameOf(mathfield, geometry);
      if (!frame) return null;
      return {
        left: frame.left + rect.x0 * frame.px + frame.align(rect.x0),
        right: frame.left + rect.x1 * frame.px + frame.align(rect.x0),
        top: frame.baselineTop + rect.y0 * frame.px,
        bottom: frame.baselineTop + rect.y1 * frame.px,
      };
    },

    atomBounds(mathfield, atom) {
      const region = core.geometry(mathfield)?.regions.get(atom);
      return region ? core.toClient(mathfield, region) : null;
    },

    stopRect(mathfield, offset) {
      const geometry = core.geometry(mathfield);
      if (!geometry) return null;
      const atom = mathfield.model.at(offset + 1) as { type?: string; leftSibling?: unknown } | undefined;
      // the stop of an empty slot is the one before its placeholder: the caret touches the marker
      if (atom && (atom.type === "placeholder" || atom.type === "prompt")) {
        const m = geometry.markers.get(atom as never);
        if (m) return core.toClient(mathfield, { x0: m.x0, x1: m.x0, y0: m.y0, y1: m.y1 });
      }
      const c = geometry.stops[offset];
      return c ? core.toClient(mathfield, { x0: c.x, x1: c.x, y0: c.top, y1: c.bottom }) : null;
    },

    selectionDragHost(field) {
      return field ? hosts.get(field)?.selectionDrag : undefined;
    },

    caretRect(mathfield) {
      const geometry = core.geometry(mathfield);
      if (!geometry) return null;
      const state = core.caretState(mathfield);
      if (state.kind === "stop") {
        const c = stopAt(geometry.stops, state.offset, state.level);
        return c ? core.toClient(mathfield, { x0: c.x, x1: c.x, y0: c.top, y1: c.bottom }) : null;
      }
      if (state.kind === "empty") {
        const m = geometry.markers.get(state.placeholder);
        return m ? core.toClient(mathfield, { x0: m.x0, x1: m.x0, y0: m.y0, y1: m.y1 }) : null;
      }
      return null;
    },

    caretPoint(mathfield) {
      // below the whole caret: the L-shaped caret's line stands under its region's box
      const r = core.caretReachRect(mathfield) ?? core.caretRect(mathfield);
      return r ? { x: r.right, y: r.bottom, height: r.bottom - r.top } : null;
    },

    caretReachRect(mathfield) {
      const geometry = core.geometry(mathfield);
      const state = core.caretState(mathfield);
      const c = geometry && state.kind === "stop" ? stopAt(geometry.stops, state.offset, state.level) : null;
      if (!c) return null;
      const reach = caretReach(c);
      return core.toClient(mathfield, { x0: c.x, x1: c.x, y0: reach.top, y1: reach.bottom });
    },

    imeAnchor(mathfield) {
      const caret = core.caretRect(mathfield);
      if (caret) return caret;
      const c = core.geometry(mathfield)?.stops[mathfield.model.position];
      return c ? core.toClient(mathfield, { x0: c.x, x1: c.x, y0: c.top, y1: c.bottom }) : null;
    },

    hitTest(mathfield, clientX, clientY) {
      const view = rectHitView(mathfield);
      return view ? rectHitTest(view, clientX, clientY) : null;
    },
    select,
    extend,
    extendTo,
    selectItemAt(mathfield, clientX, clientY) {
      const at = pointOf(mathfield, clientX, clientY);
      const item = at ? itemAt(mathfield.model, at.geometry, at.point) : null;
      return item ? selectItem(mathfield.model, item) : false;
    },
    selectSlotAt(mathfield, clientX, clientY) {
      const stop = core.hitTest(mathfield, clientX, clientY);
      return stop === null ? false : selectSlot(mathfield.model, stop);
    },
    selectGroup,

    slotOrder,
    isAllowedStop,
    isTransparentWrapper,
    allowedStops,
    moveHorizontal(model, direction) {
      return moveHorizontal(model, direction, hostOf(model));
    },
    moveToSlotEdge,
    tab(model, direction, fractionOrder) {
      return tab(model, direction, { fractionOrder, host: hostOf(model) });
    },
    vertical(model, direction, fractionOrder, extend = false) {
      return vertical(model, direction, { fractionOrder, host: hostOf(model) }, extend);
    },
    space,
    inTextRun,
    caretMode,
    enterAction,
    escapeAction,
    ampersandAction,
    collapseToEnd,
    captureCaret,
    restoreCaret,
    bracedScriptOffsets,
    markBracedScripts,
    goToStop,
    firstEmptySlotStop,
    enterSlot,
    setHost(field, host) {
      if (host) hosts.set(field, host);
      else hosts.delete(field);
    },
    offerKey(field, event) {
      const commands = (field && hosts.get(field)?.keyCommands) ?? [];
      for (const command of commands) if (command(event)) return true;
      return false;
    },
  };
  return core;
}
