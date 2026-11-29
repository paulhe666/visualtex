// Caret stops (docs/editing-core/DESIGN.md §3). A stop is a kernel offset: the
// position after the atom at that offset (a slot's start is the offset of its
// "first" atom). This module is the one rule for which offsets the caret may
// stand at; keys, Tab, extension and (later) clicks only ever produce these.
import { bodyItems, inIndexList, inMacroInternals, isPlaceholder, isTransparentWrapper, slotItems, slotOf, type CoreAtom } from "./structures.ts";

/** The part of the kernel model the core reads and drives. */
export interface CoreModel {
  readonly lastOffset: number;
  position: number;
  readonly anchor: number;
  readonly selectionIsCollapsed: boolean;
  readonly selectionIsPlaceholder: boolean;
  readonly selection: { readonly ranges: readonly (readonly [number, number])[] };
  readonly root: CoreAtom;
  readonly mode: string;
  at(offset: number): CoreAtom | undefined;
  offsetOf(atom: CoreAtom): number;
  setSelection(anchor: number, focus: number): boolean | void;
  collapseSelection(direction: "forward" | "backward"): boolean;
  announce(command: string, previousPosition?: number): void;
  readonly mathfield: {
    readonly hasEditablePrompts?: boolean;
    readonly host?: Element | null;
    readonly visualTexGeometry?: import("../../tex-layout/src/index.ts").EditorGeometry;
    stopCoalescingUndo(): void;
    switchMode(mode: string): void;
  };
}

/** The start of an empty slot (its only item, if any, is a placeholder). */
function isEmptySlotStart(atom: CoreAtom): boolean {
  if (atom.type !== "first") return false;
  const slot = slotOf(atom);
  if (!slot) return false;
  const items = slotItems(slot);
  return items.length === 0 || (items.length === 1 && isPlaceholder(items[0]));
}

/** A structure that captures the selection but whose body is still edited in place: accents and \mathop. */
function hasEditableBody(atom: CoreAtom): boolean {
  return atom.type === "accent" || atom.command === "\\mathop";
}

export function isAllowedStop(model: CoreModel, offset: number): boolean {
  const atom = model.at(offset);
  if (!atom) return false;
  // a placeholder is reached from the stop before it: an empty slot has one stop
  if (isPlaceholder(atom) || atom.type === "prompt") return false;
  // a macro (\ket, \braket, ...) is one structure: only its arguments have stops
  if (atom.type === "macro-argument" || inMacroInternals(atom)) return false;
  // structures that capture the selection (\not, boxes, phantoms, ...) have no inner stops. Not counted: an accent
  // or \mathop, whose body is a slot as any structure's (\hat{a} could be typed but never edited again), and what a
  // macro's own expansion wraps around one of its arguments (\mel's \smash, \va's \vec): its arguments are its slots
  // and always reachable
  let inExpansion = false;
  for (let p = atom.parent; p; p = p.parent) {
    if (p.type === "macro-argument") inExpansion = true;
    else if (p.type === "macro") inExpansion = false;
    else if (p.captureSelection && !inExpansion && !hasEditableBody(p)) return false;
  }
  // a transparent wrapper ({…}, \displaystyle …) has no stops of its own: not after it (the stop after its last item
  // is that place) and not at its start (the stop before it is) — an empty one keeps both, as an empty group did
  if (isTransparentWrapper(atom) && bodyItems(atom).length > 0) return false;
  if (atom.type === "first" && isTransparentWrapper(atom.parent) && !isEmptySlotStart(atom)) return false;
  // structures that skip their inner boundaries still have the one stop of an
  // empty slot (an accent's or an over/under's body, \underarc's, has all its stops)
  if (atom.parent?.skipBoundary && !isTransparentWrapper(atom.parent) && atom.parent.type !== "accent" && atom.parent.type !== "overunder" && !isEmptySlotStart(atom)) {
    if (!atom.isFirstSibling && atom.isLastSibling) return false;
    if (atom.type === "first") return false;
  }
  // amsmath's \leftroot and \uproot draw nothing: no stop after them in a root's index
  if (atom.command === "\\leftroot" || atom.command === "\\uproot") return false;
  // a tensor index string has stops only in its indices (an empty one keeps its slot's stop)
  if (inIndexList(atom) && !isEmptySlotStart(atom)) return false;
  if (model.mathfield.hasEditablePrompts && !atom.parentPrompt) return false;
  return true;
}

/** Every allowed stop, in keyboard order (the kernel's offset order follows the core's slot order). */
export function allowedStops(model: CoreModel): number[] {
  const out: number[] = [];
  for (let offset = 0; offset <= model.lastOffset; offset++) if (isAllowedStop(model, offset)) out.push(offset);
  return out;
}
