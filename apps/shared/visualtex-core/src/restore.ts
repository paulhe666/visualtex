// Restore after a rewrite (docs/editing-core/DESIGN.md §6.10). When the
// formula is replaced (an input conversion, a reparse, symbol re-rendering),
// the caret is carried through an alignment of the old and new atoms: if the
// atom before the caret survived, the caret follows it; if it was rewritten,
// the caret goes after its replacement. Not by distance from the end, which
// fails as soon as anything after the caret changes too.
import { goTo, goToStop } from "./navigation.ts";
import { allowedStops, type CoreModel } from "./stops.ts";
import type { CoreAtom } from "./structures.ts";

/** The caret and the formula it was in, to carry through a rewrite. */
export interface CaretSnapshot {
  atoms: string[];
  position: number;
  anchor: number;
  collapsed: boolean;
  /** Offsets of the scripts around the caret that a typed "{" opened and no "}" closed yet (CoreAtom.visualTexBracedScript). */
  bracedScripts: number[];
}

function branchOf(atom: CoreAtom): string {
  return Array.isArray(atom.parentBranch) ? atom.parentBranch.join(",") : atom.parentBranch ?? "";
}

/**
 * An atom as the alignment compares it: what it is and where in the structure, the structures around it included.
 * (By depth alone the empty start of a new \operatorname{Tr} matched the start of the ( ) after it, where the caret
 * was, and the caret went in front of Tr.)
 */
function describe(atom: CoreAtom | undefined): string {
  if (!atom) return "";
  let path = "";
  for (let child = atom, p = atom.parent; p; child = p, p = p.parent) path += `<${p.type ?? ""}:${p.command ?? ""}:${branchOf(child)}`;
  return `${atom.type ?? ""}|${atom.value ?? ""}|${atom.command ?? ""}${path}`;
}

function describeAll(model: CoreModel): string[] {
  const out: string[] = [];
  for (let offset = 0; offset <= model.lastOffset; offset++) out.push(describe(model.at(offset)));
  return out;
}

/** The offsets of the scripts around the caret still open by a typed "{". */
export function bracedScriptOffsets(model: CoreModel): number[] {
  const out: number[] = [];
  for (let atom = model.at(model.position); atom?.parent; atom = atom.parent) {
    if (atom.parentBranch !== "superscript" && atom.parentBranch !== "subscript") continue;
    const start = atom.parent.branch(atom.parentBranch)?.[0];
    if (start?.visualTexBracedScript) out.push(model.offsetOf(start));
  }
  return out;
}

/** Mark the scripts starting at these offsets as open by a typed "{" (atoms made anew carry no mark). */
export function markBracedScripts(model: CoreModel, offsets: readonly number[]): void {
  for (const offset of offsets) {
    const atom = offset >= 0 ? model.at(offset) : undefined;
    if (atom?.type === "first" && (atom.parentBranch === "superscript" || atom.parentBranch === "subscript")) atom.visualTexBracedScript = true;
  }
}

export function captureCaret(model: CoreModel): CaretSnapshot {
  return {
    atoms: describeAll(model),
    position: model.position,
    anchor: model.anchor,
    collapsed: model.selectionIsCollapsed,
    bracedScripts: bracedScriptOffsets(model),
  };
}

/** For each old offset, the new offset of the same atom (-1: rewritten), by a longest common subsequence. */
function align(a: string[], b: string[]): number[] {
  const n = a.length;
  const m = b.length;
  // suffix LCS lengths: lcs[i][j] for a[i..], b[j..]
  const lcs = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1));
  for (let i = n - 1; i >= 0; i--)
    for (let j = m - 1; j >= 0; j--) lcs[i][j] = a[i] === b[j] ? lcs[i + 1][j + 1] + 1 : Math.max(lcs[i + 1][j], lcs[i][j + 1]);
  const map = new Array<number>(n).fill(-1);
  for (let i = 0, j = 0; i < n && j < m; ) {
    if (a[i] === b[j]) map[i++] = j++;
    else if (lcs[i + 1][j] >= lcs[i][j + 1]) i++;
    else j++;
  }
  return map;
}

/** Where an old offset is in the new formula. */
function carry(map: number[], offset: number, newLast: number): number {
  if (map[offset] >= 0) return map[offset];
  // rewritten: after the replacement, i.e. just before the next atom that survived
  for (let i = offset + 1; i < map.length; i++) if (map[i] >= 0) return Math.max(0, map[i] - 1);
  return newLast;
}

/** Put the caret (a selection collapses to its moving end) where the snapshot's caret went. */
export function restoreCaret(model: CoreModel, snapshot: CaretSnapshot): boolean {
  const map = align(snapshot.atoms, describeAll(model));
  markBracedScripts(model, snapshot.bracedScripts.map((offset) => map[offset] ?? -1));
  let target = Math.min(carry(map, snapshot.position, model.lastOffset), model.lastOffset);
  const stops = allowedStops(model);
  if (!stops.includes(target)) {
    // the nearest stop at or after it (else before it)
    target = stops.find((s) => s >= target) ?? stops[stops.length - 1] ?? 0;
    return goTo(model, target);
  }
  return goToStop(model, target);
}
