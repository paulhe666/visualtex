// Click -> caret (docs/editing-core/DESIGN.md §5 hitTest, §6.9), after AxMath
// (research: claude-work/axmath-mouse-reverse, selection-caret.md §2): no
// nearest-point search and no glyph outlines, but rectangles in device pixels.
// Each atom has two: its box — across, its advance, from the caret before it
// to the caret after it (layout boxes, so the space around an operator is the
// operator's and there are no gaps between atoms); up and down, its own box,
// at the top level of the formula the whole row — and its reach: the box 1 px
// wider each side (3 px left of a slot's start, so the caret before the first
// item is easy to reach) and a fraction of the font size higher and lower.
// One rule decides between neighbours: a box holding the point wins over a
// reach holding it — along a slot's atoms and among an atom's slots alike
// (AxMath tries the rectangles in order and the first wins, so a base took
// the pixel or two where its scripts start, and a subscript's margin the
// lower part of the superscript above it; where scripts are drawn 3 px wide
// that was half a letter, clicked in vain, 2026-11-29). In an atom its slots
// are tried first, in their order; when no slot holds the point, the middle
// of the atom's own box decides: the caret after it (right half) or before it
// (left half). The start of a slot (an empty slot: its marker) has only a
// reach. Nothing in the row: the formula's start or end, whichever side of its
// start the point is. Pixels are truncated as Windows does and rectangles hold
// their left and top edges but not their right and bottom ones.
import type { EditorGeometry } from "../../tex-layout/src/index.ts";
import { regionOf } from "./pointer.ts";
import { allowedStops, type CoreModel } from "./stops.ts";
import { isPlaceholder, slotAtoms, slotOrder, wrapperEnd, type CoreAtom } from "./structures.ts";

/**
 * How far an atom's rectangle reaches above and below its box, in em of the
 * formula's font. AxMath reads it from its style profile (+0x14 times the font
 * size); the value is not in the program, so this one is a choice.
 */
export const HIT_VERTICAL_MARGIN_EM = 0.2;

interface FormulaBox {
  x0: number;
  x1: number;
  y0: number;
  y1: number;
}

/** A page rectangle in CSS pixels. */
interface PageBox {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

/** What the rectangle hit test reads of a rendered formula. */
export interface RectHitView {
  model: CoreModel;
  geometry: EditorGeometry;
  /** A formula-unit box in page (CSS) pixels. */
  toPage(box: FormulaBox): PageBox | null;
  /** The row the formula stands in, in page pixels: its top level spans it. */
  band: { top: number; bottom: number };
  /** Device pixels per CSS pixel: the pixels AxMath counts in. */
  scale: number;
  /** The formula's font size in CSS pixels. */
  fontPx: number;
}

/** Device pixels: left and top included, right and bottom excluded (PtInRect). */
interface PixelRect {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

const contains = (r: PixelRect, x: number, y: number) => x >= r.left && x < r.right && y >= r.top && y < r.bottom;

const topLevel = (model: CoreModel, atom: CoreAtom) => atom.parent === model.root;

/** The atoms of the slot an atom is in, with the slot's start ("first") at the head. */
function siblings(atom: CoreAtom): CoreAtom[] {
  if (!atom.parent || atom.parentBranch === undefined) return [];
  return slotAtoms({ owner: atom.parent, key: atom.parentBranch });
}

/** The box of a slot's start: the empty slot's marker, else the caret's band at that start. */
function startBox(view: RectHitView, first: CoreAtom): FormulaBox | null {
  const items = siblings(first).filter((a) => a.type !== "first");
  if (items.length === 1 && isPlaceholder(items[0])) {
    const marker = view.geometry.markers.get(items[0] as never);
    if (marker) return marker;
  }
  const stop = view.geometry.stops[view.model.offsetOf(first)];
  return stop ? { x0: stop.x, x1: stop.x, y0: stop.top, y1: stop.bottom } : null;
}

/**
 * An atom's own box (a placeholder among other items: its marker). An atom the layout gives no box of its own — a
 * group, an array, a style switch: containers drawn only through what they hold — spans the boxes of its contents.
 */
function boxOf(view: RectHitView, atom: CoreAtom): FormulaBox | null {
  const own = regionOf(view.geometry, atom) ?? (isPlaceholder(atom) ? view.geometry.markers.get(atom as never) ?? null : null);
  if (own) return own;
  let box: FormulaBox | null = null;
  for (const child of atom.children) {
    const r = view.geometry.regions.get(child as never) as FormulaBox | undefined;
    if (!r) continue;
    box = box ? { x0: Math.min(box.x0, r.x0), x1: Math.max(box.x1, r.x1), y0: Math.min(box.y0, r.y0), y1: Math.max(box.y1, r.y1) } : { ...r };
  }
  return box;
}

/**
 * An atom's box across its advance, as tall as its own box: from the caret
 * before it (or its ink, where that begins further left: a script after a
 * structure) to the caret after it, but not past where the next item's ink
 * begins (the caret after a structure is drawn a little outside it, over a
 * script that follows; an accent's arrow may reach over its script).
 */
function advanceBox(view: RectHitView, atom: CoreAtom): FormulaBox | null {
  const region = boxOf(view, atom);
  if (!region) return null;
  const model = view.model;
  const after = view.geometry.stops[model.offsetOf(atom)];
  // the caret before the atom, when it is on the atom's line (on a formula set on several lines the
  // first atom of a line has it at the end of the line before)
  const beforeStop = atom.leftSibling ? view.geometry.stops[model.offsetOf(atom.leftSibling)] : null;
  const before = beforeStop && (!after || beforeStop.baseline === after.baseline || !view.geometry.lines) ? beforeStop : null;
  const next = atom.rightSibling ? boxOf(view, atom.rightSibling) : null;
  const x0 = before ? Math.min(region.x0, before.x) : region.x0;
  let x1 = after ? after.x : region.x1;
  if (next && next.x0 > x0 && next.x0 < x1) x1 = next.x0;
  return { x0, x1, y0: region.y0, y1: region.y1 };
}

/**
 * The lines of a formula set on several lines (VisualTeX Anywhere), top to bottom: each line's band
 * (sp), the bands meeting halfway between lines and the first and last reaching the row's edges.
 */
function lineBands(view: RectHitView): { baseline: number; y0: number; y1: number }[] {
  const pieces = view.geometry.lines?.pieces ?? [];
  const byLine = new Map<number, { baseline: number; y0: number; y1: number }>();
  for (const p of pieces) {
    const line = byLine.get(p.y);
    if (line) {
      line.y0 = Math.min(line.y0, p.y - p.height);
      line.y1 = Math.max(line.y1, p.y + p.depth);
    } else byLine.set(p.y, { baseline: p.y, y0: p.y - p.height, y1: p.y + p.depth });
  }
  const lines = [...byLine.values()].sort((a, b) => a.baseline - b.baseline);
  if (lines.length < 2) return [];
  return lines.map((line, i) => ({
    baseline: line.baseline,
    y0: i === 0 ? -Infinity : (lines[i - 1].y1 + line.y0) / 2,
    y1: i === lines.length - 1 ? Infinity : (line.y1 + lines[i + 1].y0) / 2,
  }));
}

/** The band (page pixels) of the line a top-level atom is on, when the formula has several lines. */
function lineBandOf(view: RectHitView, atom: CoreAtom): { top: number; bottom: number } | null {
  const bands = lineBands(view);
  if (!bands.length) return null;
  const stop = view.geometry.stops[view.model.offsetOf(atom)];
  const baseline = stop?.baseline;
  if (baseline === undefined) return null;
  let line = bands[0];
  for (const b of bands) if (Math.abs(b.baseline - baseline) < Math.abs(line.baseline - baseline)) line = b;
  const page = view.toPage({ x0: 0, x1: 0, y0: Number.isFinite(line.y0) ? line.y0 : line.baseline, y1: Number.isFinite(line.y1) ? line.y1 : line.baseline });
  if (!page) return null;
  return {
    top: Number.isFinite(line.y0) ? page.top : view.band.top,
    bottom: Number.isFinite(line.y1) ? page.bottom : view.band.bottom,
  };
}

/** An atom's rectangle: its box, or with `reach` the box grown around it (a slot's start has only a reach). */
function hitRect(view: RectHitView, atom: CoreAtom, reach: boolean): PixelRect | null {
  const start = atom.type === "first";
  if (start && !reach) return null;
  const box = start ? startBox(view, atom) : advanceBox(view, atom);
  const page = box && view.toPage(box);
  if (!page) return null;
  const s = view.scale;
  const margin = reach ? Math.trunc(HIT_VERTICAL_MARGIN_EM * view.fontPx * s) : 0;
  const side = reach ? Math.trunc(s) : 0;
  const vertical = topLevel(view.model, atom) ? lineBandOf(view, atom) ?? view.band : page;
  return {
    left: Math.trunc(page.left * s) - (reach && start ? Math.trunc(3 * s) : side),
    right: Math.trunc(page.right * s) + side,
    top: Math.trunc(vertical.top * s) - margin,
    bottom: Math.trunc(vertical.bottom * s) + margin,
  };
}

/** Whether an atom's box (`reach` false) or reach holds the point. */
const holds = (view: RectHitView, atom: CoreAtom, x: number, y: number, reach: boolean) => {
  const rect = hitRect(view, atom, reach);
  return !!rect && contains(rect, x, y);
};

/**
 * Where a click on an atom turns from the caret before it to the caret after it: the middle of the atom's own box (its
 * glyph), not of its rectangle — the rectangle starts at the caret before it, which stands right after the item before
 * (an operator's or a script's ink), so it also holds the space between them, and its middle fell inside the glyph's
 * left half: a click on the left part of a letter put the caret after it.
 */
function middleOf(view: RectHitView, atom: CoreAtom, rect: PixelRect): number {
  const own = boxOf(view, atom);
  const page = own && view.toPage(own);
  if (!page || !(page.right > page.left)) return Math.trunc((rect.left + rect.right) / 2);
  return Math.trunc(((page.left + page.right) / 2) * view.scale);
}

/**
 * The atom the caret goes after (a slot's "first": the slot's start) along a
 * slot's atoms, or null when no atom's rectangle holds the point.
 */
function hitSlot(view: RectHitView, atoms: CoreAtom[], x: number, y: number): CoreAtom | null {
  const empty = atoms.length === 2 && isPlaceholder(atoms[1]);
  // an empty slot is its start, whose rectangle is the marker
  const candidates = atoms.filter((_, i) => !(empty && i === 1));
  const holder =
    candidates.find((atom) => holds(view, atom, x, y, false)) ?? candidates.find((atom) => holds(view, atom, x, y, true));
  if (!holder) return null;
  if (holder.type === "first") return holder;
  const inSlots = hitSlots(view, holder, x, y);
  if (inSlots) return inSlots;
  const i = atoms.indexOf(holder);
  return x >= middleOf(view, holder, hitRect(view, holder, true)!) ? holder : (atoms[i - 1] ?? holder);
}

/**
 * The first of an atom's slots, in their order, that holds the point — one of
 * whose items' boxes holds it, else one of whose reaches does (a macro's
 * expansion too: the stop is checked after).
 */
function hitSlots(view: RectHitView, atom: CoreAtom, x: number, y: number): CoreAtom | null {
  const slots = slotOrder(atom).map((key) => slotAtoms({ owner: atom, key }));
  for (const reach of [false, true]) {
    for (const atoms of slots) {
      if (!atoms.some((a) => holds(view, a, x, y, reach))) continue;
      const hit = hitSlot(view, atoms, x, y);
      if (hit) return hit;
    }
  }
  return atom.rows ? hitCell(view, atom, x, y) : null;
}

/** A rectangle's span along one axis. */
interface Span {
  lo: number;
  hi: number;
}

/**
 * An array's cells have boxes of their own beyond their items: the cell's row band across its column band (rows and
 * columns meet halfway between their items; the outer ones reach the array's edges). A point there beside the cell's
 * items is the cell's start or end, whichever side of its items it is — not the place before or after the whole
 * array (2026-11-29: a click right of a short row of a system put the caret after the array, and Backspace there
 * deleted the system).
 */
function hitCell(view: RectHitView, array: CoreAtom, x: number, y: number): CoreAtom | null {
  const s = view.scale;
  const rows = array.rows!;
  const cells: { r: number; c: number; atoms: CoreAtom[]; box: PixelRect | null }[] = [];
  const rowSpan = new Map<number, Span>();
  const colSpan = new Map<number, Span>();
  const widen = (map: Map<number, Span>, k: number, lo: number, hi: number) => {
    const span = map.get(k);
    map.set(k, span ? { lo: Math.min(span.lo, lo), hi: Math.max(span.hi, hi) } : { lo, hi });
  };
  rows.forEach((row, r) =>
    row.forEach((_, c) => {
      const atoms = array.getCell?.(r, c);
      if (!atoms) return;
      let box: PixelRect | null = null;
      for (const a of atoms) {
        const rect = a.type === "first" ? null : hitRect(view, a, false);
        if (!rect) continue;
        box = box
          ? { left: Math.min(box.left, rect.left), right: Math.max(box.right, rect.right), top: Math.min(box.top, rect.top), bottom: Math.max(box.bottom, rect.bottom) }
          : rect;
      }
      const start = atoms[0] && view.geometry.stops[view.model.offsetOf(atoms[0])];
      const startPage = start && view.toPage({ x0: start.x, x1: start.x, y0: start.top, y1: start.bottom });
      if (!box && startPage) box = { left: Math.trunc(startPage.left * s), right: Math.trunc(startPage.left * s), top: Math.trunc(startPage.top * s), bottom: Math.trunc(startPage.bottom * s) };
      if (!box) return;
      cells.push({ r, c, atoms, box });
      widen(rowSpan, r, box.top, box.bottom);
      widen(colSpan, c, box.left, box.right);
    }),
  );
  const own = boxOf(view, array);
  const page = own && view.toPage(own);
  if (!page || !cells.length) return null;
  const edges = { left: Math.trunc(page.left * s), right: Math.trunc(page.right * s), top: Math.trunc(page.top * s), bottom: Math.trunc(page.bottom * s) };
  // the band holding a coordinate: between the halfway lines to the neighbours, the outer bands to the array's edges
  const band = (spans: Map<number, Span>, v: number, lo: number, hi: number): number | null => {
    const keys = [...spans.keys()].sort((a, b) => spans.get(a)!.lo - spans.get(b)!.lo);
    for (let i = 0; i < keys.length; i++) {
      const from = i === 0 ? lo : (spans.get(keys[i - 1])!.hi + spans.get(keys[i])!.lo) / 2;
      const to = i === keys.length - 1 ? hi : (spans.get(keys[i])!.hi + spans.get(keys[i + 1])!.lo) / 2;
      if (v >= from && v < to) return keys[i];
    }
    return null;
  };
  if (x < edges.left || x >= edges.right || y < edges.top || y >= edges.bottom) return null;
  const r = band(rowSpan, y, edges.top, edges.bottom);
  const c = band(colSpan, x, edges.left, edges.right);
  const cell = cells.find((k) => k.r === r && k.c === c);
  if (!cell) return null;
  const items = cell.atoms.filter((a) => a.type !== "first");
  // over an item (above or below it): the item's middle decides; beside them: the cell's start or end
  for (let i = 0; i < items.length; i++) {
    const rect = hitRect(view, items[i], false);
    if (!rect || x < rect.left || x >= rect.right) continue;
    return x >= middleOf(view, items[i], rect) ? items[i] : (i > 0 ? items[i - 1] : cell.atoms[0]);
  }
  return !items.length || x < cell.box!.left ? cell.atoms[0] : items[items.length - 1];
}

/**
 * The caret stop a page point means in a rendered formula (the rule above;
 * null: nothing to stand at, which only a formula without stops gives).
 */
export function rectHitTest(view: RectHitView, clientX: number, clientY: number): number | null {
  const model = view.model;
  const stops = allowedStops(model);
  if (!stops.length) return null;
  const allowed = new Set(stops);
  const s = view.scale;
  const x = Math.trunc(clientX * s);
  const y = Math.trunc(clientY * s);
  const root = model.root;
  const body = root?.branch?.("body") ?? [];
  const hit = hitSlot(view, body, x, y);
  if (!hit) {
    // a formula on several lines: beside its line, that line's start or end
    const bands = lineBands(view);
    if (bands.length) {
      const onLine = stops.filter((offset) => {
        const atom = model.at(offset);
        return atom?.parent === root && atom.type !== "first";
      });
      let best: number | null = null;
      let bestDistance = Infinity;
      for (const offset of onLine) {
        const c = view.geometry.stops[offset];
        const band = c && lineBandOf(view, model.at(offset)!);
        if (!c || !band || y < Math.trunc(band.top * s) || y >= Math.trunc(band.bottom * s)) continue;
        const page = view.toPage({ x0: c.x, x1: c.x, y0: c.top, y1: c.bottom });
        const distance = page ? Math.abs(page.left * s - x) : Infinity;
        if (distance < bestDistance) {
          best = offset;
          bestDistance = distance;
        }
      }
      if (best !== null) return best;
    }
    // beside every atom: the start or the end of the formula
    const start = view.geometry.stops[stops[0]];
    const startPage = start ? view.toPage({ x0: start.x, x1: start.x, y0: start.top, y1: start.bottom }) : null;
    const startX = startPage ? Math.trunc(startPage.left * s) : 0;
    return x < startX ? stops[0] : stops[stops.length - 1];
  }
  // the place after a transparent wrapper is the place after its last item
  const stop = model.offsetOf(wrapperEnd(hit));
  if (allowed.has(stop)) return stop;
  // inside something the caret does not enter (an accent's base, a macro's
  // expansion): before or after the nearest enclosing atom it may stand beside
  for (let atom: CoreAtom | undefined = hit; atom && atom !== root; atom = atom.parent) {
    const after = model.offsetOf(atom);
    const before = atom.leftSibling ? model.offsetOf(atom.leftSibling) : -1;
    const a = allowed.has(after);
    const b = allowed.has(before);
    if (!a && !b) continue;
    if (a && b) {
      const rect = hitRect(view, atom, true);
      if (rect) return x >= middleOf(view, atom, rect) ? after : before;
    }
    return a ? after : before;
  }
  return stops[stops.length - 1];
}
