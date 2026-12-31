import type { ContentChangeType } from '../public/options';

import { LeftRightAtom } from '../atoms/leftright';
import { Atom, isCellBranch } from '../core/atom';
import { _Model } from './model-private';
import { range } from './selection-utils';
import { MathfieldElement } from '../public/mathfield-element';
import type { Branch } from '../core/types';
import type { Range } from '../public/core-types';
import { ArrayAtom } from '../atoms/array';
import {
  visualTexCancelSourceWrapper,
  visualTexIsAccentSourceCommand,
  visualTexReopenEmptiedSourceWrapper,
  visualTexSourceWrapperCaretIsInside,
  visualTexSourceWrapperContent,
  visualTexSyncSourceWrapper,
} from '../editor-mathfield/keyboard-input';
import { PlaceholderAtom } from '../atoms/placeholder';
import { visualTexEditingCore } from '../editor-mathfield/visualtex-hooks';
import {
  visualTexDeleteEmptyEnvironmentRowAt,
  visualTexEmptyEnvironmentRowInfo,
} from './array';

// import {
//     arrayFirstCellByRow,
//     arrayColRow,
//     arrayAdjustRow,
//     arrayIndex,
//     arrayJoinColumns,
//     arrayRemoveRow,
//     arrayColumnCellCount,
//     arrayRemoveColumn,
//     arrayJoinRows,
// } from './model-array';

// function deleteFirstSiblingInArray(model: ModelPrivate): boolean {
//     const contentWasChanging = model.suppressChangeNotifications;
//     model.suppressChangeNotifications = true;
//     const array = model.parent.array;
//     if (arrayFirstCellByRow(array) === model.relation) {
//         // (1) First cell:
//         // delete array, replace it with linearized content
//         const atoms = arrayJoinRows(array);
//         model.path.pop();
//         model.siblings().splice(model.anchorOffset(), 1, ...atoms);
//         model._iter = null;
//         setSelectionOffset(model, model.anchorOffset() - 1, atoms.length);
//     } else {
//         const colRow = arrayColRow(array, model.relation);
//         if (colRow.col === 0) {
//             // (2) First (non-empty) column (but not first row):

//             // Move to the end of the last cell of the previous row
//             const dest = arrayAdjustRow(array, colRow, -1);
//             dest.col = array[dest.row].length - 1;

//             model.path[model.path.length - 1].relation = ('cell' +
//                 arrayIndex(array, dest)) as Relation;
//             const destLength = array[dest.row][dest.col].length;

//             // (2.1) Linearize it and merge it with last cell of previous row
//             // (note that atoms could be empty if there are no non-empty
//             // cells left in the row)
//             const atoms = arrayJoinColumns(array[colRow.row]);
//             array[dest.row][dest.col] = array[dest.row][dest.col].concat(atoms);
//             setSelectionOffset(model, destLength - 1, atoms.length);

//             // (2.2) Remove row
//             arrayRemoveRow(array, colRow.row);
//         } else {
//             // (3) Non-first column
//             // (3.1) If column is empty, remove it
//             if (arrayColumnCellCount(array, colRow.col) === 0) {
//                 arrayRemoveColumn(array, colRow.col);
//                 colRow.col -= 1;
//                 model.path[model.path.length - 1].relation = ('cell' +
//                     arrayIndex(array, colRow)) as Relation;
//                 const destCell = array[colRow.row][colRow.col];
//                 setSelectionOffset(model, destCell.length - 1, 0);
//             }
//             // (3.2) merge cell with cell in previous column
//         }
//     }

//     // Dispatch notifications
//     model.suppressChangeNotifications = contentWasChanging;
//     selectionDidChange(model);
//     contentDidChange(model);
//     return true;
// }

/**
 * Handle special cases when deleting an atom with a collapsed selection as
 * per the list below:
 * - deleting an empty numerator: demote fraction
 * - forward-deleting a square root: demote it
 * - delete last atom inside a square root: delete the square root
 * - delete last atom in a subsup: delete the subsup
 * - etc...
 *
 * See `deleteRange()` for when the selection is not collapsed.
 *
 * Note that `onDelete` may be called twice: once on the atom being deleted
 * directly (in this case `branch` is `undefined`) and a second time
 * on the parent if the atom was the first/last (in which case `branch` indicate
 * which branch the atom was in).
 *
 *
 * @param branch: if deleting inside an atom, the branch being deleted
 * (always the last atom of the branch). If `undefined`, the atom
 * itself is about to be deleted.
 *
 * @return `true` if handled
 */
function onDelete(
  model: _Model,
  direction: 'forward' | 'backward',
  atom: Atom,
  branch?: Branch
): boolean {
  const parent = atom.parent;

  //
  //  multiline environment
  // (`\displaylines`, `multline`, `split`, `gather`, etc...)
  //

  if (isCellBranch(branch) && atom instanceof ArrayAtom && atom.isMultiline) {
    // The branch indicates the cell we're in. This is a simple delete/backspace.
    if (deleteRow(model, atom, branch[0], direction)) return true;
  }

  // VisualTeX: right after (before) an array — a matrix, cases, a system — Backspace (Delete) goes into it, to the end
  // of its last cell (the start of its first), as it does for a fraction or a root: the array is not deleted whole by
  // one key (2026-11-29: Backspace after a system of equations deleted the system)
  if (!branch && atom instanceof ArrayAtom && parent) {
    const cells = atom.cells.filter((cell) => cell.some((a) => a.type !== 'first'));
    if (cells.length === 0) return false;
    if (direction === 'backward') {
      const items = cells[cells.length - 1].filter((a) => a.type !== 'first');
      model.position = model.offsetOf(visualTexThroughWrappers(items[items.length - 1], 'backward')!);
    } else model.position = model.offsetOf(atom.rows.flat().find((cell) => cell)![0]);
    return true;
  }

  //
  // 'leftright': \left\right
  //
  if (parent && atom instanceof LeftRightAtom) {
    const atStart =
      (!branch && direction === 'forward') ||
      (branch === 'body' && direction === 'backward');
    let pos = atStart
      ? model.offsetOf(atom.firstChild)
      : model.offsetOf(atom.lastChild);

    if (atStart) {
      if (atom.rightDelim !== '?' && atom.rightDelim !== '.') {
        atom.leftDelim = '.';
        atom.isDirty = true;
      } else {
        // Hoist body
        parent.addChildrenAfter(atom.removeBranch('body'), atom);
        parent.removeChild(atom);
        // decrement position
        pos--;
      }
    } else {
      if (atom.leftDelim !== '?' && atom.leftDelim !== '.') {
        atom.rightDelim = '.';
        atom.isDirty = true;
      } else {
        // Hoist body
        parent.addChildrenAfter(atom.removeBranch('body'), atom);
        parent.removeChild(atom);
        // decrement position
        pos--;
      }
    }

    model.position = pos;
    return true;
  }

  //
  // 'surd': square root
  //
  if (parent && atom.type === 'surd') {
    if (
      (direction === 'forward' && !branch) ||
      (direction === 'backward' && branch === 'body')
    ) {
      // Before fwd or body 1st bwd: Demote body
      const pos = atom.leftSibling;
      if (atom.hasChildren)
        parent.addChildrenAfter(atom.removeBranch('body'), atom);

      parent.removeChild(atom);
      model.position = model.offsetOf(pos);
    } else if (direction === 'forward' && branch === 'body') {
      // Body last fwd: move to after
      model.position = model.offsetOf(atom);
    } else if (!branch && direction === 'backward') {
      // After bwd: move to last of body
      if (atom.hasChildren) model.position = model.offsetOf(atom.lastChild);
      else {
        model.position = Math.max(0, model.offsetOf(atom) - 1);
        parent.removeChild(atom);
      }
    } else if (branch === 'above') {
      if (atom.hasEmptyBranch('above')) atom.removeBranch('above');

      if (direction === 'backward') {
        // Above 1st
        model.position = model.offsetOf(atom.leftSibling);
      } else {
        // Above last
        model.position = model.offsetOf(atom.body![0]);
      }
    }

    return true;
  }

  //
  // 'box': \boxed, \fbox 'enclose': \cancel
  //
  if (parent && (atom.type === 'box' || atom.type === 'enclose')) {
    const pos =
      (branch && direction === 'backward') ||
      (!branch && direction === 'forward')
        ? atom.leftSibling
        : atom.lastChild;
    parent.addChildrenAfter(atom.removeBranch('body'), atom);
    parent.removeChild(atom);
    model.position = model.offsetOf(pos);
    return true;
  }

  //
  // 'genfrac': \frac, \choose, etc...
  //

  if (atom.type === 'genfrac' || atom.type === 'overunder') {
    if (!branch) {
      // After or before atom
      if (atom.type === 'overunder' && atom.hasEmptyBranch('body'))
        return false;
      if (
        atom.type === 'genfrac' &&
        atom.hasEmptyBranch('below') &&
        atom.hasEmptyBranch('above')
      )
        return false;
      model.position = model.offsetOf(
        direction === 'forward' ? atom.firstChild : atom.lastChild
      );
      return true;
    }

    const firstBranch =
      MathfieldElement.fractionNavigationOrder === 'numerator-denominator'
        ? 'above'
        : 'below';
    const secondBranch = firstBranch === 'above' ? 'below' : 'above';

    if (
      parent &&
      ((direction === 'forward' && branch === firstBranch) ||
        (direction === 'backward' && branch === secondBranch))
    ) {
      // Above last or below first: hoist
      const first = atom.removeBranch(firstBranch);
      const second = atom.removeBranch(secondBranch);

      parent.addChildrenAfter([...first, ...second], atom);
      parent.removeChild(atom);
      model.position = model.offsetOf(
        first.length > 0 ? first[first.length - 1] : second[0]
      );
      return true;
    }

    if (direction === 'backward')
      model.position = model.offsetOf(atom.leftSibling);
    else model.position = model.offsetOf(atom);

    return true;
  }

  if (
    atom.type === 'extensible-symbol' ||
    atom.type === 'subsup' ||
    atom.type === 'operator'
  ) {
    //
    // Extensible operator: \sum, \int, etc...
    // Regular operator: \lim, \sin, etc...
    // Superscript/subscript carrier
    //
    if (!branch && direction === 'forward') return false;
    if (!branch) {
      if (atom.subscript || atom.superscript) {
        // Lower branch first (VISUALTEX_NAVIGATION_BRANCHES).
        const pos: Atom | undefined =
          direction === 'forward'
            ? (atom.subscript?.[0] ?? atom.superscript?.[0])
            : (atom.superscript?.[0].lastSibling ??
              atom.subscript?.[0].lastSibling);
        if (pos) model.position = model.offsetOf(pos);
        return true;
      }

      return false;
    }

    if (direction === 'backward' && visualTexOwnsScriptStructure(atom) && (branch === 'subscript' || branch === 'superscript' && !atom.subscript)) {
      // Backspace at the start of the operator's first limit must not leave
      // the structure: a blank operator is removed, a filled one is selected.
      if (visualTexScriptStructureIsBlank(atom)) return visualTexRemoveScriptStructure(model, atom);
      model.setSelection(model.offsetOf(atom.leftSibling), model.offsetOf(atom));
      return true;
    }

    if (!atom.hasChildren && atom.type === 'subsup') {
      // We've removed the last branch of a subsup
      const pos =
        direction === 'forward'
          ? model.offsetOf(atom)
          : Math.max(0, model.offsetOf(atom) - 1);
      atom.parent!.removeChild(atom);
      model.position = pos;
      return true;
    }

    // Check if branch is empty and handle removal before navigation
    if (branch && atom.hasEmptyBranch(branch)) {
      atom.removeBranch(branch);
      if (atom.type === 'subsup' && !atom.subscript && !atom.superscript) {
        // We've removed the last branch of a subsup
        const pos =
          direction === 'forward'
            ? model.offsetOf(atom)
            : Math.max(0, model.offsetOf(atom) - 1);
        atom.parent!.removeChild(atom);
        model.position = pos;
        return true;
      }
      // VisualTeX editing core: an operator left without limits keeps the
      // caret right after it (it used to land before the operator).
      if (atom.type !== 'subsup' && !atom.subscript && !atom.superscript) {
        model.position = model.offsetOf(atom);
        return true;
      }
      // Branch was removed, navigate out
      if (branch === 'subscript' && direction === 'backward')
        model.position = model.offsetOf(atom.firstChild) - 1;
      else if (branch === 'superscript' && direction === 'backward') {
        if (atom.subscript)
          model.position = model.offsetOf(atom.subscript[0].lastSibling);
        else model.position = model.offsetOf(atom.firstChild) - 1;
      } else model.position = model.offsetOf(atom);

      return true;
    }

    // Branch is not empty, handle navigation within branches
    if (branch === 'subscript') {
      if (direction === 'backward') {
        const pos = model.offsetOf(atom.firstChild) - 1;
        console.assert(pos >= 0);
        model.position = pos;
      } else if (atom.superscript)
        model.position = model.offsetOf(atom.superscript[0]);
      else model.position = model.offsetOf(atom);
    } else if (branch === 'superscript') {
      if (direction === 'backward' && atom.subscript) {
        // Subscript first: move to its end
        model.position = model.offsetOf(atom.subscript[0].lastSibling);
      } else if (direction === 'backward') {
        // Subscript first: move to before
        model.position = model.offsetOf(atom.firstChild) - 1;
      } else {
        // Subscript last: move after
        model.position = model.offsetOf(atom);
      }
    }

    return true;
  }

  // VisualTeX: deleting the content of a numerator or denominator leaves its
  // empty slot
  if (parent?.type === 'genfrac' && !branch && atom.type !== 'first' && atom.type !== 'placeholder' && atom.type !== 'prompt') {
    const targetBranch = atom.parentBranch;
    const previous = atom.leftSibling;
    parent.removeChild(atom);
    model.position = model.offsetOf(previous);
    visualTexRestoreStructuralPlaceholder(model, parent, targetBranch);
    model.announce('delete', undefined, [atom]);
    return true;
  }

  if (parent?.type === 'genfrac' && !branch && atom.type !== 'first') {
    let pos = model.offsetOf(atom.leftSibling);
    parent.removeChild(atom);
    if (parent.hasEmptyBranch('above') && parent.hasEmptyBranch('below')) {
      // The last numerator or denominator of a fraction has been deleted:
      // delete the fraction
      pos = model.offsetOf(parent.leftSibling);
      parent.parent!.removeChild(parent);
      model.announce('delete', undefined, [parent]);
      model.position = pos;
      return true;
    }
    model.announce('delete', undefined, [atom]);
    model.position = pos;
    return true;
  }

  // In the sup or sub of, e.g. \ln.
  // removing any sub or sup should remove the parent
  if (
    direction === 'backward' &&
    (parent?.command === '\\ln' || parent?.command === '\\log') &&
    atom.parentBranch !== 'body'
  ) {
    const pos = model.offsetOf(parent.leftSibling);
    parent.parent!.removeChild(parent);
    model.announce('delete', undefined, [parent]);
    model.position = pos;
    return true;
  }

  return false;
}

export function visualTexOwnsScriptStructure(atom: Atom | undefined): boolean {
  if (!atom?.parent) return false;
  if (atom.type === "extensible-symbol") return true;
  return atom.type === "operator" && atom.subsupPlacement !== "adjacent";
}
export function visualTexScriptBranchIsBlank(atom: Atom, branch: Branch): boolean {
  const atoms = atom.branch(branch);
  // A template relation such as the "=" in \sum_{\placeholder{}=\placeholder{}}
  // is not user content.
  return !atoms || atoms.every((child) => child.type === "first" || child.type === "placeholder" || child.type === "mrel" && child.value === "=");
}
export function visualTexScriptStructureIsBlank(atom: Atom): boolean {
  return visualTexScriptBranchIsBlank(atom, "subscript") && visualTexScriptBranchIsBlank(atom, "superscript");
}
export function visualTexRemoveScriptStructure(model: _Model, atom: Atom): boolean {
  const parent = atom.parent;
  const branch = atom.parentBranch;
  const previous = atom.leftSibling;
  const body = atom.rightSibling;
  parent!.removeChild(atom);
  if (body?.type === "placeholder") parent!.removeChild(body);
  model.position = model.offsetOf(previous);
  model.announce("delete", void 0, [atom]);
  visualTexRestoreStructuralPlaceholder(model, parent, branch);
  return true;
}
// The big operator (\sum, \int, \lim...) Backspace removes at once: one that
// is selected as a whole, or a blank one whose limit holds the caret or a
// selected limit placeholder.
export function visualTexScriptStructureToRemove(model: _Model): Atom | null | undefined {
  const [start, end] = range(model.selection);
  const selected = model.at(end);
  if (end !== start && visualTexOwnsScriptStructure(selected) && model.offsetOf(selected.leftSibling) === start) return selected;
  if (end !== start && !(end === start + 1 && selected?.type === "placeholder")) return null;
  const node = model.at(end);
  const owner = node?.parent;
  if (node?.parentBranch !== "subscript" && node?.parentBranch !== "superscript") return null;
  if (!visualTexOwnsScriptStructure(owner) || !visualTexScriptStructureIsBlank(owner!)) return null;
  return owner;
}
// A filled big operator whose first slot of a limit holds the selected
// placeholder, e.g. \prod_{\placeholder{}=1}^{\infty}: Backspace selects the
// whole operator instead of deleting the placeholder and leaving "_{=1}".
export function visualTexScriptStructureToSelect(model: _Model): Atom | null | undefined {
  const [start, end] = range(model.selection);
  const node = model.at(end);
  if (end !== start + 1 || node?.type !== "placeholder" || node.leftSibling?.type !== "first") return null;
  if (node.parentBranch !== "subscript" && node.parentBranch !== "superscript") return null;
  return visualTexOwnsScriptStructure(node.parent) ? node.parent : null;
}
// Selected-range half of the check above. The collapsed half runs inside the
// regular backward-delete transaction so its source-wrapper refresh applies.
export function visualTexDeleteSelectedScriptStructure(model: _Model): boolean {
  const structure = visualTexScriptStructureToRemove(model);
  const filled = structure ? null : visualTexScriptStructureToSelect(model);
  if (filled) {
    model.setSelection(model.offsetOf(filled.leftSibling), model.offsetOf(filled));
    return true;
  }
  if (!structure) return false;
  model.deferNotifications(
    { content: true, selection: true, type: "deleteContentBackward" },
    () => visualTexRemoveScriptStructure(model, structure),
  );
  if (model.mathfield.visualTexSourceWrapper) visualTexSyncSourceWrapper(model.mathfield);
  return true;
}
export function visualTexShouldRetainStructuralPlaceholder(parent: Atom | undefined, branch: Branch | undefined): boolean {
  if (!parent || branch == null || parent.type === "root") return false;
  if (Array.isArray(branch)) return parent.type === "array";
  if (branch === "superscript" || branch === "subscript") return true;
  if (branch === "body")
    return parent.type === "surd" || parent.type === "accent" || parent.type === "box" || parent.type === "enclose" || parent.type === "leftright" || parent.type === "overunder" || parent.type === "macro-argument" ||
      // the accents typed as a source shell, whatever atom draws them (\overline is a plain atom with a body)
      (parent.command !== undefined && visualTexIsAccentSourceCommand(parent.command));
  if (branch === "above" || branch === "below")
    return parent.type === "genfrac" || parent.type === "overunder" || parent.type === "surd";
  return false;
}
export function visualTexSameStructuralBranch(left: Branch | undefined, right: Branch | undefined): boolean {
  if (Array.isArray(left) || Array.isArray(right))
    return Array.isArray(left) && Array.isArray(right) && left[0] === right[0] && left[1] === right[1];
  return left === right;
}
/** VisualTeX: the branch an inserted structure fills, and the atom it follows there */
export type VisualTexStructuralSlot = {
  parent: Atom;
  branch: Branch;
  after: Atom | undefined;
};
export function visualTexFreshStructuralSlot(atom: Atom | undefined): VisualTexStructuralSlot | null {
  if (!atom?.parent || atom.parentBranch == null) return null;
  return { parent: atom.parent, branch: atom.parentBranch, after: atom.leftSibling };
}
export function visualTexLiveStructuralSlot(atom: Atom | undefined): VisualTexStructuralSlot | null {
  const slot = atom?.visualTexStructuralSlot;
  if (!slot?.parent || slot.parent !== atom!.parent || !visualTexSameStructuralBranch(slot.branch, atom!.parentBranch)) return null;
  return slot;
}
export function visualTexStructuralSlotForAtoms(
  atoms: readonly Atom[] | null | undefined
): VisualTexStructuralSlot | null {
  for (const atom of atoms || []) {
    const slot = visualTexLiveStructuralSlot(atom);
    if (slot) return slot;
  }
  return null;
}
export function visualTexStructuralSlotStillOccupied(
  parent: Atom | undefined,
  branch: Branch | undefined,
  slot: VisualTexStructuralSlot | null
): boolean {
  const siblings = parent?.branch(branch!);
  return Boolean(siblings?.some((atom) => atom.type !== "first" && visualTexLiveStructuralSlot(atom) === slot));
}
export function visualTexRestoreStructuralPlaceholder(
  model: _Model,
  parent: Atom | undefined,
  branch: Branch | undefined,
  after?: Atom,
  force = false,
  slot: VisualTexStructuralSlot | null = null
): boolean {
  if (!force && !visualTexShouldRetainStructuralPlaceholder(parent, branch)) return false;
  if (!force && !parent!.hasEmptyBranch(branch!)) return false;
  const placeholder = new PlaceholderAtom();
  if (slot) placeholder.visualTexStructuralSlot = slot;
  if (after && after.parent === parent) parent!.addChildrenAfter([placeholder], after);
  else parent!.addChild(placeholder, branch!);
  visualTexEditingCore.goToStop(model, model.offsetOf(placeholder));
  return true;
}

/**
 * VisualTeX: a typed accent's own structure (\hat{a}, \overline{x}: an accent command of the source-first list with a
 * body), without scripts, whose body has content.
 */
function visualTexFilledAccent(atom: Atom | undefined | null): boolean {
  if (!atom?.command || !visualTexIsAccentSourceCommand(atom.command)) return false;
  if (!atom.hasEmptyBranch('superscript') || !atom.hasEmptyBranch('subscript')) return false;
  const body = atom.branch('body');
  return Boolean(body?.some((item) => item.type !== 'first' && item.type !== 'placeholder'));
}

/**
 * VisualTeX: Backspace right after a typed accent (Delete right before it) takes back its content's last (first)
 * item, as typing it did; emptied, the accent becomes its source shell again (visualTexReopenEmptiedSourceWrapper).
 */
function visualTexTakeBackAccentContent(model: _Model, accent: Atom, direction: 'backward' | 'forward'): void {
  const items = accent.branch('body')!.filter((item) => item.type !== 'first');
  const item = direction === 'backward' ? items[items.length - 1] : items[0];
  accent.removeChild(item);
  model.announce('delete', undefined, [item]);
  // emptied: the caret into its body, where the shell opens; else it stays beside the accent
  model.position = items.length === 1 ? model.offsetOf(accent.branch('body')![0]) : direction === 'backward' ? model.offsetOf(accent) : model.offsetOf(accent.leftSibling!);
}

/** VisualTeX: an empty source shell (\hat{} with the caret between its braces) goes whole, by Backspace or Delete. */
function visualTexDeleteEmptySourceShell(model: _Model): boolean {
  const state = model.mathfield.visualTexSourceWrapper;
  if (!state || !model.selectionIsCollapsed || !visualTexSourceWrapperCaretIsInside(model.mathfield, state)) return false;
  if (visualTexSourceWrapperContent(state) !== '') return false;
  visualTexCancelSourceWrapper(model.mathfield);
  model.mathfield.snapshot('delete-source-wrapper');
  return true;
}

/**
 * Delete the item at the current position
 */
// VisualTeX: transparent wrappers (bare groups, style switches: visualtex-core structures.ts isTransparentWrapper) are
// not deleted whole: Backspace and Delete take the item at their edge, and an emptied wrapper goes with it.
export const visualTexIsWrapper = (atom: Atom | null | undefined): atom is Atom =>
  !!atom && !!visualTexEditingCore?.isTransparentWrapper(atom);

/** The item a key deletes in place of a wrapper: the last (backward) or first (forward) item inside it. */
function visualTexThroughWrappers(atom: Atom | null | undefined, direction: 'backward' | 'forward'): Atom | null | undefined {
  let at = atom;
  while (visualTexIsWrapper(at)) {
    const items = (at.body ?? []).filter((a) => a.type !== 'first');
    if (items.length === 0) break;
    at = direction === 'backward' ? items[items.length - 1] : items[0];
  }
  return at;
}

/** At the end of wrappers: the outermost wrapper whose end this atom is (the atom itself when it ends none). */
function visualTexWrapperEnd(atom: Atom): Atom {
  let at = atom;
  while (at.isLastSibling && visualTexIsWrapper(at.parent)) at = at.parent!;
  return at;
}

/** Wrappers emptied by a deletion go too; the slot they were in (null: none went). */
function visualTexDropEmptiedWrappers(
  model: _Model,
  parent: Atom,
): { parent: Atom; branch: Branch | undefined } | null {
  let dropped: { parent: Atom; branch: Branch | undefined } | null = null;
  let at = parent;
  while (visualTexIsWrapper(at) && at.parent && !(at.body ?? []).some((a) => a.type !== 'first')) {
    const outer = at.parent;
    const branch = at.parentBranch;
    const left = at.leftSibling;
    outer.removeChild(at);
    model.position = model.offsetOf(left);
    dropped = { parent: outer, branch };
    at = outer;
  }
  return dropped;
}

export function deleteBackward(model: _Model): boolean {
  if (!model.mathfield.isSelectionEditable) return false;
  if (visualTexDeleteEmptySourceShell(model)) return true;

  if (!model.contentWillChange({ inputType: 'deleteContentBackward' }))
    return false;

  // VisualTeX: an empty row of an environment goes as a whole
  const visualTexEmptyRow = visualTexEmptyEnvironmentRowInfo(model);
  if (visualTexEmptyRow) {
    return model.deferNotifications(
      { content: true, selection: true, type: 'deleteContentBackward' },
      () => visualTexDeleteEmptyEnvironmentRowAt(
        model,
        visualTexEmptyRow.array,
        visualTexEmptyRow.row,
        visualTexEmptyRow.column,
        'backward',
      ),
    );
  }

  if (!model.selectionIsCollapsed)
    return visualTexDeleteSelectedScriptStructure(model) || deleteRange(model, range(model.selection), 'deleteContentBackward');

  const visualTexDeleteResult = model.deferNotifications(
    { content: true, selection: true, type: 'deleteContentBackward' },
    () => {
      const visualTexStructure = visualTexScriptStructureToRemove(model);
      if (visualTexStructure) {
        visualTexRemoveScriptStructure(model, visualTexStructure);
        return;
      }
      let target: Atom | null = visualTexThroughWrappers(model.at(model.position), 'backward') ?? null;

      if (target && visualTexFilledAccent(target)) {
        visualTexTakeBackAccentContent(model, target, 'backward');
        return;
      }

      if (target && onDelete(model, 'backward', target)) return;

      if (target?.isFirstSibling) {
        if (onDelete(model, 'backward', target.parent!, target.parentBranch))
          return;

        target = null;
      }

      // At the first position: nothing to delete...
      if (!target) {
        model.announce('plonk');
        return;
      }

      let targetParent = target.parent!;
      let targetBranch = target.parentBranch;
      const targetLeftSibling = target.leftSibling;
      const targetSlot = visualTexLiveStructuralSlot(target);
      model.position = model.offsetOf(targetLeftSibling);
      targetParent.removeChild(target);
      model.announce('delete', undefined, [target]);
      const visualTexOuter = visualTexDropEmptiedWrappers(model, targetParent);
      if (visualTexOuter) ({ parent: targetParent, branch: targetBranch } = visualTexOuter);

      // If deleting the last LaTeX atom leaves an empty LaTeX group, remove it
      // so the caret is not trapped in command mode.
      // VisualTeX: a slot emptied by the deletion shows its empty-slot marker.
      if (
        targetParent.type === 'latexgroup' &&
        targetParent.hasEmptyBranch('body')
      ) {
        const structuralParent = targetParent.parent;
        const structuralBranch = targetParent.parentBranch;
        const pos = model.offsetOf(targetParent.leftSibling);
        targetParent.parent?.removeChild(targetParent);
        model.position = Math.max(0, pos);
        if (target.type !== 'placeholder' && target.type !== 'prompt')
          visualTexRestoreStructuralPlaceholder(model, structuralParent, structuralBranch);
      } else if (target.type !== 'placeholder' && target.type !== 'prompt' && targetSlot) {
        if (!visualTexStructuralSlotStillOccupied(targetParent, targetBranch, targetSlot))
          visualTexRestoreStructuralPlaceholder(model, targetParent, targetBranch, targetLeftSibling, true, targetSlot);
      } else if (target.type !== 'placeholder' && target.type !== 'prompt') {
        visualTexRestoreStructuralPlaceholder(model, targetParent, targetBranch);
      }

      // If the field is now empty, flush the inline shortcut buffer
      // to prevent stale shortcuts from being triggered (issue #2733)
      if (model.root.hasEmptyBranch('body'))
        model.mathfield.flushInlineShortcutBuffer();
    }
  );
  if (model.mathfield.visualTexSourceWrapper) visualTexSyncSourceWrapper(model.mathfield);
  // a typed accent emptied by the deletion goes back to its source shell (\hat{})
  if (visualTexDeleteResult) visualTexReopenEmptiedSourceWrapper(model);
  return visualTexDeleteResult;
}

/**
 * Delete the item forward of the current position, update the position and
 * send notifications
 */
export function deleteForward(model: _Model): boolean {
  if (!model.mathfield.isSelectionEditable) return false;
  if (visualTexDeleteEmptySourceShell(model)) return true;

  if (!model.contentWillChange({ inputType: 'deleteContentForward' }))
    return false;
  // VisualTeX: an empty row of an environment goes as a whole
  const visualTexEmptyRow = visualTexEmptyEnvironmentRowInfo(model);
  if (visualTexEmptyRow) {
    return model.deferNotifications(
      { content: true, selection: true, type: 'deleteContentForward' },
      () => visualTexDeleteEmptyEnvironmentRowAt(
        model,
        visualTexEmptyRow.array,
        visualTexEmptyRow.row,
        visualTexEmptyRow.column,
        'forward',
      ),
    );
  }
  if (!model.selectionIsCollapsed)
    return deleteRange(model, range(model.selection), 'deleteContentForward');

  const visualTexDeleteResult = model.deferNotifications(
    { content: true, selection: true, type: 'deleteContentForward' },
    () => {
      // (at the end of wrappers, the item after the outermost; a wrapper ahead, its first item)
      const visualTexEnd = visualTexWrapperEnd(model.at(model.position));
      let target: Atom | undefined = visualTexThroughWrappers(visualTexEnd.rightSibling, 'forward') ?? undefined;

      if (target && visualTexFilledAccent(target)) {
        visualTexTakeBackAccentContent(model, target, 'forward');
        return;
      }

      if (target && onDelete(model, 'forward', target)) return;

      if (!target) {
        target = visualTexEnd;
        if (
          target.isLastSibling &&
          onDelete(model, 'forward', target.parent!, target.parentBranch)
        )
          return;

        target = undefined;
      } else if (
        visualTexEnd === model.at(model.position) &&
        model.at(model.position).isLastSibling &&
        onDelete(model, 'forward', target.parent!, target.parentBranch)
      )
        return;

      if (model.position === model.lastOffset || !target) {
        model.announce('plonk');
        return;
      }

      let targetParent = target.parent!;
      let targetBranch = target.parentBranch;
      const targetLeftSibling = target.leftSibling;
      const targetSlot = visualTexLiveStructuralSlot(target);
      const visualTexPosition = model.position;
      targetParent.removeChild(target);
      const visualTexOuter = visualTexDropEmptiedWrappers(model, targetParent);
      if (visualTexOuter) {
        ({ parent: targetParent, branch: targetBranch } = visualTexOuter);
        model.position = Math.min(visualTexPosition, model.lastOffset);
      }
      let sibling = model.at(model.position)?.rightSibling;
      while (sibling?.type === 'subsup') {
        sibling.parent!.removeChild(sibling);
        sibling = model.at(model.position)?.rightSibling;
      }

      model.announce('delete', undefined, [target]);

      // Same cleanup as backward delete: don't keep an empty LaTeX group.
      if (
        targetParent.type === 'latexgroup' &&
        targetParent.hasEmptyBranch('body')
      ) {
        const structuralParent = targetParent.parent;
        const structuralBranch = targetParent.parentBranch;
        const pos = model.offsetOf(targetParent.leftSibling);
        targetParent.parent?.removeChild(targetParent);
        model.position = Math.max(0, pos);
        if (target.type !== 'placeholder' && target.type !== 'prompt')
          visualTexRestoreStructuralPlaceholder(model, structuralParent, structuralBranch);
      } else if (target.type !== 'placeholder' && target.type !== 'prompt' && targetSlot) {
        if (!visualTexStructuralSlotStillOccupied(targetParent, targetBranch, targetSlot))
          visualTexRestoreStructuralPlaceholder(model, targetParent, targetBranch, targetLeftSibling, true, targetSlot);
      } else if (target.type !== 'placeholder' && target.type !== 'prompt') {
        visualTexRestoreStructuralPlaceholder(model, targetParent, targetBranch);
      }

      // If the field is now empty, flush the inline shortcut buffer
      // to prevent stale shortcuts from being triggered (issue #2733)
      if (model.root.hasEmptyBranch('body'))
        model.mathfield.flushInlineShortcutBuffer();
    }
  );
  if (model.mathfield.visualTexSourceWrapper) visualTexSyncSourceWrapper(model.mathfield);
  // a typed accent emptied by the deletion goes back to its source shell (\hat{})
  if (visualTexDeleteResult) visualTexReopenEmptiedSourceWrapper(model);
  return visualTexDeleteResult;
}

/**
 * Delete the specified range, as a result of a user action: this will
 * account for special cases such as deleting empty denominator, and will
 * provide appropriate feedback to screen readers.
 *
 * Use model.deleteAtoms() for operations that are not a result of
 * user action.
 */

export function deleteRange(
  model: _Model,
  range: Range,
  type: ContentChangeType
): boolean {
  const deleted = deleteRangeOnce(model, range, type);
  // a typed accent emptied by the deletion (its content selected and deleted or cut) goes back to its source shell
  if (deleted && type.startsWith('delete')) visualTexReopenEmptiedSourceWrapper(model);
  return deleted;
}

function deleteRangeOnce(
  model: _Model,
  range: Range,
  type: ContentChangeType
): boolean {
  const result = model.getAtoms(range);
  // VisualTeX: deleting all the content of a structure's slot leaves its
  // empty slot (where the content was inserted into one, that slot)
  const branchParent = result[0]?.parent;
  const selectedBranch = result[0]?.parentBranch;
  const visualTexStructuralSlot = visualTexStructuralSlotForAtoms(result);
  const visualTexDeletesRealContent = result.some(
    (atom) => atom.type !== 'first' && atom.type !== 'placeholder' && atom.type !== 'prompt'
  );
  if (type.startsWith('delete') && visualTexDeletesRealContent && visualTexStructuralSlot?.parent) {
    return model.deferNotifications({ content: true, selection: true, type }, () => {
      model.deleteAtoms(range);
      if (!visualTexStructuralSlotStillOccupied(
        visualTexStructuralSlot.parent,
        visualTexStructuralSlot.branch,
        visualTexStructuralSlot
      )) {
        visualTexRestoreStructuralPlaceholder(
          model,
          visualTexStructuralSlot.parent,
          visualTexStructuralSlot.branch,
          visualTexStructuralSlot.after,
          true,
          visualTexStructuralSlot
        );
      }
    });
  }
  if (
    type.startsWith('delete') &&
    visualTexDeletesRealContent &&
    visualTexShouldRetainStructuralPlaceholder(branchParent, selectedBranch) &&
    result.every((atom) => atom.parent === branchParent && atom.parentBranch === selectedBranch) &&
    branchParent!.branch(selectedBranch!)!.every((atom) => atom.type === 'first' || result.includes(atom))
  ) {
    return model.deferNotifications({ content: true, selection: true, type }, () => {
      model.deleteAtoms(range);
      visualTexRestoreStructuralPlaceholder(model, branchParent, selectedBranch);
    });
  }
  if (result.length > 0 && result[0].parent) {
    //
    //  multiline environment (`\\displaylines`, `multline`, `split`, `gather`, etc...)
    //
    let parent: Atom | undefined = result[0];
    while (parent && !(parent instanceof ArrayAtom)) parent = parent.parent;

    let endArray: Atom | undefined = result[result.length - 1];
    while (endArray && !(endArray instanceof ArrayAtom))
      endArray = endArray.parent;
    if (parent && parent instanceof ArrayAtom) {
      const parentArray = parent;
      if (parentArray && endArray === parentArray && parentArray.isMultiline) {
        // Calculate how many rows the selection spans
        const [startOffset, endOffset] = [
          Math.min(model.position, model.anchor),
          Math.max(model.position, model.anchor),
        ];
        const [startRow, startColumn] = model.at(startOffset).parentBranch! as [
          number,
          number,
        ];
        const [endRow, endColumn] = model.at(endOffset).parentBranch! as [
          number,
          number,
        ];
        const rowSpan = endRow - startRow + 1;

        if (rowSpan >= 2) {
          return model.deferNotifications(
            { content: true, selection: true, type },
            () => {
              // Check if cells exist
              const startCell = parentArray.getCell(startRow, startColumn);
              const endCell = parentArray.getCell(endRow, endColumn);
              if (!startCell || !endCell) return;

              // Delete the atoms in the selection
              model.extractAtoms([startOffset, endOffset]);

              // Get what remains in each cell after extraction
              const remainingStart = parentArray.getCell(startRow, startColumn);

              // Remove middle rows (if any) - iterate backwards to maintain indices
              for (let i = endRow - 1; i > startRow; i--)
                parentArray.removeRow(i);

              // If start and end were on different rows, merge them
              if (startRow !== endRow) {
                // After removing middle rows, the end row is now at startRow + 1
                const nowRemainingEnd = parentArray.getCell(
                  startRow + 1,
                  startColumn
                );

                if (remainingStart && nowRemainingEnd) {
                  // Merge: content from start row + content from end row
                  const mergedContent = [
                    ...remainingStart.filter((x) => x.type !== 'first'),
                    ...nowRemainingEnd.filter((x) => x.type !== 'first'),
                  ];

                  // Update the start row with merged content
                  parentArray.setCell(startRow, startColumn, mergedContent);

                  // Remove the end row
                  parentArray.removeRow(startRow + 1);
                }
              }

              // Position cursor at the merge point
              const mergedCell = parentArray.getCell(startRow, startColumn);
              if (mergedCell) {
                // Position should be right after what was in the start row originally
                const targetIndex = remainingStart
                  ? remainingStart.filter((x) => x.type !== 'first').length
                  : 0;
                model.position = model.offsetOf(
                  mergedCell[targetIndex] ?? mergedCell[0]
                );
              } else model.position = startOffset;

              parentArray.isDirty = true;
            }
          );
        }
      }
    }
    //
    // Regular case (not multiline)
    //
    let firstChild = result[0].parent!.firstChild;
    if (firstChild.type === 'first') firstChild = firstChild.rightSibling;
    const lastChild = result[result.length - 1].parent!.lastChild;

    let firstSelected = result[0];
    if (firstSelected.type === 'first')
      firstSelected = firstSelected.rightSibling;
    const lastSelected = result[result.length - 1];

    // If we're deleting all the children, also delete the parent
    // (for example for surd/\\sqrt)
    if (firstSelected === firstChild && lastSelected === lastChild) {
      const parent = result[0].parent!;
      // a macro argument's content is deleted, never the argument itself
      if (
        parent.parent &&
        parent.type !== 'prompt' &&
        parent.type !== 'macro-argument'
      )
        range = [model.offsetOf(parent.leftSibling), model.offsetOf(parent)];
    }

    // If we have a placeholder denominator selected,
    // hoist the denominator
    if (
      result.length === 1 &&
      result[0].type === 'placeholder' &&
      result[0].parent.type === 'genfrac'
    ) {
      const genfrac = result[0].parent!;
      const branch = result[0].parentBranch === 'below' ? 'above' : 'below';
      const pos = model.offsetOf(genfrac.leftSibling);
      return model.deferNotifications(
        { content: true, selection: true, type },
        () => {
          const numer = genfrac.removeBranch(branch);
          if (!(numer.length === 1 && numer[0].type === 'placeholder')) {
            const lastAtom = genfrac.parent!.addChildrenAfter(numer, genfrac);
            genfrac.parent?.removeChild(genfrac);
            model.position = model.offsetOf(lastAtom);
          } else {
            genfrac.parent?.removeChild(genfrac);
            model.position = Math.max(0, pos);
          }
        }
      );
    }
  }
  return model.deferNotifications(
    { content: true, selection: true, type },
    () => {
      // Track special atom parents and their relationship to the selection
      const specialAtomInfo = new Map<
        Atom,
        {
          containsStart: boolean;
          containsEnd: boolean;
        }
      >();

      if (result.length > 0) {
        // Check if the start and end of the selection are in different contexts
        const startAtom = result[0];
        const endAtom = result[result.length - 1];

        // Find all special atom ancestors for both start and end
        const startAncestors = new Set<Atom>();
        let p = startAtom.parent;
        while (p) {
          if (
            (p.type === 'surd' ||
              p.type === 'box' ||
              p.type === 'enclose' ||
              p.type === 'leftright' ||
              p.type === 'genfrac' ||
              p.type === 'overunder') &&
            p.parent
          )
            startAncestors.add(p);

          p = p.parent;
        }

        const endAncestors = new Set<Atom>();
        p = endAtom.parent;
        while (p) {
          if (
            (p.type === 'surd' ||
              p.type === 'box' ||
              p.type === 'enclose' ||
              p.type === 'leftright' ||
              p.type === 'genfrac' ||
              p.type === 'overunder') &&
            p.parent
          )
            endAncestors.add(p);

          p = p.parent;
        }

        // Collect all special atoms that are ancestors of any atom in the selection
        for (const atom of result) {
          p = atom.parent;
          while (p) {
            if (
              (p.type === 'surd' ||
                p.type === 'box' ||
                p.type === 'enclose' ||
                p.type === 'leftright' ||
                p.type === 'genfrac' ||
                p.type === 'overunder') &&
              p.parent
            ) {
              if (!specialAtomInfo.has(p)) {
                specialAtomInfo.set(p, {
                  containsStart: startAncestors.has(p),
                  containsEnd: endAncestors.has(p),
                });
              }
              break; // Only track the innermost special atom
            }
            p = p.parent;
          }
        }
      }

      // Delete the atoms
      const startPos = Math.min(...range);
      model.deleteAtoms(range);

      // After deletion, check if any special atoms should be removed or hoisted
      for (const [specialAtom, info] of specialAtomInfo) {
        // Check if the atom still exists (it might have been deleted)
        if (!specialAtom.parent) continue;

        // Check if this was a boundary-crossing deletion
        // (selection started outside and ended inside, or vice versa)
        const isBoundaryCrossing = info.containsStart !== info.containsEnd;

        // For surd/box/enclose/leftright: handle both empty and boundary-crossing cases
        if (
          specialAtom.type === 'surd' ||
          specialAtom.type === 'box' ||
          specialAtom.type === 'enclose' ||
          specialAtom.type === 'leftright'
        ) {
          const body = specialAtom.branch('body');
          const bodyEmpty =
            !body ||
            body.length === 0 ||
            (body.length === 1 && body[0].type === 'placeholder');

          if (bodyEmpty) {
            // Body is empty, remove the special atom
            const pos = model.offsetOf(specialAtom.leftSibling);
            specialAtom.parent.removeChild(specialAtom);
            model.position = Math.max(0, pos);
          } else if (
            isBoundaryCrossing &&
            !info.containsStart &&
            info.containsEnd
          ) {
            // Selection started outside and ended inside - hoist remaining content
            const pos = model.offsetOf(specialAtom.leftSibling);
            const content = specialAtom.removeBranch('body');
            if (content && content.length > 0)
              specialAtom.parent.addChildrenAfter(content, specialAtom);

            specialAtom.parent.removeChild(specialAtom);
            model.position = Math.max(0, pos);
          }
        }

        // For genfrac: if both branches are empty/placeholder, remove it
        // If one branch is empty, hoist the other
        // Also handle boundary-crossing deletions
        if (specialAtom.type === 'genfrac') {
          const above = specialAtom.branch('above');
          const below = specialAtom.branch('below');

          const aboveEmpty =
            !above ||
            above.length === 0 ||
            (above.length === 1 && above[0].type === 'placeholder');
          const belowEmpty =
            !below ||
            below.length === 0 ||
            (below.length === 1 && below[0].type === 'placeholder');

          if (aboveEmpty && belowEmpty) {
            // Both empty, remove the fraction
            const pos = model.offsetOf(specialAtom.leftSibling);
            specialAtom.parent.removeChild(specialAtom);
            model.position = Math.max(0, pos);
          } else if (aboveEmpty && !belowEmpty) {
            // Hoist the denominator
            const pos = model.offsetOf(specialAtom.leftSibling);
            const content = specialAtom.removeBranch('below');
            if (content && content.length > 0)
              specialAtom.parent.addChildrenAfter(content, specialAtom);

            specialAtom.parent.removeChild(specialAtom);
            model.position = Math.max(0, pos);
          } else if (!aboveEmpty && belowEmpty) {
            // Hoist the numerator
            const pos = model.offsetOf(specialAtom.leftSibling);
            const content = specialAtom.removeBranch('above');
            if (content && content.length > 0)
              specialAtom.parent.addChildrenAfter(content, specialAtom);

            specialAtom.parent.removeChild(specialAtom);
            model.position = Math.max(0, pos);
          } else if (
            isBoundaryCrossing &&
            !info.containsStart &&
            info.containsEnd
          ) {
            // Selection started outside and ended inside - hoist whatever remains
            // For fractions, we need to check which branch has content and hoist it
            if (!aboveEmpty && !belowEmpty) {
              // Both have content - this is a more complex case
              // For now, just hoist the numerator
              const pos = model.offsetOf(specialAtom.leftSibling);
              const content = specialAtom.removeBranch('above');
              if (content && content.length > 0)
                specialAtom.parent.addChildrenAfter(content, specialAtom);

              specialAtom.parent.removeChild(specialAtom);
              model.position = Math.max(0, pos);
            }
          }
        }
      }

      // Set position to where deletion started if not already set
      if (specialAtomInfo.size === 0) model.position = startPos;

      // If the field is now empty, flush the inline shortcut buffer
      // to prevent stale shortcuts from being triggered (issue #2733)
      if (model.root.hasEmptyBranch('body'))
        model.mathfield.flushInlineShortcutBuffer();
    }
  );
}

function deleteRow(
  model: _Model,
  atom: Atom,
  row: number,
  direction: 'forward' | 'backward'
): boolean {
  if (!(atom instanceof ArrayAtom)) return false;
  if (!atom.isMultiline) return false;
  if (atom.rows.length === 1) return false;

  // @fixme: we currently only handle the case where there is only one column
  // but in some cases (e.g. `align`) there could be more than one column
  if (atom.rows[row].length > 1) return false;

  // Capture the content of the current cell
  const content = atom.getCell(row, 0);
  if (!content) return false;

  atom.removeRow(row);

  // If going backward, move to the end of the previous line
  if (direction === 'backward') {
    const prevLine = atom.getCell(row - 1, 0);
    if (!prevLine) {
      // If we can't get the previous line, just position at the array
      model.position = model.offsetOf(atom);
      return true;
    }

    // Handle empty prevLine - position at the array itself instead of trying to access prevLine[length-1]
    if (prevLine.length > 0)
      model.position = model.offsetOf(prevLine[prevLine.length - 1]);
    else {
      // prevLine is empty - position at the array atom itself
      model.position = model.offsetOf(atom);
    }
    // Add content from the deleted cell to the end of the previous line
    atom.setCell(row - 1, 0, [...prevLine, ...content]);
  } else {
    // If going forward, move to the beginning of the next line
    const nextLine = atom.getCell(row, 0);
    if (!nextLine) {
      // If we can't get the next line, just position at the array
      model.position = model.offsetOf(atom);
      return true;
    }

    // Handle empty nextLine - position at the array itself instead of trying to access nextLine[0]
    if (nextLine.length > 0) model.position = model.offsetOf(nextLine[0]);
    else {
      // nextLine is empty - position at the array atom itself
      model.position = model.offsetOf(atom);
    }
    // Add content from the deleted cell to the beginning of the next line
    atom.setCell(row, 0, [...content, ...nextLine]);
  }

  return true;
}

// function isCellEmpty(cell: [number, number]): boolean {}

// function atCellEdge(
//   cell: [number, number],
//   direction: 'forward' | 'backward'
// ): boolean {}

// function isRowEmpty(row: number): boolean {}

// /** Return position of cell edge */
// function cellEdge(
//   cell: [number, number],
//   direction: 'forward' | 'backward'
// ): number {}
