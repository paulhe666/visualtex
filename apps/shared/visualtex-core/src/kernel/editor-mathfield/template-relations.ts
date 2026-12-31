// VisualTeX: a relation a template puts between its slots (\sum_{□=□}, \lim_{□\to□}) is typed over. Typing the same
// relation right before it moves past it into the next slot instead of writing a second one, so `i=1` and `x->0`
// give \sum_{i=1} and \lim_{x\to0} whether the template's relation was used or typed again (issue #52). Only the
// template's own relation does this, and only once: a relation the user typed is never typed over.
import type { Atom } from '../core/atom-class';
import type { _Model } from '../editor-model/model-private';

/** Every atom of the formula, for comparing before and after an insertion. */
export function visualTexAllAtoms(model: _Model): Set<Atom> {
  return new Set(model.root.children);
}

/** Marks the relations that sit beside a slot marker among the atoms an inserted template added. */
export function visualTexMarkTemplateRelations(model: _Model, before: Set<Atom>): void {
  for (const atom of model.root.children) {
    if (before.has(atom) || atom.type !== 'mrel') continue;
    if (atom.leftSibling?.type === 'placeholder' || atom.rightSibling?.type === 'placeholder')
      atom.visualTexTemplateRelation = true;
  }
}

/** Where the template's relations are: a state restored from a model state (an inline shortcut's) takes them again. */
export function visualTexTemplateRelationOffsets(model: _Model): number[] {
  return model.root.children.filter((atom) => atom.visualTexTemplateRelation).map((atom) => model.offsetOf(atom));
}

export function visualTexRestoreTemplateRelations(model: _Model, offsets: readonly number[] | undefined): void {
  for (const offset of offsets ?? []) {
    const atom = model.at(offset);
    if (atom?.type === 'mrel') atom.visualTexTemplateRelation = true;
  }
}

/**
 * After a relation was typed: when the template's same relation follows it, the typed one goes and the caret moves
 * past the template's, onto the slot after it. True when it did.
 */
export function visualTexTypeOverTemplateRelation(model: _Model): boolean {
  if (!model.selectionIsCollapsed) return false;
  const typed = model.at(model.position);
  const relation = typed?.rightSibling;
  if (!typed || typed.type !== 'mrel' || typed.visualTexTemplateRelation) return false;
  if (!relation?.visualTexTemplateRelation || relation.command !== typed.command) return false;
  // nothing typed before it in its slot: the relation is wanted there
  if (!typed.leftSibling || typed.leftSibling.type === 'first') return false;
  typed.parent!.removeChild(typed);
  relation.visualTexTemplateRelation = false;
  const next = relation.rightSibling;
  if (next?.type === 'placeholder') model.setSelection(model.offsetOf(relation), model.offsetOf(next));
  else model.position = model.offsetOf(relation);
  return true;
}
