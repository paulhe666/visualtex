// The Word add-in's selection event runs on every keystroke and its idle watchers run on a timer. Neither may make
// Word lay the document out: Range.Information(...) does, and while a Chinese input method is composing it ends the
// composition whenever the range holds an embedded object such as a MathType formula (each pinyin letter then stays
// as plain text). Those routines ask VTRangeIsWithinTable, which reads the table structure.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { WORD_VBA_MODULES } from "./word_vba_source.mjs";

const source = WORD_VBA_MODULES.map(([, path]) => readFileSync(path, "utf8")).join("\n");

function procedure(name) {
  const start = source.search(new RegExp(`^(Public |Private )?(Sub|Function) ${name}\\b`, "m"));
  assert.ok(start >= 0, `${name} exists`);
  const end = source.slice(start).search(/^End (Sub|Function)/m);
  return source.slice(start, start + end);
}

// Reached from App_WindowSelectionChange or from the idle watchers (VisualTeX_RunWordIdleTasks).
const RUN_WITHOUT_A_COMMAND = [
  "VTRepairNumberedImageReturnAfterFormula",
  "VTHelperParagraphOwnsNativeEquationSequence",
  "VTRepairSelectedWordNativeEquationCrossReference",
  "VTCleanupEmptyVisualTeXImageMacroButtons",
  "VisualTeX_StabilizeImageEquationNumberSelection",
  "VTCleanupOrphanedNumberedDisplaySelection",
  "VTNumberedDisplayTableNearRange",
  "VTDetachedVisualTeXNativeSequenceHelperNearRange",
  "VTIsDetachedVisualTeXNativeSequenceHelper",
  "VTParagraphHasNumberHelperGeometry",
  "VTNormalizeBodyEquationReferenceVisibilityInRange",
  "VTIsBodyReferenceField",
  "VTRangeIsWithinTable",
];

test("what runs while the user types never asks Word for layout", () => {
  for (const name of RUN_WITHOUT_A_COMMAND) {
    assert.doesNotMatch(procedure(name), /\.Information\(/, `${name} calls Range.Information`);
  }
});

test("no field is asked about tables before it is known to be a REF field", () => {
  // VBA's And evaluates every operand: "Type = wdFieldRef And Not Result.Information(...)" asks every field.
  const statements = source.replace(/ _\r?\n\s*/g, " ").split(/\r?\n/);
  const offenders = statements.filter((line) => /wdFieldRef\s+And\b.*\.Information\(/.test(line));
  assert.deepEqual(offenders, []);
});
