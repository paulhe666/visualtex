import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { WORD_VBA_MODULES, wordDiagnosticModuleSources } from "./word_vba_source.mjs";

const source = WORD_VBA_MODULES.map(([, file]) => readFileSync(file, "utf8")).join("\n");
function body(name, text = source) {
  const match = text.match(new RegExp("^(Public|Private) (Sub|Function) " + name + "\\b[\\s\\S]*?^End \\2", "m"));
  assert.ok(match, name);
  return match[0];
}
test("ordinary typing skips repair and clears the previous ribbon size", () => {
  const change = body("App_WindowSelectionChange");
  assert.match(change, /VTPlainWordCaret[\s\S]*VTInvalidateWordImageFontSizeControl True[\s\S]*Exit Sub[\s\S]*VTRepairNumberedImageReturnAfterFormula/);
  const plain = body("VTPlainWordCaret");
  for (const check of ["Fields.Count", "InlineShapes.Count", "Start", "End"]) assert.ok(plain.includes(check));
  assert.doesNotMatch(plain, /\.Information\(|\.Text\b/);
});
test("a verified local sequence can bypass the global REF resolver", () => {
  assert.match(body("VTRepairSelectedWordNativeEquationCrossReference"), /VTAlreadyAlignedWordReference[\s\S]*VTValidNumberedFormulaIds/);
  const local = body("VTAlreadyAlignedWordReference");
  for (const check of ["VTFormulaIdFromSequenceBookmarkName", "VTBodyEquationReferenceFormattingMatches", "VTReferenceResultMatchesEquationNumber"]) assert.ok(local.includes(check));
});
test("timer work stays bounded and independent of selection events", () => {
  for (const name of ["VisualTeX_WatchSelectedImageFormulaSize", "VTEnsureImageSizeWatchScheduled", "VTScanWordImageTypographyBatch"]) {
    assert.doesNotMatch(body(name), /For Each|ActiveDocument\.Content|VTDocumentImageTypographyFingerprint/);
  }
  const batch = body("VTScanWordImageTypographyBatch");
  assert.match(batch, /VT_WORD_SCAN_BATCH/);
  assert.match(batch, /VTApplyWordImageTypographyShape/);
  assert.doesNotMatch(batch, /VTSynchronizeWordImageTypography\s/);
  assert.match(body("VisualTeX_RunWordIdleTasks"), /VT_WORD_ORPHAN_DUE/);
  assert.match(body("VTResetWordImageObservationCache"), /Erase VT_WORD_SCAN_STATE/);
});
test("source profiles keep event and diagnostic entry points", () => {
  const diagnostic = wordDiagnosticModuleSources().VTWordAdapter;
  body("VisualTeX_RunWordIdleNoninterferenceRegression", diagnostic);
  body("VisualTeX_RunWordChineseImageAlignmentRegression", diagnostic);
  for (const file of [source, diagnostic]) {
    assert.equal((file.match(/^(?:Public|Private) (?:Sub|Function) /gm) ?? []).length,
      (file.match(/^End (?:Sub|Function)\s*$/gm) ?? []).length);
  }
});

test("number watcher revalidates a live bookmark and retains detached SEQ cleanup", () => {
  const watch = body("VTAnyOpenDocumentHasEquationNumbers");
  assert.match(watch, /Bookmarks.Exists\(lastNumberBookmark\)[\s\S]*VTIsDetachedVisualTeXNativeSequenceHelper/);
});
test("batch scans yield to typing, stop for ordinary pictures and track mutations", () => {
  const watch = body("VisualTeX_WatchSelectedImageFormulaSize");
  assert.match(watch, /VTTimerElapsedSeconds\(VT_WORD_LAST_CARET_AT, Timer\)/);
  assert.match(watch, /If Not finishedWithoutFormulas Then VTEnsureImageSizeWatchScheduled/);
  const batch = body("VTScanWordImageTypographyBatch");
  assert.match(batch, /remaining = remaining - 1/);
  assert.match(batch, /state <> VT_WORD_SCAN_STATE\(idx\)[\s\S]*VTBeginWordInternalMutation/);
  assert.match(batch, /Failed:[\s\S]*VTEndWordInternalMutation/);
  assert.match(batch, /doc.FullName Or VT_WORD_SCAN_COUNT <> total/);
});
test("fast open preserves the acceptance budget and the resident identity checks", () => {
  const script = readFileSync(new URL("../office/macos-offline/word/VisualTeXWord.scpt", import.meta.url), "utf8");
  const [, tries, limit, step] = script.match(/repeat with attemptIndex from 1 to (\d+)\s+if waitSeconds .*?\s+if attemptIndex < (\d+) then set waitSeconds to attemptIndex \* ([\d.]+)/);
  let elapsed = 0;
  for (let i = 0; i < Number(tries); i++) elapsed += Math.min(i, Number(limit) - 1) * Number(step);
  assert.equal(Math.round(elapsed * 1000), 400);
  assert.match(script, /fileExistsAtPath:acceptedPath/);
  assert.match(script, /isExecutableFileAtPath:candidatePath[\s\S]*actualPath is candidatePath/);
  assert.match(script, /return "ok\|compat-url"/);
});
