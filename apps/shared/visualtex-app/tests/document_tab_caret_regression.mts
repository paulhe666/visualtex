// Tab in a document's lines (shared/visualtex-document plugins.ts tabKey, sourceKeys.ts): a bare caret in a line that
// is no list item types a tab where it is (it had put the tab before the line, wherever the caret was); a list item's
// line and selected lines move one tab deeper as a whole. Run from an app folder:
// tsx --import ../shared/visualtex-app/testing/node-loader.mjs ../shared/visualtex-app/tests/document_tab_caret_regression.mts
import { test } from "node:test";
import assert from "node:assert/strict";
import { EditorState, TextSelection, type Command } from "prosemirror-state";
import { chainCommands } from "prosemirror-commands";
import { documentSchema as S, indentLines, insertTabAtCaret } from "../../visualtex-document/src/index.ts";

const tab: Command = chainCommands(insertTabAtCaret, indentLines);
const p = (text: string) => S.nodes.paragraph.create(null, text ? S.text(text) : null);

/** The lines after Tab with the selection from `from` to `to` (offsets in line `line`). */
function pressTab(lines: string[], line: number, from: number, to = from): string[] {
  const doc = S.nodes.doc.create(null, lines.map(p));
  let start = 1;
  for (let i = 0; i < line; i++) start += doc.child(i).nodeSize;
  let state = EditorState.create({ doc });
  state = state.apply(state.tr.setSelection(TextSelection.create(doc, start + from, start + to)));
  assert.ok(tab(state, (tr) => (state = state.apply(tr))));
  const out: string[] = [];
  state.doc.forEach((node) => out.push(node.textContent));
  return out;
}

test("a caret in the middle or at the end of a body line types the tab there", () => {
  assert.deepEqual(pressTab(["abc def"], 0, 3), ["abc\t def"]);
  assert.deepEqual(pressTab(["abc def"], 0, 7), ["abc def\t"]);
  assert.deepEqual(pressTab(["abc def"], 0, 0), ["\tabc def"]);
  assert.deepEqual(pressTab(["one", "two words"], 1, 3), ["one", "two\t words"]);
});

test("a list item's line moves as a whole", () => {
  assert.deepEqual(pressTab(["- item text"], 0, 6), ["\t- item text"]);
  assert.deepEqual(pressTab(["1. first"], 0, 8), ["\t1. first"]);
});

test("selected text indents the lines it takes", () => {
  assert.deepEqual(pressTab(["abc def"], 0, 1, 5), ["\tabc def"]);
});
