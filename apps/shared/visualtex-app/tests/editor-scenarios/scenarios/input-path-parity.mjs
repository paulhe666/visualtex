// One symbol put in by any input path gives the same formula (2026-11-26). The paths were separate code, each with its
// own copy of "what happens after an insert" (leave the script, take a style, switch to text), and a path that missed a
// step was wrong while the others were right: \alpha picked from the suggestions stayed in the superscript that a typed
// letter leaves (x^{\alpha1}), a letter an input method committed left a \mathcal{} box open.
// Each context is set up by keys; then α (or a letter) goes in by every path, then "1" is typed; the formulas must
// agree once the symbol is written as S.
import assert from "node:assert/strict";

export const names = ["input-path-parity"];

// the primary modifier of the app under test (run from apps/macos: Command; apps/windows: Ctrl)
const PRIMARY = /[\\/]macos$/.test(process.cwd()) ? 4 : 2;

export async function run({ clearField, client, clickSelectorWithPointer, evaluate, focusField, key, sleep, typeText }) {
  const value = () => evaluate(`document.querySelector(".formula-line.is-active math-field, math-field").value`);
  const enter = () => key("Enter", "Enter", 13);
  const space = () => key(" ", "Space", 32);
  const pick = async (command) => { await typeText(command); await sleep(300); await enter(); await sleep(150); };
  const CONTEXTS = {
    top: async () => {},
    superscript: async () => { await typeText("x^"); },
    subscript: async () => { await typeText("x_"); },
    "numerator": async () => { await pick("\\frac"); },
    "radicand": async () => { await pick("\\sqrt"); },
    "superscript in numerator": async () => { await pick("\\frac"); await typeText("x^"); },
    "after \\mathcal{H}": async () => { await pick("\\mathcal"); await typeText("H"); },
    "accent box": async () => { await pick("\\hat"); },
    "matrix cell": async () => { await pick("\\pmatrix"); },
    // (the operator's template, the caret in its lower limit)
    "sum lower limit": async () => { await pick("\\sum"); },
    "integral lower limit": async () => { await pick("\\int"); },
  };
  const PATHS = {
    "typed letter": { symbol: "y", run: async () => { await typeText("y"); } },
    "command + Space": { symbol: "\\alpha", run: async () => { await typeText("\\alpha"); await sleep(300); await space(); } },
    "command + Enter": { symbol: "\\alpha", run: async () => { await typeText("\\alpha"); await sleep(300); await enter(); } },
    "toolbar": { symbol: "\\alpha", run: async () => { await clickSelectorWithPointer('[data-command-id="alpha"]'); } },
    "Greek hotkey": { symbol: "\\alpha", run: async () => { await key("g", "KeyG", 71, PRIMARY); await sleep(80); await key("a", "KeyA", 65); } },
    "input method": { symbol: "\\alpha", run: async () => {
      await client.send("Input.imeSetComposition", { text: "a", selectionStart: 1, selectionEnd: 1 });
      await sleep(60);
      await client.send("Input.insertText", { text: "α" });
    } },
  };
  const table = [];
  const mismatches = [];
  for (const [context, setUp] of Object.entries(CONTEXTS)) {
    const row = {};
    for (const [path, { symbol, run: put }] of Object.entries(PATHS)) {
      await clearField();
      await focusField();
      await setUp();
      await sleep(150);
      await put();
      await sleep(250);
      await typeText("1");
      await sleep(200);
      const written = await value();
      row[path] = written.split(symbol).join("S").replace(/S/g, "S").replace(/α/g, "S");
    }
    const reference = row["typed letter"];
    for (const [path, written] of Object.entries(row)) if (written !== reference) mismatches.push(`${context} / ${path}: ${written} (typed letter: ${reference})`);
    table.push([context, row]);
  }
  for (const [context, row] of table) console.log(context.padEnd(26), JSON.stringify(row));
  assert.deepEqual(mismatches, [], "every input path gives the typed letter's formula");
  console.log("input-path-parity passed");
}
