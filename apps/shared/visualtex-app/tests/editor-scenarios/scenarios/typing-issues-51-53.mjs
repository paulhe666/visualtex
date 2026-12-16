// Issues #51-#53 (2026-12-14): Ctrl moves and deletes by word on Windows; a template's own = and \to are typed over
// and \sum, \prod, \lim first offer the template without fixed limits; a command typed over a selection wraps it as
// its toolbar button does.
import assert from "node:assert/strict";

export const names = ["ctrl-word-moves", "template-relations", "command-wraps-selection"];
export const platforms = ["windows"];

const CTRL = 2;
const SHIFT = 8;
const KEYS = {
  "=": ["=", "Equal", 187, 0], "+": ["+", "Equal", 187, SHIFT], "-": ["-", "Minus", 189, 0],
  ">": [">", "Period", 190, SHIFT], "\\": ["\\", "Backslash", 220, 0],
};

export async function run({ clearField, evaluate, key, scenario, sleep, waitForEvaluation }) {
  const type = async (text) => {
    for (const character of text) {
      if (KEYS[character]) await key(...KEYS[character]);
      else if (/[0-9]/.test(character)) await key(character, `Digit${character}`, character.charCodeAt(0));
      else await key(character, `Key${character.toUpperCase()}`, character.toUpperCase().charCodeAt(0));
    }
  };
  const value = () => evaluate(`document.querySelector("math-field")?.value ?? ""`);
  const flat = (latex) => latex.replace(/\s+/g, "");
  const expectValue = async (expected, description) => {
    const state = await waitForEvaluation(`(() => {
      const field = document.querySelector("math-field");
      const value = (field?.value ?? "").replace(/\\s+/g, "");
      return { ready: value === ${JSON.stringify(flat(expected))}, value, mode: field?.mode };
    })()`, description, 4000).catch(async (error) => {
      throw new Error(`${description}: expected ${expected}, got ${await value()} (${error.message.slice(0, 200)})`);
    });
    console.log(`ok   ${description}: ${state.value}`);
  };
  // a command typed with \, chosen with Enter once its candidates are up
  const command = async (name) => {
    await type(`\\${name}`);
    await sleep(350);
    await key("Enter", "Enter", 13);
    await sleep(120);
  };
  const ctrl = (name, code, vk, extra = 0) => key(name, code, vk, CTRL | extra);

  if (scenario === "ctrl-word-moves") {
    await clearField();
    await type("ab+cd");
    await ctrl("ArrowLeft", "ArrowLeft", 37);
    await type("x");
    await expectValue("ab+xcd", "Ctrl+Left goes back one word");

    await clearField();
    await type("ab+cd");
    await ctrl("Backspace", "Backspace", 8);
    await expectValue("ab+", "Ctrl+Backspace deletes one word");

    await clearField();
    await type("ab+cd");
    await key("Home", "Home", 36);
    await ctrl("ArrowRight", "ArrowRight", 39);
    await type("x");
    await expectValue("abx+cd", "Ctrl+Right goes on one word");

    await clearField();
    await type("ab+cd");
    await key("Home", "Home", 36);
    await ctrl("Delete", "Delete", 46);
    await expectValue("+cd", "Ctrl+Delete deletes one word");

    await clearField();
    await type("ab+cd");
    await ctrl("ArrowLeft", "ArrowLeft", 37, SHIFT);
    const selected = await evaluate(`(() => { const f = document.querySelector("math-field"); return f.getValue(f.selection); })()`);
    assert.equal(flat(selected), "cd", `Ctrl+Shift+Left selects one word, got ${selected}`);
    console.log("ok   Ctrl+Shift+Left selects one word");
    return;
  }

  if (scenario === "template-relations") {
    // \sum, \prod and \lim first offer the template without fixed limits or a fixed =
    await clearField();
    await command("sum");
    await expectValue("\\sum_{\\placeholder{}}^{\\placeholder{}}\\placeholder{}", "\\sum Enter");
    await type("i=1");
    await key("Tab", "Tab", 9);
    await type("n");
    await expectValue("\\sum_{i=1}^{n}\\placeholder{}", "\\sum Enter i=1 Tab n");

    await clearField();
    await command("prod");
    await type("i=1");
    await key("Tab", "Tab", 9);
    await type("n");
    await expectValue("\\prod_{i=1}^{n}\\placeholder{}", "\\prod Enter i=1 Tab n");

    // the template's own \to is typed over
    await clearField();
    await command("lim");
    await type("x->0");
    await expectValue("\\lim_{x\\to0}\\placeholder{}", "\\lim Enter x->0");

    await clearField();
    await command("lim");
    await type("x");
    await key("Tab", "Tab", 9);
    await type("0");
    await expectValue("\\lim_{x\\to0}\\placeholder{}", "\\lim Enter x Tab 0");

    // the sum with a fixed = (picked by its number; use moves it up the list): = typed over, or the slots filled
    // with Tab
    const finiteSum = async () => {
      await clearField();
      await type("\\sum");
      await sleep(350);
      const index = await evaluate(`(document.querySelector("math-field")._mathfield.visualTexCompletion?.suggestions ?? [])
        .findIndex((latex) => latex.replace(/\\s+/g, "").startsWith("\\\\sum_{\\\\placeholder{}=\\\\placeholder{}}"))`);
      assert.ok(index >= 0 && index < 9, `finite sum among the first nine candidates (${index})`);
      await key(String(index + 1), `Digit${index + 1}`, 49 + index);
      await sleep(120);
      await expectValue("\\sum_{\\placeholder{}=\\placeholder{}}^{\\placeholder{}}\\placeholder{}", "\\sum, then the finite sum's number");
    };
    await finiteSum();
    await type("i=1");
    await key("Tab", "Tab", 9);
    await type("n");
    await expectValue("\\sum_{i=1}^{n}\\placeholder{}", "finite sum, i=1 Tab n");

    await finiteSum();
    await type("i");
    await key("Tab", "Tab", 9);
    await type("1");
    await key("Tab", "Tab", 9);
    await type("n");
    await expectValue("\\sum_{i=1}^{n}\\placeholder{}", "finite sum, i Tab 1 Tab n");

    // typed over once: a second = is written (into the slot after it)
    await finiteSum();
    await type("i==");
    await expectValue("\\sum_{i==}^{\\placeholder{}}\\placeholder{}", "finite sum, i==");

    // a relation the user typed is never typed over
    await clearField();
    await type("a=b");
    await key("ArrowLeft", "ArrowLeft", 37);
    await key("ArrowLeft", "ArrowLeft", 37);
    await type("=");
    await expectValue("a==b", "= before a typed =");
    return;
  }

  // command-wraps-selection
  const selectAll = async (text) => {
    await clearField();
    await type(text);
    await ctrl("a", "KeyA", 65);
    await sleep(80);
  };
  await selectAll("ab");
  await command("sqrt");
  await expectValue("\\sqrt{ab}", "ab selected, \\sqrt Enter");
  await ctrl("z", "KeyZ", 90);
  await expectValue("ab", "one undo after the wrap");

  await selectAll("ab");
  await command("frac");
  await type("c");
  await expectValue("\\frac{ab}{c}", "ab selected, \\frac Enter c");

  await selectAll("ab");
  await command("hat");
  await expectValue("\\hat{ab}", "ab selected, \\hat Enter");

  await selectAll("ab");
  await type("\\sqrt");
  await sleep(350);
  await key("Escape", "Escape", 27);
  await expectValue("ab", "ab selected, \\sqrt then Escape");

  // part of a formula: only the selection is wrapped
  await clearField();
  await type("x+ab");
  await key("ArrowLeft", "ArrowLeft", 37, SHIFT);
  await key("ArrowLeft", "ArrowLeft", 37, SHIFT);
  await command("sqrt");
  await expectValue("x+\\sqrt{ab}", "x+ab with ab selected, \\sqrt Enter");

  // a symbol command still goes after the selection, as before
  await selectAll("ab");
  await command("alpha");
  await expectValue("ab\\alpha", "ab selected, \\alpha Enter");

  // selected text alone is not wrapped (an input method's committed run can stay selected)
  await clearField();
  await evaluate(`(() => {
    const field = document.querySelector("math-field");
    field.setValue("\\\\text{中文}", { mode: "math", format: "latex", insertionMode: "replaceAll", selectionMode: "after" });
    field.selection = { ranges: [[0, field.lastOffset]], direction: "none" };
    field.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus({ preventScroll: true });
  })()`);
  await command("sqrt");
  await expectValue("\\text{中文}\\sqrt{\\placeholder{}}", "Chinese text selected, \\sqrt Enter");
}
