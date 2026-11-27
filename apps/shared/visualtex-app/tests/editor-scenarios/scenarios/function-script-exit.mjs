// A script typed after a function name ends after one character, as after a letter (2026-11-26): sin^2x wrote \sin^{2x}
// because function names counted as operators with limits. \lim and \max keep multi-character limits. A symbol a
// command puts in (\alpha, \infty, a finished \mathcal{H}, \hat{a}) ends the script as a typed character does (the
// setting: "after one character or toolbar symbol"): x^\alpha 1 wrote x^{\alpha1}. A toolbar symbol put in right after
// the formula was replaced (before it was drawn again) ends it too.
import assert from "node:assert/strict";

export const names = ["function-script-exit"];

export async function run({ clearField, evaluate, focusField, key, sleep, typeText }) {
  for (const [typed, expected] of [
    ["sin^2x", "\\sin^2x"],
    ["cos_1x", "\\cos_1x"],
    ["log_2x", "\\log_2x"],
    ["ln^2x", "\\ln^2x"],
    ["x^2y", "x^2y"],
    ["lim_0x", "\\lim_{0x}"],
    ["max_ab", "\\max_{ab}"],
  ]) {
    await clearField();
    await focusField();
    await typeText(typed);
    await sleep(200);
    assert.equal(await evaluate(`document.querySelector("math-field").value`), expected, typed);
  }
  const pickThen = async (typed, then) => {
    await clearField();
    await focusField();
    await typeText(typed);
    await sleep(300);
    await key("Enter", "Enter", 13);
    await sleep(150);
    if (then) await typeText(then);
    await typeText("1");
    await sleep(200);
    return evaluate(`document.querySelector("math-field").value`);
  };
  assert.equal(await pickThen("U_\\alpha"), "U_{\\alpha}1", "\\alpha in a subscript");
  assert.equal(await pickThen("x^\\infty"), "x^{\\infty}1", "\\infty in a superscript");
  assert.equal(await pickThen("U_\\mathc", "H"), "U_{\\mathcal{H}}1", "\\mathcal{H} in a subscript");
  assert.equal(await pickThen("U_\\hat", "a"), "U_{\\hat{a}}1", "\\hat{a} in a subscript");
  const toolbar = await evaluate(`(() => {
    const field = document.querySelector("math-field");
    const s = String.fromCharCode(92);
    const results = [];
    for (let i = 0; i < 2; i += 1) {
      field.setValue("x^{" + s + "placeholder{}}", { selectionMode: "placeholder" });
      field.visualTexInsertToolbarTemplate(s + "alpha", { selectionMode: "after" });
      results.push(field.position === field.lastOffset);
    }
    return results;
  })()`);
  assert.deepEqual(toolbar, [true, true], "toolbar α after setValue leaves the superscript each time");
  console.log("function-script-exit passed");
}
