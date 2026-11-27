// What is typed after a math alphabet picked from the suggestions (\mathcal{H}) is written and drawn as typed
// (2026-11-26): a subscript typed after it showed cmsy's symbols (\infty, \in, \ni ... for 1, 2, 3: the subscript was
// laid out in the calligraphic font, though the editor writes \mathcal{H}_{12}), and the next character kept the
// alphabet's upright shape (\mathcal{H}\mathrm{x}, \mathcal{H}_1\mathrm{2}). A letter an input method commits in the
// open \mathcal{} (Pinyin: H, then Space) ends it as a typed letter does: it stayed open, and what was typed next went into
// its source (U_{\mathcal{H+\mathcH_123}}); the Space that picked the candidate is not typed (it wrote U_{\mathcal{H}\ }).

export const names = ["math-alphabet-typing"];

export async function run({ clearField, client, evaluate, focusField, key, sleep, typeText }) {
  const pickMathcalH = async () => {
    await clearField();
    await focusField();
    await typeText("\\mathc");
    await sleep(200);
    await key("Enter", "Enter", 13);
    await sleep(200);
    await key("H", "KeyH", 72);
    await sleep(300);
  };
  const value = () => evaluate(`document.querySelector("math-field").value`);
  // the fonts of the glyphs on the page, in order ("VTX Roman 7", ...)
  const drawn = () => evaluate(`[...document.querySelector("math-field").shadowRoot.querySelectorAll("span[style*='font:']")]
    .map((n) => (/font:[^;]*?[0-9.]+em '([^']+)'/.exec(n.getAttribute("style") ?? "") ?? [])[1] ?? "?")`);

  for (const [typed, expected] of [
    ["x", "\\mathcal{H}x"],
    ["2", "\\mathcal{H}2"],
    ["+y", "\\mathcal{H}+y"],
    ["^2a", "\\mathcal{H}^2a"],
    ["_1", "\\mathcal{H}_1"],
  ]) {
    await pickMathcalH();
    await typeText(typed);
    await sleep(300);
    const actual = await value();
    if (actual !== expected) throw new Error(`after \\mathcal{H}, "${typed}" wrote ${actual}, expected ${expected}`);
  }

  // the subscript's 1 in the script size's roman font, H in the calligraphic one (VTX Math Symbols 10 = cmsy10)
  await pickMathcalH();
  await typeText("_1");
  await sleep(400);
  const fonts = await drawn();
  if (fonts[0] !== "VTX Math Symbols 10" || fonts[1] !== "VTX Roman 7") {
    throw new Error(`\\mathcal{H}_1 is drawn with ${JSON.stringify(fonts)}, expected H in VTX Math Symbols 10 and 1 in VTX Roman 7`);
  }

  // the letter committed by an input method in a subscript's \mathcal{}: the wrapper ends, x goes after it
  await clearField();
  await focusField();
  await typeText("U_");
  await typeText("\\mathc");
  await sleep(200);
  await key("Enter", "Enter", 13);
  await sleep(200);
  await client.send("Input.imeSetComposition", { text: "H", selectionStart: 1, selectionEnd: 1 });
  await sleep(100);
  // Pinyin commits a Latin candidate picked with Space with that Space: "H "
  await client.send("Input.insertText", { text: "H " });
  await client.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 });
  await sleep(300);
  const composed = await evaluate(`(() => { const f = document.querySelector("math-field"); return { value: f.value, mode: f.mode, wrapper: f.dataset.visualtexSourceWrapperCommand ?? "" }; })()`);
  if (composed.value !== "U_{\\mathcal{H}}" || composed.mode !== "math" || composed.wrapper) {
    throw new Error(`H committed by an input method left ${JSON.stringify(composed)}, expected U_{\\mathcal{H}} with the wrapper ended`);
  }
  console.log("math alphabet typing: passed");
}
