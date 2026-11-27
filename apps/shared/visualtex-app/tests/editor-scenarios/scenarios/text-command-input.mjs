// \text and the other text commands picked from the suggestions start text that is typed in (2026-11-26): they went in
// bare, with nothing in them, and what was typed next went into the formula as math (a=\text, Enter, "hi x" wrote
// a=hi\ x). Design (docs/editing-core/DESIGN.md §6.6): an explicit switch to text holds until the caret moves; Right or
// Tab at the end of the text goes back to math. A Chinese word typed there joins the text.
import assert from "node:assert/strict";

export const names = ["text-command-input"];

export async function run({ clearField, client, evaluate, focusField, key, sleep, typeText }) {
  const value = () => evaluate(`document.querySelector("math-field").value`);
  const pick = async (command, how) => {
    await clearField();
    await focusField();
    await typeText("a=" + command);
    await sleep(300);
    if (how === "Enter") await key("Enter", "Enter", 13);
    else await key(" ", "Space", 32);
    await sleep(150);
  };
  for (const [command, how, written] of [
    ["\\text", "Enter", "\\text"],
    ["\\text", "Space", "\\text"],
    ["\\textbf", "Enter", "\\textbf"],
    ["\\mbox", "Enter", "\\text"],
  ]) {
    await pick(command, how);
    await typeText("hi x");
    await sleep(150);
    assert.equal(await value(), `a=${written}{hi x}`, `${command} + ${how}, then "hi x"`);
    await key("ArrowRight", "ArrowRight", 39);
    await typeText("+1");
    await sleep(200);
    assert.equal(await value(), `a=${written}{hi x}+1`, `${command}: Right goes back to math`);
  }

  // Home leaves the text: what is typed there is math
  await pick("\\text", "Enter");
  await typeText("ab");
  await key("Home", "Home", 36);
  await typeText("y");
  await sleep(200);
  assert.equal(await value(), "ya=\\text{ab}", "after Home, math");

  // a Chinese word joins the text
  await pick("\\text", "Enter");
  await typeText("is ");
  await client.send("Input.imeSetComposition", { text: "zhong", selectionStart: 5, selectionEnd: 5 });
  await sleep(80);
  await client.send("Input.insertText", { text: "中" });
  await sleep(250);
  assert.equal(await value(), "a=\\text{is 中}", "Chinese in the text");
  console.log("text-command-input passed");
}
