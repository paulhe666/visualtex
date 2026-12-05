// Backspace right after an inline formula deletes the formula's last item, Delete right before one its first, as a key
// deletes one character of text; the formula is not deleted whole (2026-11-29, the user: a formula ending in a period,
// "$…\omega.$" at the end of a paragraph, went entirely when Backspace was pressed after it to delete the period). A
// period after a formula is deleted as text; the next Backspace goes into the formula.
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const compact = (latex) => String(latex).replace(/\s+/g, "").replace(/([_^])\{(\\?[A-Za-z0-9])\}/g, "$1$2");

await withAppBrowser(async ({ baseUrl, client }) => {
  const evaluate = async (expression) => {
    const result = await client.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  for (let tries = 0; tries < 300 && !String(await evaluate("location.href")).startsWith(baseUrl); tries += 1) await sleep(50);
  await evaluate(`(() => {
    for (const k of ["visualtex.onboarding.v3.completed", "visualtex.office.macos.first-run.v1.completed", "visualtex.onboarding.macos.desktop.v1.2.0.completed", "visualtex.office.macos.native-first-run.v1.2.0.completed"]) localStorage.setItem(k, "true");
    localStorage.setItem("visualtex.document.tutorial-shown.v1", "1");
    localStorage.setItem("visualtex.workspace-content.v1", JSON.stringify({ state: { content: "document" }, version: 0 }));
    localStorage.setItem("visualtex.document.autosave.v1", JSON.stringify({ doc: { type: "doc", content: [
      { type: "paragraph", content: [{ type: "text", text: "The density of states is " }, { type: "math_inline", attrs: { latex: "g=3\\\\omega^{2}k." } }] },
      { type: "paragraph", content: [{ type: "math_inline", attrs: { latex: "xy+1" } }, { type: "text", text: " starts this line" }] },
      { type: "paragraph", content: [{ type: "text", text: "and the energy is " }, { type: "math_inline", attrs: { latex: "E=ab" } }, { type: "text", text: "." }] },
      { type: "paragraph", content: [{ type: "text", text: "last line" }] } ] } }));
  })()`);
  await client.send("Page.reload", { ignoreCache: true });
  for (let t = 0; t < 200 && !(await evaluate(`document.querySelectorAll(".vtx-document .vtx-math-inline").length === 3`)); t += 1) await sleep(50);
  await sleep(1200);
  await evaluate(`document.querySelector(".office-first-run-dialog footer .secondary-button")?.click()`);

  const key = async (value, code, vk) => {
    const common = { key: value, code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk };
    await client.send("Input.dispatchKeyEvent", { type: "rawKeyDown", ...common });
    await client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
    await sleep(120);
  };
  const backspace = () => key("Backspace", "Backspace", 8);
  const del = () => key("Delete", "Delete", 46);
  // the caret at the end (start) of a line: a click at the line's right end, then End (Home)
  const caretAt = async (index, where) => {
    const at = await evaluate(`(() => { const p = document.querySelectorAll(".vtx-document > p")[${index}]; const r = p.getBoundingClientRect(); return { x: r.right - 4, y: r.top + r.height / 2 }; })()`);
    for (const type of ["mousePressed", "mouseReleased"]) await client.send("Input.dispatchMouseEvent", { type, x: at.x, y: at.y, button: "left", clickCount: 1 });
    await sleep(500);
    if (where === "end") await key("End", "End", 35);
    else await key("Home", "Home", 36);
    await sleep(200);
  };
  // a line as the document holds it: text and formulas (an open formula: its live LaTeX)
  const formulaIn = async (index) => {
    await sleep(900);
    return evaluate(`(() => {
      const doc = document.querySelector(".vtx-document").pmViewDesc.node;
      const dom = document.querySelectorAll(".vtx-document > p")[${index}];
      const shown = [...dom.querySelectorAll(".vtx-math-inline")];
      let f = 0;
      const items = doc.child(${index}).content.content.map((n) => {
        if (n.isText) return n.text;
        const el = shown[f++];
        const live = el?.classList.contains("is-open") ? el.querySelector("math-field")?.getValue("latex") : null;
        return { latex: live ?? n.attrs.latex, open: live != null };
      });
      const formulas = items.filter((n) => typeof n === "object");
      return { items, count: formulas.length, open: formulas.some((n) => n.open), latex: formulas[0]?.latex, text: items.filter((n) => typeof n === "string").join("") };
    })()`);
  };

  // 1. the formula ends the line, its last item a period: Backspace after it deletes the period only
  await caretAt(0, "end");
  await backspace();
  let one = await formulaIn(0);
  console.log("after the formula with a period:", JSON.stringify(one));
  assert.equal(one.count, 1, "the formula stays");
  assert.equal(compact(one.latex), compact("g=3\\omega^{2}k"), "only its period went");
  assert.ok(one.open, "the caret is in the formula");
  await backspace();
  one = await formulaIn(0);
  assert.equal(compact(one.latex), compact("g=3\\omega^{2}"), "the next Backspace deletes the next item in the formula");

  // 2. Delete right before a formula at the start of a line deletes its first item
  await caretAt(1, "start");
  await del();
  const two = await formulaIn(1);
  console.log("before the formula:", JSON.stringify(two));
  assert.equal(two.count, 1, "the formula stays");
  assert.equal(compact(two.latex), compact("y+1"), "only its first item went");

  // 3. a period typed after the formula is text: Backspace deletes it; the next Backspace goes into the formula
  await caretAt(2, "end");
  await backspace();
  let three = await formulaIn(2);
  console.log("period after the formula:", JSON.stringify(three));
  assert.equal(three.count, 1, "the formula stays");
  assert.equal(three.text, "and the energy is ", "the period went");
  assert.equal(compact(three.latex), compact("E=ab"), "the formula is untouched");
  await backspace();
  three = await formulaIn(2);
  assert.equal(three.count, 1, "the formula stays after the next Backspace");
  assert.equal(compact(three.latex), compact("E=a"), "the next Backspace deleted the formula's last item");
  console.log("Backspace/Delete beside a formula delete one item: passed");
}, { windowSize: "1100,800" });
