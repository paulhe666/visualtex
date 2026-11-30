// Tab only moves; rows are Enter's (2026-11-30, the user: in \begin{cases} Tab at the end added a row, as Enter does).
// From the last cell of a matrix or cases Tab leaves it, as from any structure's last slot, and the LaTeX stays as it
// was; Shift+Tab from the first cell leaves it backwards; Enter adds a row to cases and to a matrix alike.
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const compact = (latex) => String(latex).replace(/\s+/g, "");
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const rows = (latex) => compact(latex).split("\\\\").length;

await withAppBrowser(async ({ baseUrl, client }) => {
  const evaluate = async (expression) => {
    const result = await client.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  for (let tries = 0; tries < 300 && !String(await evaluate("location.href")).startsWith(baseUrl); tries += 1) await sleep(50);
  await evaluate(`(() => {
    for (const k of ["visualtex.onboarding.v3.completed", "visualtex.office.macos.first-run.v1.completed", "visualtex.onboarding.macos.desktop.v1.2.0.completed", "visualtex.office.macos.native-first-run.v1.2.0.completed"]) localStorage.setItem(k, "true");
    const persisted = JSON.parse(localStorage.getItem("visualtex-editor") || "{}");
    persisted.state = { ...(persisted.state || {}), lines: [{ id: "l1", latex: "" }], activeLineId: "l1" };
    localStorage.setItem("visualtex-editor", JSON.stringify(persisted));
    localStorage.setItem("visualtex.workspace-content.v1", JSON.stringify({ state: { content: "formula" }, version: 0 }));
  })()`);
  await client.send("Page.reload", { ignoreCache: true });
  await sleep(1500);
  for (let t = 0; t < 200 && !(await evaluate(`Boolean(document.querySelector("math-field.visual-mathfield")?._mathfield)`)); t += 1) await sleep(50);
  for (let t = 0; t < 100 && !(await evaluate(`document.activeElement === document.querySelector("math-field.visual-mathfield")`)); t += 1) await sleep(50);
  await sleep(300);
  const F = `document.querySelector("math-field.visual-mathfield")`;
  // modifiers: Shift 8
  const key = async (value, code, vk, modifiers = 0, text = value.length === 1 ? value : "") => {
    const common = { key: value, code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk, modifiers };
    const typed = text ? { text, unmodifiedText: text } : {};
    await client.send("Input.dispatchKeyEvent", { type: text ? "keyDown" : "rawKeyDown", ...common, ...typed });
    await client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
    await sleep(120);
  };
  const tab = (shift = false) => key("Tab", "Tab", 9, shift ? 8 : 0);
  const enter = () => key("Enter", "Enter", 13, 0, "\r");
  const set = (latex) => evaluate(`(() => {
    const f = ${F};
    f.setValue(${JSON.stringify(latex)}, { mode: "math", format: "latex", insertionMode: "replaceAll", silenceNotifications: true });
    f.focus(); f.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus({ preventScroll: true });
    f.position = 0;
    return f._mathfield.model.lastOffset;
  })()`);
  const value = () => evaluate(`${F}.getValue("latex")`);
  // the caret after the atom with this value / at the start of the first cell
  const after = (v) => evaluate(`(() => { const m = ${F}._mathfield.model; const a = m.atoms.find((x) => x.value === ${JSON.stringify(v)} && x.type !== "first"); ${F}.position = m.offsetOf(a); return m.offsetOf(a); })()`);
  const where = () => evaluate(`(() => {
    const m = ${F}._mathfield.model;
    const array = m.atoms.find((a) => a.type === "array");
    const atom = m.at(m.position);
    let inside = false;
    for (let a = atom; a; a = a.parent) if (a.parent === array) inside = true;
    return { position: m.position, afterArray: m.position === m.offsetOf(array), beforeArray: array.leftSibling ? m.position === m.offsetOf(array.leftSibling) : null, inside };
  })()`);

  for (const [name, latex, last, first] of [
    ["matrix", String.raw`1+\begin{pmatrix}a & b\\ c & d\end{pmatrix}+2`, "d", "a"],
    ["cases", String.raw`f=\begin{cases}x & y\\ z & w\end{cases}`, "w", "x"],
  ]) {
    // Tab from the last cell: out of it, the LaTeX unchanged
    await set(latex);
    await after(last);
    const before = await value();
    await tab();
    const out = await where();
    const kept = await value();
    console.log(`${name}: Tab from the last cell`, JSON.stringify(out));
    assert.equal(compact(kept), compact(before), `${name}: Tab added nothing`);
    assert.ok(out.afterArray && !out.inside, `${name}: Tab left the ${name} (caret after it)`);

    // Shift+Tab from the first cell: out of it, before it
    await set(latex);
    await evaluate(`(() => { const m = ${F}._mathfield.model; const a = m.atoms.find((x) => x.value === ${JSON.stringify(first)}); ${F}.position = m.offsetOf(a.leftSibling); })()`);
    await tab(true);
    const back = await where();
    console.log(`${name}: Shift+Tab from the first cell`, JSON.stringify(back));
    assert.ok(back.beforeArray && !back.inside, `${name}: Shift+Tab left the ${name} (caret before it)`);
    assert.equal(compact(await value()), compact(latex), `${name}: Shift+Tab changed nothing`);

    // Enter in the last cell: a new row, the caret in it
    await set(latex);
    await after(last);
    await enter();
    const grown = await value();
    const inRow = await where();
    console.log(`${name}: Enter in the last cell`, grown, JSON.stringify(inRow));
    assert.equal(rows(grown), rows(latex) + 1, `${name}: Enter added a row`);
    assert.ok(inRow.inside, `${name}: the caret is in the ${name}'s new row`);
  }
  console.log("Tab only moves, Enter adds rows: passed");
}, { windowSize: "1500,900" });
