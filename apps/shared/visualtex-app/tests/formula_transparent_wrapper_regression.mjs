// Bare groups {…} and style switches (\displaystyle …) are wrappers nobody sees: no caret stops of their own, Backspace
// and Delete reach through them to the item at their edge, an emptied one goes, and saving keeps the braces as they
// were written (2026-11-29, the user: OCR/MathType LaTeX, {{\displaystyle …}} per row of a system, had a second caret
// stop at the end of a row whose Backspace deleted the whole row; and every save added a pair of braces around
// \displaystyle). The decimal comma {,} stays one item.
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const compact = (latex) => String(latex).replace(/\s+/g, "");
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const VDW = String.raw`\left\{\begin{array}{c}{{\displaystyle P=\frac{k_{B}T}{v-b}-\frac{a}{v^2},}}\\ {{\displaystyle\left.\frac{\partial P}{\partial v}\right|_{T}=-\frac{k_{B}T}{(v-b)^2}+\frac{2a}{v^3}=0,}}\\ {{{\displaystyle\left.\frac{\partial^2P}{\partial v^2}\right|_{T}=\frac{2k_{B}T}{(v-b)^3}-\frac{6a}{v^4}=0}}}\end{array}\right.`;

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
  const key = async (value, code, vk) => {
    const common = { key: value, code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk };
    const text = value.length === 1 ? { text: value, unmodifiedText: value } : {};
    await client.send("Input.dispatchKeyEvent", { type: value.length === 1 ? "keyDown" : "rawKeyDown", ...common, ...text });
    await client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
    await sleep(40);
  };
  const KEYS = { Left: ["ArrowLeft", "ArrowLeft", 37], Right: ["ArrowRight", "ArrowRight", 39], Backspace: ["Backspace", "Backspace", 8], Delete: ["Delete", "Delete", 46] };
  const press = (name) => key(...KEYS[name]);
  const set = (latex) => evaluate(`(() => {
    const f = ${F};
    f.setValue(${JSON.stringify(latex)}, { mode: "math", format: "latex", insertionMode: "replaceAll", silenceNotifications: true });
    f.focus(); f.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus({ preventScroll: true });
    f.position = 0;
    return f._mathfield.model.lastOffset;
  })()`);
  const value = () => evaluate(`${F}.getValue("latex")`);
  const position = () => evaluate(`${F}._mathfield.model.position`);
  // the caret after the n-th (0-based, -1 = last) atom with this value
  const after = (v, n = 0) => evaluate(`(() => {
    const m = ${F}._mathfield.model;
    const all = m.atoms.filter((a) => a.value === ${JSON.stringify(v)} && a.type !== "first");
    const a = all.at(${n});
    ${F}.position = m.offsetOf(a);
    return m.offsetOf(a);
  })()`);
  const WRAPPER = `(a) => a && ((a.type === "group" && !a.captureSelection) || /^\\\\(display|text|script|scriptscript)style$/.test(a.command ?? ""))`;

  // 1. the user's system: walking Right from the start never stands after a wrapper or at a wrapper's start
  const last = await set(VDW);
  const visited = [];
  for (let i = 0; i < 400; i += 1) {
    const p = await position();
    visited.push(await evaluate(`(() => { const m = ${F}._mathfield.model; const a = m.at(${p}); const isW = ${WRAPPER};
      return { p: ${p}, afterWrapper: isW(a) && a.body.some((x) => x.type !== "first"), wrapperStart: a?.type === "first" && isW(a.parent) && a.parent.body.length > 1 }; })()`));
    if (p === last) break;
    await press("Right");
  }
  const bad = visited.filter((v) => v.afterWrapper || v.wrapperStart);
  assert.equal(visited.at(-1).p, last, "Right walks to the end");
  assert.deepEqual(bad, [], "no caret stop after a wrapper or at its start");

  // 2. at the end of the last row (after its 0): Backspace deletes the 0, not the row; the braces stay as written
  await set(VDW);
  await after("0", -1);
  await press("Backspace");
  const one = await value();
  assert.equal(one, VDW.replace("{v^4}=0}}}", "{v^4}=}}}"), "Backspace after the row's 0 deletes the 0 only, and no braces are added");
  // one Right from after the row's last item leaves the row visibly (no second stop on the same place)
  await set(VDW);
  const zero = await after("0", -1);
  await press("Right");
  const next = await position();
  const moved = await evaluate(`(() => { const m = ${F}._mathfield.model; const a = m.at(${next}); return a ? a.type : null; })()`);
  assert.ok(next !== zero && moved !== "group", `Right from the end of the row leaves it (at ${next}, a ${moved})`);

  // 3. a{bc}d: Delete before the group takes b, then c (the group goes); Backspace inside takes one letter
  await set("a{bc}d");
  await after("a");
  await press("Delete");
  assert.equal(await value(), "a{c}d", "Delete before {bc} deletes b");
  await press("Delete");
  assert.equal(await value(), "ad", "Delete again deletes c and the emptied group");
  await set("a{bc}d");
  await after("c");
  await press("Delete");
  assert.equal(await value(), "a{bc}", "Delete at the end of the group deletes the d after it");
  await set("a{bc}d");
  await after("c");
  await press("Backspace");
  assert.equal(await value(), "a{b}d", "Backspace after c deletes c");

  // 4. the decimal comma {,} is still one item
  await set("1{,}5");
  await after("5");
  await press("Backspace");
  await press("Backspace");
  assert.equal(await value(), "1", "Backspace deletes 5, then the decimal comma whole");

  // 5. saving after an edit keeps {\displaystyle …} as written
  await set(String.raw`{\displaystyle x+y}`);
  await after("y");
  await key("z", "KeyZ", 90);
  await sleep(100);
  const saved = await value();
  assert.ok(!saved.includes("{{"), `no braces added around \\displaystyle (${saved})`);
  // 6. Backspace from the end of the formula goes into the system, then into its last row, then deletes the 0: an
  // array is entered as a fraction is, never deleted whole by one key
  await set(VDW);
  await evaluate(`${F}.position = ${F}._mathfield.model.lastOffset`);
  const presses = [];
  for (let i = 0; i < 3; i += 1) {
    await press("Backspace");
    presses.push(await value());
  }
  assert.deepEqual(presses, [VDW, VDW, VDW.replace("{v^4}=0}}}", "{v^4}=}}}")], "Backspace: into the system, into its last row, then the 0");
  await set(String.raw`a+\begin{pmatrix}b&c\end{pmatrix}`);
  await evaluate(`${F}.position = ${F}._mathfield.model.lastOffset`);
  await press("Backspace");
  assert.equal(compact(await value()), compact(String.raw`a+\begin{pmatrix}b & c\end{pmatrix}`), "Backspace after a matrix goes into it");
  await press("Backspace");
  assert.equal(compact(await value()), compact(String.raw`a+\begin{pmatrix}b & \placeholder{}\end{pmatrix}`), "the next Backspace deletes its last item");
  await set(String.raw`a+\begin{pmatrix}b&c\end{pmatrix}`);
  await after("+");
  await press("Delete");
  await press("Delete");
  assert.equal(compact(await value()), compact(String.raw`a+\begin{pmatrix}\placeholder{} & c\end{pmatrix}`), "Delete before a matrix goes into it, then deletes its first item");

  // 7. a click right of the short last row, inside the system's box: the end of that row, not after the system
  await set(VDW);
  await sleep(300);
  const target = await evaluate(`(() => {
    const f = ${F}, m = f._mathfield.model;
    const rectOf = (a) => f.shadowRoot.querySelector('[data-atom-id="' + a.id + '"]')?.getBoundingClientRect();
    const array = m.atoms.find((a) => a.type === "array");
    const zero = m.atoms.filter((a) => a.value === "0").at(-1);
    const ra = rectOf(array), rz = rectOf(zero);
    const x = (rz.right + ra.right) / 2, y = (rz.top + rz.bottom) / 2;
    const under = document.elementFromPoint(x, y);
    return { x, y, want: m.offsetOf(zero), room: ra.right - rz.right, onField: under === f || f.contains(under) };
  })()`);
  assert.ok(target.room > 4, `the last row is shorter than the system (${target.room} px of room)`);
  assert.ok(target.onField, "the point is on the formula (not under a panel)");
  for (const type of ["mousePressed", "mouseReleased"]) await client.send("Input.dispatchMouseEvent", { type, x: target.x, y: target.y, button: "left", clickCount: 1 });
  await sleep(300);
  assert.equal(await position(), target.want, "the click lands at the end of the last row");
  console.log("transparent wrappers: passed");
}, { windowSize: "1500,900" });
