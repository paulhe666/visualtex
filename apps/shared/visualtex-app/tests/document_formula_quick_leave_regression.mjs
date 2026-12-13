// A formula left at once after the caret went into it (a quick click into the body text, a held arrow key passing
// through it): the body text has the keyboard and no formula keeps drawing its caret. The formula's field marks itself
// focused at once and gives its keyboard sink the focus 60 ms later (mathfield-private.ts onFocus); a blur in between was
// lost, and the field kept its caret beside the text typed in the body (2026-12-13).
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

// the page's Tauri side: events in, commands recorded; the backend switches (true) whenever asked to
const STAND_IN = `
(() => {
  const handlers = new Map();
  let next = 1;
  window.__calls = [];
  window.__hotkeys = [];
  window.__listeners = [];
  window.isTauri = true;
  window.__TAURI_INTERNALS__ = {
    metadata: { currentWindow: { label: "main" }, currentWebview: { label: "main", windowLabel: "main" } },
    transformCallback(callback) { const id = next++; handlers.set(id, callback); return id; },
    unregisterCallback(id) { handlers.delete(id); },
    convertFileSrc: (path) => path,
    async invoke(command, args) {
      if (command === "plugin:event|listen") { window.__listeners.push([args.event, args.handler]); return args.handler; }
      if (command === "anywhere_own_formula_input") { window.__calls.push(args.english ? "english" : "back"); return Boolean(args.english); }
      if (command === "anywhere_english_input") return true;
      if (command === "anywhere_configure_hotkey") {
        window.__hotkeys.push([args.action, args.chord ? args.chord.code : null]);
        // another program holds Ctrl+Alt+M (what Windows answers then)
        if (window.__mTaken && args.chord && args.chord.code === "KeyM" && !args.chord.shiftKey) {
          throw "Windows refused the shortcut Ctrl+Alt+M (another program may use it): Hot key is already registered. (0x80070581)";
        }
        return args.chord ? "set" : "";
      }
      // the document library: one Markdown file, the two lines the tests type in
      const entry = { id: "Notes.md", title: "Notes", folder: null, created: 1, modified: 1, trashed: null, path: "/docs/Notes.md", kind: "markdown", outside: false };
      if (command === "document_library_migration") return { version: 1, finished: 1, documents: {}, reported: true };
      if (command === "document_library_list") return { root: "/docs", folders: [], documents: [entry], recent: [] };
      if (command === "document_library_read") return { entry, base64: btoa("first line $x^2$ end\\n\\n$$\\na^2+b^2=c^2\\n$$\\n\\nsecond line\\n"), memory: null, fingerprint: "1", dir: "/docs", assets: [] };
      if (command === "document_library_save") return { status: "saved", entry, fingerprint: "1" };
      return null;
    },
  };
  window.__TAURI_EVENT_PLUGIN_INTERNALS__ = { unregisterListener() {} };
  window.__emit = (event, payload) => { for (const [name, id] of window.__listeners) if (name === event) handlers.get(id)?.({ event, id, payload }); };
})();
`;

const session = (run, { bindings = null, mTaken = false } = {}) => withAppBrowser(async ({ baseUrl, client }) => {
  const evaluate = async (expression) => {
    const result = await client.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  await client.send("Page.addScriptToEvaluateOnNewDocument", { source: STAND_IN + (mTaken ? "window.__mTaken = true;" : "") });
  for (let tries = 0; tries < 300 && !String(await evaluate("location.href")).startsWith(baseUrl); tries += 1) await sleep(50);
  await evaluate(`(() => {
    for (const k of ["visualtex.onboarding.v3.completed", "visualtex.office.macos.first-run.v1.completed", "visualtex.onboarding.macos.desktop.v1.2.0.completed", "visualtex.office.macos.native-first-run.v1.2.0.completed"]) localStorage.setItem(k, "true");
    localStorage.setItem("visualtex.document.tutorial-shown.v1", "1");
    ${bindings ? `localStorage.setItem("visualtex-anywhere-hotkeys-v1", ${JSON.stringify(JSON.stringify({ state: { bindings }, version: 0 }))});` : `localStorage.removeItem("visualtex-anywhere-hotkeys-v1");`}
    localStorage.setItem("visualtex.workspace-content.v1", JSON.stringify({ state: { content: "document" }, version: 0 }));
    localStorage.setItem("visualtex.document.autosave.v1", JSON.stringify({ doc: { type: "doc", content: [
      { type: "paragraph", content: [{ type: "text", text: "first line" }] },
      { type: "paragraph", content: [{ type: "text", text: "second line" }] } ] } }));
  })()`);
  await client.send("Page.reload", { ignoreCache: true });
  await sleep(800);
  for (let t = 0; t < 200 && !(await evaluate(`Boolean(document.querySelector(".vtx-document p")?.getBoundingClientRect().width)`)); t += 1) await sleep(50);
  await sleep(500);
  // (the stand-in has no Office add-ins: the Office prompt that offers to install them is put off)
  await evaluate(`document.querySelector(".office-first-run-dialog footer .secondary-button")?.click()`);
  await sleep(300);
  const key = async (value, code, vk, modifiers = 0) => {
    const common = { key: value, code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk, modifiers };
    const text = value.length === 1 ? { text: value, unmodifiedText: value } : {};
    await client.send("Input.dispatchKeyEvent", { type: value.length === 1 ? "keyDown" : "rawKeyDown", ...common, ...text });
    await client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
    await sleep(80);
  };
  const clickEndOf = async (index) => {
    const at = await evaluate(`(() => { const p = document.querySelectorAll(".vtx-document p")[${index}]; const r = p.getBoundingClientRect(); return { x: r.right - 4, y: r.top + r.height / 2 }; })()`);
    for (const type of ["mousePressed", "mouseReleased"]) await client.send("Input.dispatchMouseEvent", { type, x: at.x, y: at.y, button: "left", clickCount: 1 });
    await sleep(300);
    await key("End", "End", 35);
  };
  const state = () => evaluate(`({ calls: window.__calls.slice(), open: document.querySelectorAll(".vtx-document .is-open").length,
    inline: document.querySelectorAll(".vtx-document .vtx-math-inline").length, display: document.querySelectorAll(".vtx-document .vtx-math-display").length,
    listening: window.__listeners.some(([name]) => name === "visualtex-formula-shortcut") })`);
  const shortcut = async (display) => {
    await evaluate(`window.__emit("visualtex-formula-shortcut", { display: ${display} })`);
    await sleep(900);
  };
  // a chord as the window sees it (no backend event): modifiers Alt 1, Ctrl 2, Shift 8
  const chord = async (code, vk, modifiers) => {
    const common = { key: code.slice(3).toLowerCase(), code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk, modifiers };
    await client.send("Input.dispatchKeyEvent", { type: "rawKeyDown", ...common });
    await client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
    await sleep(900);
  };
  await run({ evaluate, key, clickEndOf, state, shortcut, chord, client });
}, { windowSize: "1100,900" });


// fast clicks: no wait between leaving and entering (a human's quick click, a key repeat)
const caretCheck = `(() => {
  const fields = [...document.querySelectorAll(".vtx-document math-field")];
  const focused = fields.filter((f) => f.shadowRoot?.querySelector(".ML__focused")).length;
  const kernelFocused = fields.filter((f) => f.hasFocus?.()).length;
  const a = document.activeElement;
  return { fields: fields.length, focused, kernelFocused, open: document.querySelectorAll(".vtx-document .is-open").length, active: a ? a.tagName + "." + (a.className || "") : null };
})()`;
const results = [];
for (const gap of [0, 10, 30, 50, 200]) {
  await session(async (t) => {
        await t.clickEndOf(0);
    await t.shortcut(true);
    await t.key("x", "KeyX", 88);
    await t.key("ArrowDown", "ArrowDown", 40);
    await sleep(400);
    const display = await t.evaluate(`(() => { const r = document.querySelector(".vtx-document .vtx-math-display").getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; })()`);
    const p2 = await t.evaluate(`(() => { const ps = document.querySelectorAll(".vtx-document p"); const r = ps[ps.length - 1].getBoundingClientRect(); return { x: r.right - 4, y: r.top + r.height / 2 }; })()`);
    console.log("before:", JSON.stringify(await t.evaluate(caretCheck)));
    for (let round = 0; round < 5; round++) {
      for (const type of ["mousePressed", "mouseReleased"]) await t.client.send("Input.dispatchMouseEvent", { type, x: display.x, y: display.y, button: "left", clickCount: 1 });
      if (gap) await sleep(gap);
      for (const type of ["mousePressed", "mouseReleased"]) await t.client.send("Input.dispatchMouseEvent", { type, x: p2.x, y: p2.y, button: "left", clickCount: 1 });
      await sleep(400);
    }
    await sleep(600);
    const state = await t.evaluate(caretCheck);
    results.push({ gap, ...state });
    console.log(`gap ${gap} ms:`, JSON.stringify(state));
  });
}
for (const result of results) {
  assert.equal(result.focused + result.kernelFocused, 0, `left ${result.gap} ms after entering it, a formula still counts itself focused (${JSON.stringify(result)})`);
  assert.match(result.active ?? "", /ProseMirror/, `the body text has the keyboard (${JSON.stringify(result)})`);
}
console.log("a formula left at once keeps no caret: passed");
