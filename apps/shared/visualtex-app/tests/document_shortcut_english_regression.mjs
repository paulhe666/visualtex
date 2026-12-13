// The formula input method's shortcut pressed while the main window's document has the keyboard (the backend's event
// visualtex-formula-shortcut, documentFormulaShortcut.ts): the formula opens at the caret. The input method follows the
// caret (documentFormulaShortcut.ts followFormulaInputMethod): going into a formula asks the backend for English
// (anywhere_own_formula_input english true), going back to the body text for Chinese (english false), whichever way the
// formula was entered (the shortcut, "$$", an arrow), every time; the window getting the keyboard back counts as going
// there. With no system-wide shortcut taking them first, the same keys pressed in the window do the same; the shortcut
// can be removed in Settings, and a chord another program holds is reported in plain words with the shortcut that stays.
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
      if (command === "document_library_read") return { entry, base64: btoa("first line\\n\\nsecond line\\n"), memory: null, fingerprint: "1", dir: "/docs", assets: [] };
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
  await run({ evaluate, key, clickEndOf, state, shortcut, chord });
}, { windowSize: "1100,900" });

// the calls since `mark` (the body text the clicks put the caret in may already have asked for Chinese)
const since = (state, mark) => state.calls.slice(mark);

// the inline shortcut: English when the formula opens, Chinese after Right leaves it
await session(async (t) => {
  await t.clickEndOf(0);
  const before = await t.state();
  assert.ok(before.listening, `the document listens for the shortcut (${JSON.stringify(before)})`);
  const mark = before.calls.length;
  await t.shortcut(false);
  const opened = await t.state();
  console.log("inline shortcut:", JSON.stringify(opened));
  assert.equal(opened.open, 1, "the formula opened");
  assert.equal(opened.inline, 1, "an inline formula");
  assert.deepEqual(since(opened, mark), ["english"], "English asked for");
  await t.key("ArrowRight", "ArrowRight", 39);
  await sleep(500);
  const left = await t.state();
  console.log("after Right:", JSON.stringify(left));
  assert.equal(left.open, 0, "the formula was left");
  assert.deepEqual(since(left, mark), ["english", "back"], "Chinese asked for in the body text");
});

// the display shortcut, then the window loses the keyboard (nothing switched) and gets it back (English again: the
// caret is in the formula)
await session(async (t) => {
  await t.clickEndOf(0);
  const mark = (await t.state()).calls.length;
  await t.shortcut(true);
  const opened = await t.state();
  console.log("display shortcut:", JSON.stringify(opened));
  assert.equal(opened.display, 1, "a display formula");
  assert.deepEqual(since(opened, mark), ["english"], "English asked for");
  await t.evaluate(`document.hasFocus = () => false; window.dispatchEvent(new Event("blur"))`);
  await sleep(300);
  const blurred = await t.state();
  console.log("after blur:", JSON.stringify(blurred));
  assert.deepEqual(since(blurred, mark), ["english"], "nothing switched while the window does not have the keyboard");
  await t.evaluate(`document.hasFocus = () => true; window.dispatchEvent(new Event("focus"))`);
  await sleep(300);
  const back = await t.state();
  console.log("after focus:", JSON.stringify(back));
  assert.deepEqual(since(back, mark), ["english", "english"], "English again with the keyboard back in the formula");
});

// a formula typed with "$$" is typed in English too; leaving it asks for Chinese, and going back into it with an arrow
// asks for English again (each time, not only the first); the shortcut in the open formula makes no second one
await session(async (t) => {
  await t.clickEndOf(0);
  const mark = (await t.state()).calls.length;
  for (let i = 0; i < 2; i += 1) await t.key("$", "Digit4", 52, 8);
  await sleep(900);
  const typed = await t.state();
  console.log("typed $$:", JSON.stringify(typed));
  assert.equal(typed.open, 1, "the typed formula opened");
  assert.deepEqual(since(typed, mark), ["english"], "English for a formula typed with dollars");
  await t.shortcut(false);
  const again = await t.state();
  assert.equal(again.inline, 1, "no second formula");
  await t.key("x", "KeyX", 88);
  await t.key("ArrowRight", "ArrowRight", 39);
  await sleep(500);
  const left = await t.state();
  console.log("after Right:", JSON.stringify(left));
  assert.equal(left.open, 0, "the formula was left");
  await t.key("ArrowLeft", "ArrowLeft", 37);
  await sleep(500);
  const reentered = await t.state();
  console.log("after Left:", JSON.stringify(reentered));
  assert.equal(reentered.open, 1, "the formula entered again");
  await t.key("ArrowRight", "ArrowRight", 39);
  await sleep(500);
  const leftAgain = await t.state();
  console.log("after Right again:", JSON.stringify(leftAgain));
  assert.deepEqual(since(leftAgain, mark), ["english", "back", "english", "back"], "English in the formula, Chinese in the body text, every time");
});

// the keys themselves (no system-wide shortcut took them): Ctrl+Alt+M an inline formula, Ctrl+Alt+Shift+M a display one
await session(async (t) => {
  await t.clickEndOf(0);
  await t.chord("KeyM", 77, 3);
  const inline = await t.state();
  console.log("Ctrl+Alt+M pressed:", JSON.stringify(inline));
  assert.equal(inline.inline, 1, "an inline formula from the keys");
  assert.equal(inline.open, 1, "opened for typing");
  await t.key("ArrowRight", "ArrowRight", 39);
  await sleep(500);
  await t.clickEndOf(1);
  await t.chord("KeyM", 77, 11);
  const display = await t.state();
  console.log("Ctrl+Alt+Shift+M pressed:", JSON.stringify(display));
  assert.equal(display.display, 1, "a display formula from the keys");
  const sent = await t.evaluate("window.__hotkeys.slice()");
  assert.deepEqual(sent.slice(0, 2).sort(), [["anywhere-open-display", "KeyM"], ["anywhere-toggle", "KeyM"]], "both shortcuts sent at start");
});

// the shortcut removed: the page tells the backend (null) and the keys do nothing
await session(async (t) => {
  const sent = await t.evaluate("window.__hotkeys.slice()");
  assert.ok(sent.some(([action, code]) => action === "anywhere-toggle" && code === null), `removal sent at start (${JSON.stringify(sent)})`);
  await t.clickEndOf(0);
  await t.chord("KeyM", 77, 3);
  const after = await t.state();
  console.log("removed, Ctrl+Alt+M pressed:", JSON.stringify(after));
  assert.equal(after.inline + after.display, 0, "no formula");
}, { bindings: { "anywhere-toggle": null } });

// Settings: the shortcut has a delete button; restoring the default another program holds says so and keeps Ctrl+Alt+F1
await session(async (t) => {
  await t.evaluate(`document.querySelector(".settings-toggle").click()`);
  await sleep(400);
  await t.evaluate(`document.querySelector('[data-settings-page="shortcuts"]').click()`);
  await sleep(300);
  await t.evaluate(`document.querySelector('[data-shortcut-tab="global"]').click()`);
  await sleep(300);
  const row = `document.querySelector('[data-anywhere-shortcut="anywhere-toggle"]')`;
  const before = await t.evaluate(`({ text: ${row}.querySelector("kbd")?.textContent, buttons: [...${row}.querySelectorAll("button")].map((b) => b.title) })`);
  console.log("toggle row:", JSON.stringify(before));
  assert.ok(before.buttons.includes("清除快捷键"), "a delete button");
  assert.ok(before.buttons.includes("恢复默认"), "a restore button (Ctrl+Alt+F1 is not the default)");
  await t.evaluate(`[...${row}.querySelectorAll("button")].find((b) => b.title === "恢复默认").click()`);
  await sleep(400);
  const refused = await t.evaluate(`({ message: document.querySelector("[data-anywhere-shortcut-message]")?.textContent, text: ${row}.querySelector("kbd")?.textContent })`);
  console.log("restore refused:", JSON.stringify(refused));
  assert.equal(refused.message, "Ctrl+Alt+M 已被其他程序占用，仍使用 Ctrl+Alt+F1。", "plain refusal");
  assert.equal(refused.text, before.text, "the shortcut stays");
  await t.evaluate(`[...${row}.querySelectorAll("button")].find((b) => b.title === "清除快捷键").click()`);
  await sleep(400);
  const cleared = await t.evaluate(`({ sent: window.__hotkeys.at(-1), unset: ${row}.querySelector(".office-hotkey-unassigned")?.textContent })`);
  console.log("cleared:", JSON.stringify(cleared));
  assert.deepEqual(cleared.sent, ["anywhere-toggle", null], "removal sent");
  assert.equal(cleared.unset, "未设置", "shown as not set");
}, { mTaken: true, bindings: { "anywhere-toggle": { code: "F1", key: "F1", ctrlKey: true, altKey: true, shiftKey: false, metaKey: false } } });

console.log("the input method follows the caret: English in formulas, Chinese in the body text; keys, removal and refusal: passed");
