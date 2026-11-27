// Formulas in a Markdown document take input by every path as the formula rows do, and what is typed stays in the file
// (2026-11-26): a toolbar tile or the Greek hotkey in a script and in an accent box (the tile removed the \hat{} box: the
// click took the keyboard, and the formula's blur dropped the empty box), \text picked from the suggestions (it went in
// empty and what followed was math), a function name's script (sin^2x wrote \sin^{2x}), and raw LaTeX typed after Esc
// when a click elsewhere closes the formula (it was dropped: only a command being typed was kept).
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
// the app's primary modifier (Command in the macOS app, run from apps/macos; Ctrl in the Windows app)
const PRIMARY = /[\\/]macos$/.test(process.cwd()) ? 4 : 2;
const SPECIAL = { Enter: ["Enter", 13], Escape: ["Escape", 27], ArrowRight: ["ArrowRight", 39] };

const session = (run) => withAppBrowser(async ({ baseUrl, client }) => {
  const evaluate = async (expression) => {
    const result = await client.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  for (let tries = 0; tries < 300 && !String(await evaluate("location.href")).startsWith(baseUrl); tries += 1) await sleep(50);
  const key = async (value, code, vk, modifiers = 0) => {
    const common = { key: value, code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk, modifiers };
    const text = value.length === 1 && (modifiers === 0 || modifiers === 8) ? { text: value, unmodifiedText: value } : {};
    await client.send("Input.dispatchKeyEvent", { type: value.length === 1 ? "keyDown" : "rawKeyDown", ...common, ...text });
    await client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
    await sleep(60);
  };
  const type = async (text) => {
    for (const ch of text) {
      if (/[a-z]/i.test(ch)) await key(ch, "Key" + ch.toUpperCase(), ch.toUpperCase().charCodeAt(0), /[A-Z]/.test(ch) ? 8 : 0);
      else if (ch === " ") await key(" ", "Space", 32);
      else if (ch === "\\") await key("\\", "Backslash", 220);
      else await key(ch, "", 0, /[$^_+={}]/.test(ch) ? 8 : 0);
    }
  };
  const press = (name) => key(name, ...SPECIAL[name]);
  const click = async (point) => {
    for (const t of ["mousePressed", "mouseReleased"]) await client.send("Input.dispatchMouseEvent", { type: t, ...point, button: "left", clickCount: 1 });
    await sleep(300);
  };
  const clickSelector = async (selector) => {
    const point = await evaluate(`(() => { const n = document.querySelector(${JSON.stringify(selector)}); if (!n) return null; n.scrollIntoView({ block: "nearest" }); const r = n.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; })()`);
    assert.ok(point, `${selector} on the page`);
    await click(point);
  };
  await evaluate(`(() => {
    for (const k of ["visualtex.onboarding.v3.completed", "visualtex.office.macos.first-run.v1.completed", "visualtex.onboarding.macos.desktop.v1.2.0.completed", "visualtex.office.macos.native-first-run.v1.2.0.completed"]) localStorage.setItem(k, "true");
    localStorage.setItem("visualtex.document.tutorial-shown.v1", "1");
    localStorage.setItem("visualtex.workspace-content.v1", JSON.stringify({ state: { content: "document" }, version: 0 }));
    localStorage.setItem("visualtex.document.autosave.v1", JSON.stringify({ doc: { type: "doc", content: [
      { type: "paragraph", content: [{ type: "text", text: "first line" }] }, { type: "paragraph" } ] } }));
  })()`);
  await client.send("Page.reload", { ignoreCache: true });
  for (let t = 0; t < 200 && !(await evaluate(`Boolean(document.querySelector(".vtx-document p")?.getBoundingClientRect().width)`)); t += 1) await sleep(50);
  await sleep(600);
  const line = (index) => evaluate(`(() => { const p = document.querySelectorAll(".vtx-document p")[${index}]; const r = p.getBoundingClientRect(); return { x: r.left + 4, y: r.top + r.height / 2 }; })()`);
  await click(await line(1));
  // the document's file (the browser library keeps it in localStorage), after the formula is left and the save is due
  const file = async () => {
    await click(await line(0));
    await sleep(1300);
    return evaluate(`(() => {
      const index = JSON.parse(localStorage.getItem("visualtex.document.files.v1") ?? "{}");
      const doc = (index.documents ?? []).filter((d) => d.trashed === null).sort((a, b) => b.modified - a.modified)[0];
      if (!doc) return null;
      const stored = JSON.parse(localStorage.getItem("visualtex.document.file." + doc.id));
      return new TextDecoder().decode(Uint8Array.from(atob(stored.base64), (c) => c.charCodeAt(0)));
    })()`);
  };
  await run({ type, press, key, clickSelector, file });
}, { windowSize: "1100,900" });

const tile = (t) => t.clickSelector('[data-command-id="alpha"]');
const hotkey = async (t) => { await t.key("g", "KeyG", 71, PRIMARY); await t.type("a"); };
const cases = [
  { name: "toolbar α in a superscript", steps: async (t) => { await t.type("x^"); await tile(t); await t.type("1"); }, line: "$x^{\\alpha}1$" },
  { name: "Greek hotkey in a superscript", steps: async (t) => { await t.type("x^"); await hotkey(t); await t.type("1"); }, line: "$x^{\\alpha}1$" },
  { name: "toolbar α in an accent box", steps: async (t) => { await t.type("\\hat"); await sleep(300); await t.press("Enter"); await tile(t); await t.type("1"); }, line: "$\\hat{\\alpha}1$" },
  { name: "Greek hotkey in an accent box", steps: async (t) => { await t.type("\\hat"); await sleep(300); await t.press("Enter"); await hotkey(t); await t.type("1"); }, line: "$\\hat{\\alpha}1$" },
  { name: "\\text picked", steps: async (t) => { await t.type("a=\\text"); await sleep(300); await t.press("Enter"); await t.type("hi x"); await t.press("ArrowRight"); await t.type("+1"); }, line: "$a=\\text{hi x}+1$" },
  { name: "a function name's script", steps: async (t) => { await t.type("sin^2x"); }, line: "$\\sin^2x$" },
  { name: "raw LaTeX after Esc, then a click", steps: async (t) => { await t.type("x"); await t.press("Escape"); await sleep(300); await t.type("+y"); }, line: "$x+y$" },
];
for (const test of cases) {
  await session(async (t) => {
    await t.type("$$");
    await sleep(500);
    await test.steps(t);
    await sleep(300);
    const text = await t.file();
    console.log(`${test.name}: ${JSON.stringify(text)}`);
    assert.equal(text?.split("\n")[1], test.line, test.name);
  });
}
console.log("document formula input paths: passed");
