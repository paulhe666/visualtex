// The slash menu's headings in a Markdown document (2026-11-26): a line is a heading exactly while its text starts
// with "#" (sourceMarkdown.ts), and the menu's heading items only changed the block type, which turned back into body
// text at once: clicked or chosen with Enter, they did nothing. They write the "#" prefix now; the unnumbered heading
// adds Pandoc's " {-}" after the text.
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const KEYS = { "/": ["Slash", 191, 0], Enter: ["Enter", 13, 0], End: ["End", 35, 0] };

const session = (run) => withAppBrowser(async ({ baseUrl, client }) => {
  const evaluate = async (expression) => {
    const result = await client.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  for (let tries = 0; tries < 300 && !String(await evaluate("location.href")).startsWith(baseUrl); tries += 1) await sleep(50);
  const key = async (value, code, vk, modifiers = 0) => {
    const common = { key: value, code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk, modifiers };
    const text = value.length === 1 ? { text: value, unmodifiedText: value } : {};
    await client.send("Input.dispatchKeyEvent", { type: value.length === 1 ? "keyDown" : "rawKeyDown", ...common, ...text });
    await client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
    await sleep(60);
  };
  const type = async (text) => {
    for (const ch of text) {
      if (KEYS[ch]) await key(ch, ...KEYS[ch]);
      else if (/[a-z]/.test(ch)) await key(ch, "Key" + ch.toUpperCase(), ch.toUpperCase().charCodeAt(0));
      else if (/[A-Z]/.test(ch)) await key(ch, "Key" + ch, ch.charCodeAt(0), 8);
      else throw new Error("no key for " + ch);
    }
  };
  const press = (name) => key(name, ...KEYS[name]);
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
  // the caret in the empty second line
  const at = await evaluate(`(() => { const p = document.querySelectorAll(".vtx-document p")[1]; const r = p.getBoundingClientRect(); return { x: r.left + 4, y: r.top + r.height / 2 }; })()`);
  for (const t of ["mousePressed", "mouseReleased"]) await client.send("Input.dispatchMouseEvent", { type: t, x: at.x, y: at.y, button: "left", clickCount: 1 });
  await sleep(300);
  const clickItem = async (label) => {
    const point = await evaluate(`(() => {
      const item = [...document.querySelectorAll("[role=option]")].find((n) => n.textContent.includes(${JSON.stringify(label)}));
      if (!item) return null;
      const r = item.getBoundingClientRect();
      return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
    })()`);
    assert.ok(point, `the menu offers ${label}`);
    for (const t of ["mousePressed", "mouseReleased"]) await client.send("Input.dispatchMouseEvent", { type: t, x: point.x, y: point.y, button: "left", clickCount: 1 });
    await sleep(300);
  };
  const lineNow = () => evaluate(`(() => {
    const block = window.getSelection()?.anchorNode?.parentElement?.closest(".vtx-document h1, .vtx-document h2, .vtx-document h3, .vtx-document p");
    return block ? { tag: block.tagName, text: block.textContent, unnumbered: block.hasAttribute("data-unnumbered") } : null;
  })()`);
  await run({ type, press, clickItem, lineNow });
}, { windowSize: "1100,900" });

const cases = [
  { name: "Heading 1 by Enter", choose: (t) => t.press("Enter"), tag: "H1", text: "# Title" },
  { name: "Heading 1 by click", choose: (t) => t.clickItem("一级标题"), tag: "H1", text: "# Title" },
  { name: "Heading 2 by click", choose: (t) => t.clickItem("二级标题"), tag: "H2", text: "## Title" },
  { name: "Heading 3 by click", choose: (t) => t.clickItem("三级标题"), tag: "H3", text: "### Title" },
  { name: "unnumbered heading", query: "wbh", choose: (t) => t.press("Enter"), tag: "H1", text: "# Title {-}", unnumbered: true },
];
for (const test of cases) {
  await session(async (t) => {
    await t.type("/" + (test.query ?? ""));
    await sleep(500);
    await test.choose(t);
    await t.type("Title");
    await sleep(400);
    const line = await t.lineNow();
    console.log(`${test.name}: ${JSON.stringify(line)}`);
    assert.equal(line?.tag, test.tag, `${test.name}: the line is a heading`);
    assert.equal(line?.text, test.text, `${test.name}: its Markdown`);
    if (test.unnumbered) assert.equal(line?.unnumbered, true, `${test.name}: unnumbered`);
  });
}
console.log("slash menu headings: passed");
