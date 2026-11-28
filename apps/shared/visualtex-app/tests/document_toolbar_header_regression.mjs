// Document mode's toolbar sits in the app header row (2026-11-28, the user: no row of its own, more room for the
// document): right after the mode switch, the document starting under the header. As the window narrows its labels go
// first (the paragraph's last), and only when even its icons do not fit does it take a row of its own under the header
// (labels back). Its buttons still act on the document from there, and the document keeps the keyboard.
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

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
      { type: "paragraph", content: [{ type: "text", text: "entropy grows" }] } ] } }));
  })()`);
  await client.send("Page.reload", { ignoreCache: true });
  for (let t = 0; t < 200 && !(await evaluate(`Boolean(document.querySelector(".vtx-document p")?.getBoundingClientRect().width)`)); t += 1) await sleep(50);
  await sleep(600);
  await evaluate(`document.querySelector(".office-first-run-dialog footer .secondary-button")?.click()`);

  const measure = () => evaluate(`(() => {
    const header = document.querySelector(".app-header");
    const slot = header.querySelector(":scope > .document-toolbar-slot");
    const toolbar = document.querySelector(".document-top-toolbar");
    const box = (node) => node.getBoundingClientRect();
    const shown = (node) => { const r = box(node); return r.width > 1 && getComputedStyle(node).display !== "none"; };
    const labels = [...(toolbar?.querySelectorAll(".header-menu-label") ?? [])].filter(shown).map((node) => node.textContent);
    return {
      level: (header.dataset.vtCollapse || "").split(" ").filter(Boolean).length,
      inSlot: Boolean(slot && toolbar && slot.contains(toolbar)),
      headerTop: box(header).top, headerBottom: box(header).bottom,
      slotTop: slot ? box(slot).top : null, slotBottom: slot ? box(slot).bottom : null,
      switchRight: box(header.querySelector(".workspace-content-switch")).right,
      slotLeft: slot ? box(slot).left : null,
      actionsLeft: box(header.querySelector(".header-actions")).left,
      docTop: box(document.querySelector(".vtx-document-main")).top,
      overflow: header.scrollWidth > header.clientWidth + 1,
      labels,
    };
  })()`);
  const resize = async (width, height) => {
    await client.send("Emulation.setDeviceMetricsOverride", { width, height, deviceScaleFactor: 1, mobile: false });
    await sleep(600);
  };

  // wide: one header row; every label; the document right under the header
  await resize(1280, 820);
  const wide = await measure();
  console.log("1280:", JSON.stringify(wide));
  assert.ok(wide.inSlot, "the toolbar is in the header");
  assert.ok(wide.headerBottom - wide.headerTop <= 53, "one header row");
  assert.ok(wide.slotLeft >= wide.switchRight && wide.slotLeft - wide.switchRight < 24, "right after the mode switch");
  assert.ok(Math.abs(wide.docTop - wide.headerBottom) <= 2, "the document starts under the header");
  assert.deepEqual(wide.labels, ["正文", "列表", "对齐", "插入", "页面"], "every label");
  assert.ok(!wide.overflow, "nothing overflows");

  // narrower: still one row, the labels going (the paragraph's last)
  await resize(1000, 720);
  const middle = await measure();
  console.log("1000:", JSON.stringify(middle));
  assert.ok(middle.headerBottom - middle.headerTop <= 53, "still one header row");
  assert.ok(middle.labels.length < 5, "labels go first");
  assert.ok(!middle.overflow && middle.slotLeft < middle.actionsLeft, "nothing overlaps");

  // narrow: a row of its own under the header, labels back, nothing overflowing
  await resize(820, 640);
  const narrow = await measure();
  console.log("820:", JSON.stringify(narrow));
  assert.ok(narrow.level >= 6, "the toolbar's own row");
  assert.ok(narrow.slotTop >= narrow.headerTop + 40, "under the first header row");
  assert.ok(Math.abs(narrow.docTop - narrow.headerBottom) <= 2, "the document under it");
  assert.equal(narrow.labels.length, 5, "labels back on its own row");
  assert.ok(!narrow.overflow, "nothing overflows");

  // from the header, Bold acts on the selected word and the document keeps the keyboard
  await resize(1280, 820);
  const word = await evaluate(`(() => { const p = document.querySelector(".vtx-document p"); const range = document.createRange(); const text = p.firstChild; const r = (range.setStart(text, 0), range.setEnd(text, 7), range.getBoundingClientRect()); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; })()`);
  await client.send("Input.dispatchMouseEvent", { type: "mousePressed", x: word.x, y: word.y, button: "left", clickCount: 1 });
  await client.send("Input.dispatchMouseEvent", { type: "mouseReleased", x: word.x, y: word.y, button: "left", clickCount: 1 });
  await client.send("Input.dispatchMouseEvent", { type: "mousePressed", x: word.x, y: word.y, button: "left", clickCount: 2 });
  await client.send("Input.dispatchMouseEvent", { type: "mouseReleased", x: word.x, y: word.y, button: "left", clickCount: 2 });
  await sleep(300);
  const bold = await evaluate(`(() => { const b = [...document.querySelectorAll(".document-top-toolbar button")].find((n) => (n.getAttribute("aria-label") || n.title || "").startsWith("加粗")); const r = b.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; })()`);
  await client.send("Input.dispatchMouseEvent", { type: "mousePressed", x: bold.x, y: bold.y, button: "left", clickCount: 1 });
  await client.send("Input.dispatchMouseEvent", { type: "mouseReleased", x: bold.x, y: bold.y, button: "left", clickCount: 1 });
  await sleep(400);
  const after = await evaluate(`({ strong: document.querySelector(".vtx-document p .md-strong:not(.md-mark)")?.textContent ?? document.querySelector(".vtx-document p").innerHTML.slice(0, 200), focus: Boolean(document.activeElement?.closest(".ProseMirror")) })`);
  console.log("bold from the header:", JSON.stringify(after));
  assert.equal(after.strong, "entropy", "the word is bold");
  assert.ok(after.focus, "the document keeps the keyboard");
}, { windowSize: "1280,820" });

console.log("document toolbar in the header row: passed");
