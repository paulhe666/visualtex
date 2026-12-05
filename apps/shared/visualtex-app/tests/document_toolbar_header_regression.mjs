// Document mode's toolbar sits in the app header row (2026-11-28, the user: no row of its own, more room for the
// document): right after the mode switch, the document starting under the header. The header stays one row at every
// width (the user: when it does not fit, icons only): labels go first (the paragraph's last), then the menus' ▾, then
// undo/redo and zoom, and last B I U S and the colours fold into one 格式 menu. Its buttons still act on the document
// from there, and the document keeps the keyboard.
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
      clipped: slot ? slot.scrollWidth > slot.clientWidth + 1 : false,
      formatMenu: shown(header.querySelector('[data-header-menu="doc-format"]')),
      undo: shown(header.querySelector(".edit-actions")),
      libraryButton: shown(header.querySelector(".document-library-toggle")),
      boldButton: [...(toolbar?.querySelectorAll("button") ?? [])].some((n) => (n.getAttribute("aria-label") || "").startsWith("加粗") && shown(n)),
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

  // narrow (the user's window, the Windows and the Mac minimum widths): still one row, icons only, nothing cut off;
  // at the narrowest the format buttons are behind the 格式 menu
  for (const width of [740, 640, 500]) {
    await resize(width, 640);
    const row = await measure();
    console.log(width + ":", JSON.stringify(row));
    assert.ok(row.inSlot && row.headerBottom - row.headerTop <= 53, `${width}: one header row`);
    assert.ok(Math.abs(row.docTop - row.headerBottom) <= 2, `${width}: the document under the header`);
    assert.equal(row.labels.length, 0, `${width}: icons only`);
    assert.ok(!row.overflow && !row.clipped && row.slotLeft < row.actionsLeft, `${width}: nothing overflows`);
    assert.ok(row.formatMenu !== row.boldButton, `${width}: the format buttons or the 格式 menu`);
    assert.ok(row.libraryButton, `${width}: the documents button`);
    if (width === 500) assert.ok(row.formatMenu, "500: the 格式 menu");
    if (width === 740) assert.ok(row.boldButton, "740: the format buttons themselves");
  }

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

  // at 500 the 格式 menu does the same: Italic on the still selected word
  await resize(500, 640);
  const click = async (selector) => {
    const p = await evaluate(`(() => { const r = document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; })()`);
    await client.send("Input.dispatchMouseEvent", { type: "mousePressed", x: p.x, y: p.y, button: "left", clickCount: 1 });
    await client.send("Input.dispatchMouseEvent", { type: "mouseReleased", x: p.x, y: p.y, button: "left", clickCount: 1 });
    await sleep(300);
  };
  await click('[data-header-menu="doc-format"] .header-menu-trigger');
  const boldChecked = await evaluate(`document.querySelector('[data-header-menu-popover="doc-format"] [data-header-menu-item="strong"]')?.getAttribute("aria-checked")`);
  assert.equal(boldChecked, "true", "the menu shows Bold on");
  await click('[data-header-menu-popover="doc-format"] [data-header-menu-item="em"]');
  const italic = await evaluate(`({ em: document.querySelector(".vtx-document p .md-em:not(.md-mark)")?.textContent ?? document.querySelector(".vtx-document p").innerHTML.slice(0, 300), focus: Boolean(document.activeElement?.closest(".ProseMirror")), menu: Boolean(document.querySelector('[data-header-menu-popover="doc-format"]')) })`);
  console.log("italic from the 格式 menu:", JSON.stringify(italic));
  assert.equal(italic.em, "entropy", "the word is italic");
  assert.ok(italic.focus && !italic.menu, "the menu closed, the document keeps the keyboard");

  // the documents button (after ≡) opens and closes the library (2026-11-28: the user could not find it)
  const libraryState = () => evaluate(`({ library: Boolean(document.querySelector(".document-library")), pressed: document.querySelector(".app-header .document-library-toggle").getAttribute("aria-pressed") === "true" })`);
  const before = await libraryState();
  await click(".app-header .document-library-toggle");
  const once = await libraryState();
  await click(".app-header .document-library-toggle");
  const twice = await libraryState();
  console.log("documents button:", JSON.stringify({ before, once, twice }));
  assert.ok(before.library === before.pressed && once.library === once.pressed, "the button shows whether the library is open");
  assert.ok(once.library !== before.library && twice.library === before.library, "each press opens or closes the library");
}, { windowSize: "1280,820" });

console.log("document toolbar in the header row: passed");
