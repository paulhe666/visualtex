// Format templates in the built app in a browser: the format of a document is saved under a name from the Page menu,
// a new document made with it is empty and has that format (in its memory, not in its file), the default template is
// what Ctrl+N gives, a template applied to a document changes its format and not its text (one undo step), a deleted
// default falls back to the built-in format, and without templates New makes a document at once as before.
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
  const until = async (expression, what) => {
    for (let tries = 0; tries < 160; tries += 1) {
      if (await evaluate(expression)) return;
      await sleep(50);
    }
    assert.fail(`timed out: ${what}`);
  };
  const click = async (selector, what = selector) => {
    await until(`Boolean(document.querySelector(${JSON.stringify(selector)}))`, what);
    await evaluate(`document.querySelector(${JSON.stringify(selector)}).click()`);
  };
  const clickText = async (selector, text) => {
    const find = `[...document.querySelectorAll(${JSON.stringify(selector)})].find((n) => n.textContent.trim() === ${JSON.stringify(text)})`;
    await until(`Boolean(${find})`, `${selector} "${text}"`);
    await evaluate(`${find}.click()`);
  };
  const files = () => evaluate(`Object.fromEntries(Object.keys(localStorage).filter((k) => k.startsWith("visualtex.document.file.")).map((k) => { const s = JSON.parse(localStorage.getItem(k)); return [k.slice(24), { text: new TextDecoder().decode(Uint8Array.from(atob(s.base64), (c) => c.charCodeAt(0))), memory: s.memory ?? "" }]; }))`);
  const current = () => evaluate(`document.querySelector(".document-library-item.is-current .document-library-item-name")?.textContent ?? null`);
  const count = () => evaluate(`document.querySelectorAll(".document-library-item:not(.is-trashed)").length`);
  const newButton = `.document-library-head .document-library-icon`;
  const page = async (panel) => {
    await click(`[data-header-menu="doc-page"] .header-menu-trigger`);
    await click(`[data-header-menu-item="${panel}"]`);
    await until(`Boolean(document.querySelector('[data-header-menu-panel="${panel}"]'))`, panel);
  };
  const closeMenu = async () => {
    await click(`[data-header-menu="doc-page"] .header-menu-trigger`);
    await until(`!document.querySelector(".header-menu-popover")`, "the menu closed");
  };
  // the new document `make` gives: its name, once it is open
  const made = async (make) => {
    const [before, n] = [await current(), await count()];
    await make();
    await until(`document.querySelectorAll(".document-library-item:not(.is-trashed)").length === ${n + 1}`, "the new document listed");
    await until(`document.querySelector(".document-library-item.is-current .document-library-item-name")?.textContent !== ${JSON.stringify(before)}`, "the new document open");
    return current();
  };
  const ctrlN = () => evaluate(`window.dispatchEvent(new Event("visualtex-document-new-request"))`);
  const start = async () => {
    await evaluate(`window.beforeReload = true`);
    await client.send("Page.reload", { ignoreCache: true });
    await until(`!window.beforeReload && Boolean(document.querySelector(".document-library-item.is-current")) && Boolean(document.querySelector(".vtx-document"))`, "document mode");
  };

  await evaluate(`(() => {
    localStorage.clear();
    for (const k of ["visualtex.onboarding.v3.completed", "visualtex.office.macos.first-run.v1.completed", "visualtex.onboarding.macos.desktop.v1.2.0.completed", "visualtex.office.macos.native-first-run.v1.2.0.completed"]) localStorage.setItem(k, "true");
    localStorage.setItem("visualtex.document.tutorial-shown.v1", "1");
    localStorage.setItem("visualtex.workspace-content.v1", JSON.stringify({ state: { content: "document" }, version: 0 }));
    localStorage.setItem("visualtex.document-library.v1", JSON.stringify({ state: { open: true, lastId: null, collapsed: [] }, version: 0 }));
  })()`);
  await start();

  // ---- without templates, New makes a document at once
  const first = await made(() => evaluate(`document.querySelector(${JSON.stringify(newButton)}).click()`));
  assert.equal(await evaluate(`Boolean(document.querySelector(".document-library-menu"))`), false);
  assert.deepEqual((await files())[`${first}.md`], { text: "", memory: "" });

  // ---- this document's format, saved as a template
  await evaluate(`document.querySelector(".vtx-document").focus()`);
  await client.send("Input.insertText", { text: "my own text" });
  await page("page-setup");
  await clickText(".document-page-setup .document-menu-item", "B5");
  await clickText(".document-page-setup .document-menu-item", "1.5");
  await closeMenu();
  await page("templates");
  await evaluate(`document.querySelector(".document-template-save input").focus()`);
  await client.send("Input.insertText", { text: "论文" });
  await click(".document-template-save .document-menu-item");
  await until(`document.querySelectorAll(".document-template-row").length === 2`, "the template listed");
  assert.deepEqual(await evaluate(`[...document.querySelectorAll(".document-template-row .document-menu-item")].map((n) => [n.textContent, n.classList.contains("is-current")])`), [["内置格式", false], ["论文", true]]);
  await closeMenu();
  await until(`JSON.parse(localStorage.getItem("visualtex.document.file.${first}.md")).memory?.includes("b5")`, "the document saved");
  assert.equal((await files())[`${first}.md`].text.trim(), "my own text");

  // ---- New asks which format; the new document has it and none of the text
  const second = await made(async () => {
    await click(newButton);
    await clickText(".document-library-menu-item", "论文");
  });
  const file = (await files())[`${second}.md`];
  assert.equal(file.text.trim(), "");
  assert.match(file.memory, /"paper":\s*"b5"/);
  assert.match(file.memory, /"lineSpacing":\s*1\.5/);
  // typed into and read again after a restart, the format is still there
  await evaluate(`document.querySelector(".vtx-document").focus()`);
  await client.send("Input.insertText", { text: "new text" });
  await until(`new TextDecoder().decode(Uint8Array.from(atob(JSON.parse(localStorage.getItem("visualtex.document.file.${second}.md")).base64), (c) => c.charCodeAt(0))).includes("new text")`, "typed text saved");
  await start();
  assert.equal(await current(), second);
  await page("page-setup");
  assert.deepEqual(await evaluate(`[...document.querySelectorAll(".document-page-setup .is-current")].map((n) => n.textContent)`), ["B5", "常规", "1.5"]);
  await closeMenu();

  // ---- the built-in format while no default is chosen, then the template as the default
  const plain = await made(ctrlN);
  assert.equal((await files())[`${plain}.md`].memory, "");
  await page("templates");
  await evaluate(`document.querySelectorAll(".document-template-row")[1].querySelector(".document-template-icon").click()`);
  await until(`document.querySelectorAll(".document-template-row")[1].querySelector(".document-template-icon").getAttribute("aria-pressed") === "true"`, "the default chosen");
  // applied to this document
  await evaluate(`document.querySelectorAll(".document-template-row")[1].querySelector(".document-menu-item").click()`);
  await until(`document.querySelectorAll(".document-template-row")[1].querySelector(".document-menu-item").classList.contains("is-current")`, "the template applied");
  await until(`(JSON.parse(localStorage.getItem("visualtex.document.file.${plain}.md")).memory ?? "").includes("b5")`, "the applied format saved");
  // and back to the built-in one
  await evaluate(`document.querySelector(".document-template-row .document-menu-item").click()`);
  await until(`!(JSON.parse(localStorage.getItem("visualtex.document.file.${plain}.md")).memory ?? "").includes("b5")`, "the built-in format again");
  await closeMenu();
  const third = await made(ctrlN);
  assert.match((await files())[`${third}.md`].memory, /"paper":\s*"b5"/);

  // ---- the template deleted: documents keep their format, new ones take the built-in one
  await page("templates");
  await evaluate(`document.querySelectorAll(".document-template-row")[1].querySelectorAll(".document-template-icon")[1].click()`);
  await until(`document.querySelectorAll(".document-template-row").length === 1`, "the template deleted");
  await closeMenu();
  assert.match((await files())[`${second}.md`].memory, /"paper":\s*"b5"/);
  const fourth = await made(ctrlN);
  assert.equal((await files())[`${fourth}.md`].memory, "");
  console.log("Format templates: passed");
});
