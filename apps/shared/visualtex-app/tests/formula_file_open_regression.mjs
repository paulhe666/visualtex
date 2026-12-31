// Open takes the same files in both modes and shows the mode a file belongs to, in the built app with a stand-in Tauri
// side: formula mode's Open (the menu and Ctrl+O) asks for the app's own dialog, not the page's file input; a file formula
// mode saved (.visualtex.json) opens there from document mode too; a Markdown file or a document's .json opens in document
// mode from formula mode, also in a browser; a dialog that fails or a file of another kind is reported.
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

const FORMULAS = JSON.stringify({
  version: 3,
  title: "Saved formulas",
  formulas: ["a^2+b^2", "c^2"].map((latex, index) => ({ id: `f${index}`, latex, displayMode: "block", alignment: "center", fontSize: 24, createdAt: 1, updatedAt: 1 })),
  macros: {},
  settings: { theme: "light", zoom: 1 },
});

const DOCUMENT = JSON.stringify({
  format: "visualtex-document",
  version: 7,
  doc: { type: "doc", content: [{ type: "paragraph", content: [{ type: "text", text: "text of the json document" }] }] },
});
const EXTENSIONS = ["md", "markdown", "vtxdoc", "zip", "json", "visualtex"];

const STAND_IN = `
(() => {
  let next = 1;
  window.__dialogs = [];
  window.__inputClicks = 0;
  window.__file = ${JSON.stringify(FORMULAS)};
  const click = HTMLInputElement.prototype.click;
  HTMLInputElement.prototype.click = function () { if (this.type === "file") window.__inputClicks += 1; else click.call(this); };
  window.isTauri = true;
  const entry = { id: "Notes.md", title: "Notes", folder: null, created: 1, modified: 1, trashed: null, path: "/docs/Notes.md", kind: "markdown", outside: false };
  window.__TAURI_INTERNALS__ = {
    metadata: { currentWindow: { label: "main" }, currentWebview: { label: "main", windowLabel: "main" } },
    transformCallback() { return next++; },
    unregisterCallback() {},
    convertFileSrc: (path) => path,
    async invoke(command, args) {
      if (command === "plugin:event|listen") return args.handler;
      if (command === "plugin:dialog|open") {
        window.__dialogs.push(args.options.filters[0].extensions);
        if (window.__dialogFails) throw "the dialog failed";
        return window.__path ?? "/files/saved.visualtex.json";
      }
      if (command === "document_library_open_file") return (window.__chosen = { ...entry, id: args.path, title: "Chosen", path: args.path, outside: true });
      if (command === "document_library_create") {
        window.__created = args.content.base64;
        return (window.__chosen = { ...entry, id: "Created.vtxdoc", title: "Created", path: "/docs/Created.vtxdoc", kind: "vtxdoc" });
      }
      if (command === "document_library_read" && window.__chosen && args.id === window.__chosen.id) {
        return { entry: window.__chosen, base64: window.__created ?? btoa("text of the chosen file\\n"), memory: null, fingerprint: "2", dir: "/files", assets: [] };
      }
      if (command === "read_import_file") return btoa(window.__file);
      if (command === "document_library_migration") return { version: 1, finished: 1, documents: {}, reported: true };
      if (command === "document_library_list") return { root: "/docs", folders: [], documents: [entry], recent: [] };
      if (command === "document_library_read") return { entry, base64: btoa("first line\\n"), memory: null, fingerprint: "1", dir: "/docs", assets: [] };
      if (command === "document_library_save") return { status: "saved", entry, fingerprint: "1" };
      return null;
    },
  };
  window.__TAURI_EVENT_PLUGIN_INTERNALS__ = { unregisterListener() {} };
})();
`;

const session = (content, run, standIn = STAND_IN) => withAppBrowser(async ({ baseUrl, client }) => {
  const evaluate = async (expression) => {
    const result = await client.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  const until = async (expression, what) => {
    for (let tries = 0; tries < 160; tries += 1) {
      if (await evaluate(expression)) return;
      await sleep(50);
    }
    assert.fail(`timed out: ${what}; page: ${await evaluate("document.body.innerText.slice(0, 1500)")}`);
  };
  await client.send("Page.addScriptToEvaluateOnNewDocument", { source: standIn });
  for (let tries = 0; tries < 300 && !String(await evaluate("location.href")).startsWith(baseUrl); tries += 1) await sleep(50);
  await evaluate(`(() => {
    localStorage.clear();
    for (const k of ["visualtex.onboarding.v3.completed", "visualtex.office.macos.first-run.v1.completed", "visualtex.onboarding.macos.desktop.v1.2.0.completed", "visualtex.office.macos.native-first-run.v1.2.0.completed"]) localStorage.setItem(k, "true");
    localStorage.setItem("visualtex.document.tutorial-shown.v1", "1");
    localStorage.setItem("visualtex.workspace-content.v1", JSON.stringify({ state: { content: ${JSON.stringify(content)} }, version: 0 }));
  })()`);
  await client.send("Page.reload", { ignoreCache: true });
  await sleep(800);
  await until(`Boolean(document.querySelector(${JSON.stringify(content === "document" ? ".vtx-document p" : "math-field")}))`, "the page ready");
  await sleep(500);
  await evaluate(`document.querySelector(".office-first-run-dialog footer .secondary-button")?.click()`);
  await sleep(300);
  const menuOpen = async () => {
    await evaluate(`document.querySelector(".menu-button").click()`);
    await until(`Boolean(document.querySelector("#app-main-menu"))`, "the menu");
    await evaluate(`[...document.querySelectorAll("#app-main-menu button")].find((b) => b.querySelector("kbd")?.textContent.endsWith("O")).click()`);
  };
  const says = (text) => until(`document.body.innerText.includes(${JSON.stringify(text)})`, text);
  const formulasShown = () => until(`(() => { const v = [...document.querySelectorAll("math-field")].map((f) => f.value).join("|"); return v.includes("a^2+b^2") && v.includes("c^2"); })()`, "the saved formulas shown");
  const documentShown = async (text) => {
    await until(`document.querySelector(".vtx-document")?.textContent.includes(${JSON.stringify(text)})`, `the document "${text}" shown`);
    assert.equal(await evaluate(`document.querySelector(".workspace-content-switch [aria-selected=true]").textContent`), "文档");
  };
  await run({ client, evaluate, menuOpen, says, formulasShown, documentShown });
}, { windowSize: "1300,900" });

// formula mode: the menu
await session("formula", async (t) => {
  await t.menuOpen();
  await t.says("公式文档已打开");
  await t.formulasShown();
  assert.deepEqual(await t.evaluate("window.__dialogs"), [EXTENSIONS]);
  assert.equal(await t.evaluate("window.__inputClicks"), 0, "the page's file input is not used in the app");
});

// formula mode: Ctrl+O; a dialog that fails and a file of another kind are reported
await session("formula", async (t) => {
  const ctrlO = async () => {
    const common = { key: "o", code: "KeyO", windowsVirtualKeyCode: 79, nativeVirtualKeyCode: 79, modifiers: 2 };
    await t.client.send("Input.dispatchKeyEvent", { type: "rawKeyDown", ...common });
    await t.client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
  };
  await t.evaluate("window.__dialogFails = true");
  await ctrlO();
  await t.says("无法打开：the dialog failed");
  await t.evaluate("window.__dialogFails = false; window.__file = '{}'");
  await ctrlO();
  await t.says("无法打开：文件格式不正确");
  await t.evaluate(`window.__file = ${JSON.stringify(FORMULAS)}`);
  await ctrlO();
  await t.formulasShown();
});

// document mode: the formula file opens in formula mode
await session("document", async (t) => {
  await t.menuOpen();
  await t.says("公式文档已打开");
  await t.formulasShown();
  assert.equal(await t.evaluate(`document.querySelector(".workspace-content-switch [aria-selected=true]").textContent`), "公式");
  // something that is neither is still refused
  await t.evaluate(`document.querySelectorAll(".workspace-content-switch button")[1].click(); window.__file = '{}'`);
  await sleep(1500);
  await t.menuOpen();
  await t.says("无法打开：");
});

// formula mode: a Markdown file, then a document's .json, open in document mode
await session("formula", async (t) => {
  await t.evaluate(`window.__path = "/files/chosen.md"`);
  await t.menuOpen();
  await t.documentShown("text of the chosen file");
});
await session("formula", async (t) => {
  await t.evaluate(`window.__path = "/files/old.json"; window.__file = ${JSON.stringify(DOCUMENT)}`);
  await t.menuOpen();
  await t.documentShown("text of the json document");
});

// in a browser: the file input takes the same files
await session("formula", async (t) => {
  const choose = (name, text) => t.evaluate(`(() => {
    const input = document.querySelector('.app-shell > input[type="file"]');
    const data = new DataTransfer();
    data.items.add(new File([${JSON.stringify(text)}], ${JSON.stringify(name)}));
    input.files = data.files;
    input.dispatchEvent(new Event("change", { bubbles: true }));
    return input.accept;
  })()`);
  assert.equal(await choose("saved.visualtex.json", FORMULAS), EXTENSIONS.map((extension) => `.${extension}`).join(","));
  await t.formulasShown();
  await choose("web.md", "text of the web file\n");
  await t.documentShown("text of the web file");
}, "");

console.log("Open takes both modes' files in both modes: passed");
