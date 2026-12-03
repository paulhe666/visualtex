// Local OCR (MathCraft, mixed text + formulas) returns both the page as Markdown and one LaTeX row a line. Document
// mode asks for a page (request mode "document") and inserts the Markdown (text, inline and display formulas, through
// the document's Markdown paste); the formula editor takes the formula rows. The OCR window shows the one local
// model's state, its download size, install from file and the GPU switch (set_ocr_device). Run from apps/windows or
// apps/macos after `npm run build:desktop`.
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

const MARKDOWN = "Let $x^{2}$ be positive.\n\n$$\\frac{a}{b}$$";
const FORMULAS = [String.raw`\text{Let }x^{2}\text{ be positive.}`, String.raw`\frac{a}{b}`];

// the desktop backend, faked: a ready local engine and a recognition with Markdown and formula rows
const TAURI_MOCK = `(() => {
  const callbacks = new Map();
  let callbackId = 1;
  const probe = (window.__ocrProbe = { calls: [] });
  const status = (gpu) => ({
    engine: "mathcraft-int8",
    modelInstalled: true,
    modelVersion: "1",
    modelPath: "/data/ocr-models/mathcraft-int8",
    modelProblems: [],
    device: "cpu",
    gpuAvailable: true,
    gpuRequested: gpu,
    gpuName: null,
    gpuFallbackReason: gpu ? "no DirectML device" : null,
    warm: true,
    downloadUrl: "https://example.invalid/pack.zip",
    downloadSizeBytes: 61000000,
    message: null,
  });
  let gpu = false;
  // document mode reads its library from the backend when it starts inside the app: there it starts as in a browser
  // (its local library) and the app's OCR comes in after (the test sets isTauri)
  if (!window.__ocrLateTauri) globalThis.isTauri = true;
  window.__TAURI_INTERNALS__ = {
    metadata: { currentWindow: { label: "main" }, currentWebview: { label: "main" } },
    transformCallback(callback, once = false) {
      const id = callbackId++;
      callbacks.set(id, { callback, once });
      return id;
    },
    unregisterCallback(id) {
      callbacks.delete(id);
    },
    async invoke(command, args) {
      if (/ocr|recogni/.test(command)) probe.calls.push([command, args ?? null]);
      if (command === "get_ocr_provider_configuration") {
        return {
          activeProvider: "local",
          openAiCompatible: { protocol: "responses", baseUrl: "https://api.openai.com/v1", model: "", prompt: "", hasApiKey: false },
          ollama: { baseUrl: "http://127.0.0.1:11434", model: "", prompt: "" },
          mathpix: { baseUrl: "https://api.mathpix.com", appId: "", hasAppKey: false },
          paddleOcr: { model: "PaddleOCR-VL-1.6", hasAccessToken: false },
          simpleTex: { model: "standard", hasAccessToken: false },
        };
      }
      if (command === "get_ocr_runtime_status") return status(gpu);
      if (command === "set_ocr_device") {
        gpu = Boolean(args?.useGpu);
        return status(gpu);
      }
      if (command === "recognize_formula_image") {
        return {
          provider: "local",
          model: "mathcraft-int8",
          elapsedMs: 42,
          processedWidth: 400,
          processedHeight: 120,
          formulas: ${JSON.stringify(FORMULAS.map((latex) => ({ latex })))},
          markdown: ${JSON.stringify(MARKDOWN)},
          blocks: [],
        };
      }
      if (command === "plugin:event|listen") return 1;
      return null;
    },
  };
})();`;

// a 1×1 PNG
const PNG = [137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 31, 21, 196, 137, 0, 0, 0, 13, 73, 68, 65, 84, 120, 156, 99, 248, 15, 4, 0, 9, 251, 3, 253, 227, 85, 242, 156, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130];
const imageClipboard = `(() => {
  const dt = new DataTransfer();
  dt.items.add(new File([new Uint8Array(${JSON.stringify(PNG)})], "formula.png", { type: "image/png" }));
  return dt;
})()`;

async function open(content, check) {
  await withAppBrowser(async ({ baseUrl, client }) => {
    const evaluate = async (expression) => {
      const result = await client.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
      if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
      return result.result.value;
    };
    const waitFor = async (expression, what, timeoutMs = 12000) => {
      const started = Date.now();
      let value;
      while (Date.now() - started < timeoutMs) {
        value = await evaluate(expression).catch(() => undefined);
        if (value?.ready) return value;
        await sleep(60);
      }
      throw new Error(`Timed out waiting for ${what}: ${JSON.stringify(value)}`);
    };
    for (let tries = 0; tries < 300 && !String(await evaluate("location.href")).startsWith(baseUrl); tries += 1) await sleep(50);
    await client.send("Page.addScriptToEvaluateOnNewDocument", {
      source: (content === "document" ? "window.__ocrLateTauri = true;" : "") + TAURI_MOCK,
    });
    await evaluate(`(() => {
      for (const k of ["visualtex.onboarding.v3.completed", "visualtex.office.macos.first-run.v1.completed", "visualtex.onboarding.macos.desktop.v1.2.0.completed", "visualtex.office.macos.native-first-run.v1.2.0.completed"]) localStorage.setItem(k, "true");
      localStorage.setItem("visualtex.document.tutorial-shown.v1", "1");
      localStorage.setItem("visualtex.workspace-content.v1", JSON.stringify({ state: { content: ${JSON.stringify(content)} }, version: 0 }));
      localStorage.setItem("visualtex.document.autosave.v1", JSON.stringify({ doc: { type: "doc", content: [
        { type: "paragraph", content: [{ type: "text", text: "first line" }] }, { type: "paragraph" } ] } }));
      const line = { id: crypto.randomUUID(), latex: "" };
      localStorage.setItem("visualtex-editor", JSON.stringify({ state: { lines: [line], activeLineId: line.id, checkUpdatesOnStartup: false }, version: 0 }));
    })()`);
    await client.send("Page.reload", { ignoreCache: true });
    await sleep(1500);
    await evaluate(`(() => {
      const later = [...document.querySelectorAll(".office-first-run-backdrop button")].find((button) => /Later|稍后处理/.test(button.textContent || ""));
      later?.click();
    })()`);
    const click = async (x, y) => {
      for (const type of ["mousePressed", "mouseReleased"]) await client.send("Input.dispatchMouseEvent", { type, x, y, button: "left", clickCount: 1 });
      await sleep(250);
    };
    // 识别▾ > 图片文件识别…, an image pasted into the window, 开始识别
    const recognizeInDialog = async () => {
      await evaluate(`document.querySelector('[data-header-menu="recognize"] .header-menu-trigger')?.click()`);
      await sleep(150);
      await evaluate(`document.querySelector('[data-header-menu-item="image"]')?.click()`);
      await waitFor(`({ ready: Boolean(document.querySelector(".ocr-dialog .ocr-model-warning strong")?.textContent?.includes("已安装")) })`, "OCR window with the local model");
      await evaluate(`window.dispatchEvent(new ClipboardEvent("paste", { clipboardData: ${imageClipboard}, bubbles: true, cancelable: true }))`);
      await waitFor(`({ ready: Boolean(document.querySelector(".ocr-dialog .ocr-file-meta")) })`, "pasted image");
      await evaluate(`[...document.querySelectorAll(".ocr-dialog-footer button")].find((button) => /开始识别|Recognize/.test(button.textContent))?.click()`);
      return waitFor(`(() => {
        const text = document.querySelector(".ocr-dialog .ocr-latex-editor textarea")?.value ?? "";
        return { ready: text.length > 0, text, label: document.querySelector(".ocr-dialog .ocr-latex-editor span")?.textContent ?? "" };
      })()`, "recognition result");
    };
    const insertFromDialog = async () => {
      await evaluate(`[...document.querySelectorAll(".ocr-dialog-footer button")].find((button) => /插入当前光标|Insert at cursor/.test(button.textContent))?.click()`);
      await sleep(1200);
    };
    await check({ evaluate, waitFor, click, recognizeInDialog, insertFromDialog });
  }, { windowSize: "1280,900" });
}

// document mode: the Markdown, as text with an inline formula and a display formula
await open("document", async ({ evaluate, waitFor, click, recognizeInDialog, insertFromDialog }) => {
  await waitFor(`({ ready: Boolean(document.querySelectorAll(".vtx-document p")[1]?.getBoundingClientRect().width) })`, "document");
  await sleep(500);
  await evaluate("globalThis.isTauri = true");
  const at = await evaluate(`(() => { const r = document.querySelectorAll(".vtx-document p")[1].getBoundingClientRect(); return { x: r.left + 4, y: r.top + r.height / 2 }; })()`);
  await click(at.x, at.y);
  const shown = await recognizeInDialog();
  assert.equal(shown.text, MARKDOWN, JSON.stringify(shown));
  assert.match(shown.label, /Markdown/);

  // the local section: the model installed, removable, the GPU switch and its fallback reason
  const local = await evaluate(`(() => {
    const dialog = document.querySelector(".ocr-dialog");
    const buttons = [...dialog.querySelectorAll(".ocr-install-actions button")].map((button) => button.textContent.trim());
    return { buttons, gpu: Boolean(dialog.querySelector(".ocr-runtime-details input[type=checkbox]")), text: dialog.textContent };
  })()`);
  assert.deepEqual(local.buttons, ["删除模型"], JSON.stringify(local));
  assert.ok(local.gpu, "GPU switch");
  assert.ok(!/PP-FormulaNet|Python|Paddle 3|运行环境/.test(local.text), local.text);
  await evaluate(`document.querySelector(".ocr-dialog .ocr-runtime-details input[type=checkbox]").click()`);
  const fallback = await waitFor(`(() => {
    const text = document.querySelector(".ocr-dialog .ocr-runtime-card")?.textContent ?? "";
    return { ready: text.includes("no DirectML device"), text };
  })()`, "GPU fallback reason");
  assert.match(fallback.text, /CPU/);

  await insertFromDialog();
  const blocks = await waitFor(`(() => {
    const blocks = [...document.querySelector(".vtx-document").children].map((el) =>
      el.classList.contains("vtx-math-display") ? "DISPLAY" : el.tagName + ":" + el.textContent.trim() + (el.querySelector(".vtx-math-inline") ? "+INLINE" : ""));
    return { ready: blocks.includes("DISPLAY"), blocks };
  })()`, "inserted Markdown");
  assert.equal(blocks.blocks[0], "P:first line", JSON.stringify(blocks));
  assert.ok(blocks.blocks.some((block) => block.startsWith("P:Let") && block.endsWith("+INLINE")), JSON.stringify(blocks));
  assert.ok(blocks.blocks.includes("DISPLAY"), JSON.stringify(blocks));
  const calls = await evaluate(`window.__ocrProbe.calls.map(([command, args]) => [command, args])`);
  assert.ok(calls.some(([command, args]) => command === "set_ocr_device" && args?.useGpu === true), JSON.stringify(calls));
  // a document place takes a page: the image is read as one (text and formulas), not as one formula
  assert.ok(calls.some(([command, args]) => command === "recognize_formula_image" && args?.request?.model === "mathcraft-int8" && args?.request?.mode === "document"), JSON.stringify(calls));
  assert.ok(calls.some(([command]) => command === "warmup_ocr_model"), JSON.stringify(calls));
  assert.ok(!calls.some(([command]) => /prewarm_ocr_model|install_ocr_runtime|get_ocr_install_status|get_ocr_model_catalog/.test(command)), JSON.stringify(calls));
  console.log(`document mode: ${JSON.stringify(blocks.blocks)}`);
});

// formula mode: the formula rows, in the OCR window and from an image pasted into a row
await open("formula", async ({ evaluate, waitFor, recognizeInDialog, insertFromDialog }) => {
  await waitFor(`({ ready: Boolean(document.querySelector("math-field")) })`, "formula field");
  await sleep(500);
  const shown = await recognizeInDialog();
  assert.equal(shown.text, FORMULAS.join("\n"), JSON.stringify(shown));
  assert.match(shown.label, /LaTeX/);
  await insertFromDialog();
  const fromDialog = await waitFor(`(() => {
    const values = [...document.querySelectorAll("math-field")].map((field) => field.value);
    return { ready: values.some((value) => value.includes("frac")), values };
  })()`, "formula rows from the OCR window");
  assert.ok(fromDialog.values.some((value) => value.includes("Let")), JSON.stringify(fromDialog));
  assert.ok(!fromDialog.values.some((value) => value.includes("$")), JSON.stringify(fromDialog));
  // the formula editor asks for one formula
  const formulaCalls = await evaluate(`window.__ocrProbe.calls.filter(([command]) => command === "recognize_formula_image").map(([, args]) => args?.request?.mode)`);
  assert.ok(formulaCalls.length && formulaCalls.every((mode) => mode === "formula"), JSON.stringify(formulaCalls));

  // an image pasted into a formula row: the app's inline OCR, formula rows again
  const rowsWithText = `[...document.querySelectorAll("math-field")].map((field) => field.value.split("positive").length - 1).reduce((a, b) => a + b, 0)`;
  const before = await evaluate(rowsWithText);
  await evaluate(`(() => {
    const field = document.querySelector(".formula-line.is-active math-field") ?? document.querySelector("math-field");
    field.focus();
    field.dispatchEvent(new ClipboardEvent("paste", { clipboardData: ${imageClipboard}, bubbles: true, cancelable: true }));
  })()`);
  const pasted = await waitFor(`(() => {
    const values = [...document.querySelectorAll("math-field")].map((field) => field.value);
    return { ready: ${rowsWithText} > ${before}, values };
  })()`, "formula rows from a pasted image");
  assert.ok(!pasted.values.some((value) => value.includes("$")), JSON.stringify(pasted));
  console.log(`formula mode: ${JSON.stringify(pasted.values)}`);
});

console.log("OCR mixed results: Markdown into documents, formula rows into the formula editor: passed");
