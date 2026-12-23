// the recognizer menu: one local recognizer (MathCraft mixed recognition), warmed up without a model choice; the API
// providers next to it
import assert from "node:assert/strict";

export const names = ["ocr-local-recognizer"];

// before the page loads
export async function beforeNavigation({ client }) {
  await client.send("Page.addScriptToEvaluateOnNewDocument", {
    source: `(() => {
          const callbacks = new Map();
          let callbackId = 1;
          window.__visualtexOcrProbe = { warmups: [], active: "local" };
          globalThis.isTauri = true;
          window.__TAURI_INTERNALS__ = {
            metadata: {
              currentWindow: { label: "main" },
              currentWebview: { label: "main" },
            },
            transformCallback(callback, once = false) {
              const id = callbackId++;
              callbacks.set(id, { callback, once });
              return id;
            },
            unregisterCallback(id) {
              callbacks.delete(id);
            },
            async invoke(command, args) {
              if (command === "save_ocr_provider_configuration") {
                window.__visualtexOcrProbe.active = args?.configuration?.activeProvider ?? "local";
                return { ...args.configuration, openAiCompatible: { ...args.configuration.openAiCompatible, hasApiKey: false }, mathpix: { ...args.configuration.mathpix, hasAppKey: false }, paddleOcr: { ...args.configuration.paddleOcr, hasAccessToken: false }, simpleTex: { ...args.configuration.simpleTex, hasAccessToken: false } };
              }
              if (command === "get_ocr_provider_configuration") {
                return {
                  activeProvider: window.__visualtexOcrProbe.active,
                  openAiCompatible: {
                    protocol: "responses",
                    baseUrl: "https://api.openai.com/v1",
                    model: "",
                    prompt: "",
                    hasApiKey: false,
                  },
                  ollama: {
                    baseUrl: "http://127.0.0.1:11434",
                    model: "",
                    prompt: "",
                  },
                  mathpix: {
                    baseUrl: "https://api.mathpix.com",
                    appId: "",
                    hasAppKey: false,
                  },
                  paddleOcr: {
                    model: "PaddleOCR-VL-1.6",
                    hasAccessToken: false,
                  },
                  simpleTex: {
                    model: "standard",
                    hasAccessToken: false,
                  },
                };
              }
              if (command === "get_ocr_runtime_status") {
                return {
                  engine: "mathcraft-int8",
                  modelInstalled: true,
                  modelVersion: "1",
                  modelPath: "/fake/ocr-models/mathcraft-int8",
                  modelProblems: [],
                  device: "cpu",
                  gpuAvailable: true,
                  gpuRequested: false,
                  gpuName: null,
                  gpuFallbackReason: null,
                  warm: false,
                  downloadUrl: "https://example.invalid/pack.zip",
                  downloadSizeBytes: 61000000,
                  message: null,
                };
              }
              if (command === "warmup_ocr_model") {
                window.__visualtexOcrProbe.warmups.push(args ?? {});
                return null;
              }
              if (command === "configure_silent_ocr") return null;
              if (command === "plugin:event|listen") return 1;
              if (command === "plugin:event|unlisten") return null;
              return null;
            },
          };
        })();`,
  });
}

export async function run({ evaluate, sleep, waitForEvaluation }) {
  // the recognizers: a radio group in 识别▾ (2026-11-27)
  const recognizers = `(() => {
        const trigger = document.querySelector('[data-header-menu="recognize"] .header-menu-trigger');
        const wasOpen = trigger?.getAttribute("aria-expanded") === "true";
        if (!wasOpen) trigger?.click();
        return new Promise((resolve) => requestAnimationFrame(() => {
          const items = [...document.querySelectorAll('[data-header-menu-popover="recognize"] [data-header-menu-item^="recognizer-"]')];
          const result = {
            ids: items.map((item) => item.getAttribute("data-header-menu-item").replace(/^recognizer-/, "")),
            checked: items.find((item) => item.getAttribute("aria-checked") === "true")?.getAttribute("data-header-menu-item")?.replace(/^recognizer-/, "") ?? "",
            labels: items.map((item) => item.textContent.trim()),
          };
          if (!wasOpen) trigger?.click();
          resolve(result);
        }));
      })()`;
  await waitForEvaluation(`(() => ({
        ready: Boolean(document.querySelector('[data-header-menu="recognize"]')),
      }))()`, "OCR menu");
  // the page leaves the start-up warm-up to the app (schedule_startup_warmup, 15 s after the start)
  await sleep(500);
  assert.equal(await evaluate(`window.__visualtexOcrProbe?.warmups.length ?? 0`), 0, "no warm-up while the app starts");

  const start = await evaluate(recognizers);
  const local = start.ids.filter((id) => id.startsWith("local:"));
  assert.deepEqual(local, ["local:mathcraft-int8"], JSON.stringify(start));
  assert.equal(start.checked, "local:mathcraft-int8", JSON.stringify(start));
  assert.ok(start.labels.some((label) => label.includes("MathCraft")), JSON.stringify(start));
  assert.ok(!start.labels.some((label) => /PP-FormulaNet|高速版|均衡版|高精度版/.test(label)), JSON.stringify(start));
  assert.ok(start.ids.includes("provider:paddleocr"), JSON.stringify(start));

  const choose = async (id) => {
    await evaluate(`document.querySelector('[data-header-menu="recognize"] .header-menu-trigger')?.click()`);
    await sleep(80);
    await evaluate(`document.querySelector(${JSON.stringify(`[data-header-menu-item="recognizer-${id}"]`)})?.click()`);
    await sleep(650);
    return evaluate(recognizers);
  };
  const api = await choose("provider:mathpix");
  assert.equal(api.checked, "provider:mathpix", JSON.stringify(api));
  const warmupsBefore = await evaluate(`window.__visualtexOcrProbe.warmups.length`);
  const back = await choose("local:mathcraft-int8");
  assert.equal(back.checked, "local:mathcraft-int8", JSON.stringify(back));
  const probe = await evaluate(`(() => ({
        warmups: window.__visualtexOcrProbe.warmups,
        stored: localStorage.getItem("visualtex.ocr.model"),
      }))()`);
  assert.ok(probe.warmups.length > warmupsBefore, JSON.stringify(probe));
  // the warm-up takes no model: there is one
  assert.ok(probe.warmups.every((args) => !("model" in args)), JSON.stringify(probe));
  assert.equal(probe.stored, null, JSON.stringify(probe));

  console.log(JSON.stringify({ start, api, back, probe }, null, 2));
  console.log("OCR local recognizer regression passed");
}
