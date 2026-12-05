import assert from "node:assert/strict";

const token = "a".repeat(64);
globalThis.window = {
  __VISUALTEX_INSTALL_TOKEN__: token,
  setTimeout,
  clearTimeout,
};
globalThis.document = {
  querySelector(selector) {
    return selector === 'meta[name="visualtex-install-token"]'
      ? { content: token }
      : null;
  },
};

const calls = [];
let eventPollCount = 0;
globalThis.fetch = async (input, init = {}) => {
  const url = String(input);
  calls.push({ url, init });

  if (url.startsWith("/api/v1/ocr/status")) {
    return new Response(
      JSON.stringify({
        engine: "mathcraft-int8",
        modelInstalled: true,
        modelVersion: "1",
        modelPath: "C:/Users/u/AppData/Local/VisualTeXData/ocr-models/mathcraft-int8",
        modelProblems: [],
        device: "gpu",
        gpuRequested: true,
        gpuName: "Test GPU",
        gpuFallbackReason: null,
        warm: true,
        downloadUrl: "https://example.invalid/pack.zip",
        downloadSizeBytes: 61000000,
        message: null,
      }),
      { status: 200, headers: { "Content-Type": "application/json" } },
    );
  }

  if (url === "/api/v1/ocr/providers" && (!init.method || init.method === "GET")) {
    return new Response(
      JSON.stringify({
        activeProvider: "local",
        openAiCompatible: {
          protocol: "responses",
          baseUrl: "https://api.openai.com/v1",
          model: "",
          prompt: "formula prompt",
          hasApiKey: false,
        },
        ollama: {
          baseUrl: "http://127.0.0.1:11434",
          model: "",
          prompt: "formula prompt",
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
      }),
      { status: 200, headers: { "Content-Type": "application/json" } },
    );
  }

  if (url === "/api/v1/ocr/providers" && init.method === "PUT") {
    const configuration = JSON.parse(String(init.body));
    return new Response(
      JSON.stringify({
        ...configuration,
        openAiCompatible: {
          ...configuration.openAiCompatible,
          hasApiKey: Boolean(configuration.openAiCompatible.apiKey),
        },
        mathpix: {
          ...configuration.mathpix,
          hasAppKey: Boolean(configuration.mathpix.appKey),
        },
        paddleOcr: {
          ...configuration.paddleOcr,
          hasAccessToken: Boolean(configuration.paddleOcr?.accessToken),
        },
        simpleTex: {
          ...configuration.simpleTex,
          hasAccessToken: Boolean(configuration.simpleTex?.accessToken),
        },
      }),
      { status: 200, headers: { "Content-Type": "application/json" } },
    );
  }

  if (url === "/api/v1/ocr/warmup") {
    return new Response(null, { status: 204 });
  }

  if (url === "/api/v1/ocr/recognize") {
    return new Response(
      JSON.stringify({
        provider: "local",
        model: "mathcraft-int8",
        elapsedMs: 12,
        processedWidth: 100,
        processedHeight: 50,
        formulas: [{ latex: "x^2" }],
        markdown: "$x^2$",
        blocks: [],
      }),
      { status: 200, headers: { "Content-Type": "application/json" } },
    );
  }

  if (url.startsWith("/api/v1/ocr/events")) {
    eventPollCount += 1;
    if (!url.includes("cursor=")) {
      return new Response(JSON.stringify({ cursor: 7, events: [] }), {
        status: 200,
        headers: { "Content-Type": "application/json" },
      });
    }
    return new Response(
      JSON.stringify({
        cursor: 8,
        events:
          eventPollCount === 2
            ? [
                {
                  id: 8,
                  event: "ocr-recognition-progress",
                  payload: {
                    event: "progress",
                    id: "request-1",
                    stage: "detect",
                    message: "detecting",
                    model: "mathcraft-int8",
                  },
                },
              ]
            : [],
      }),
      { status: 200, headers: { "Content-Type": "application/json" } },
    );
  }

  throw new Error(`Unexpected fetch: ${url}`);
};

const { invoke, listen } = await import(
  "../src/office/api/ocrHttpTransport.ts"
);

const status = await invoke("get_ocr_runtime_status", {
  forceRefresh: true,
});
assert.equal(status.engine, "mathcraft-int8");
assert.equal(status.modelInstalled, true);
assert.equal(status.device, "gpu");
assert.equal(calls[0].url, "/api/v1/ocr/status?forceRefresh=true");
assert.equal(
  calls[0].init.headers["X-VisualTeX-Install-Token"],
  token,
);

const providerConfiguration = await invoke("get_ocr_provider_configuration");
assert.equal(providerConfiguration.activeProvider, "local");
assert.equal(providerConfiguration.openAiCompatible.hasApiKey, false);
assert.equal(providerConfiguration.paddleOcr.model, "PaddleOCR-VL-1.6");
assert.equal(providerConfiguration.paddleOcr.hasAccessToken, false);
assert.equal(providerConfiguration.simpleTex.model, "standard");
assert.equal(providerConfiguration.simpleTex.hasAccessToken, false);
const savedProviderConfiguration = await invoke("save_ocr_provider_configuration", {
  configuration: {
    ...providerConfiguration,
    activeProvider: "openai-compatible",
    openAiCompatible: {
      ...providerConfiguration.openAiCompatible,
      model: "vision-model",
      apiKey: "secret",
    },
  },
});
assert.equal(savedProviderConfiguration.activeProvider, "openai-compatible");
assert.equal(savedProviderConfiguration.openAiCompatible.hasApiKey, true);
const providerPut = calls.find(
  (call) => call.url === "/api/v1/ocr/providers" && call.init.method === "PUT",
);
assert.ok(providerPut);
assert.equal(providerPut.init.headers["Content-Type"], "application/json");
assert.equal(providerPut.init.headers["X-VisualTeX-Install-Token"], token);
assert.equal(JSON.parse(String(providerPut.init.body)).openAiCompatible.model, "vision-model");

const result = await invoke("recognize_formula_image", {
  request: {
    bytes: [1, 2, 3],
    extension: "jpg",
    model: "mathcraft-int8",
  },
});
assert.equal(result.provider, "local");
assert.equal(result.formulas[0].latex, "x^2");
assert.equal(result.markdown, "$x^2$");
const recognitionCall = calls.find(
  (call) => call.url === "/api/v1/ocr/recognize",
);
assert.ok(recognitionCall);
assert.equal(
  recognitionCall.init.headers["Content-Type"],
  "application/octet-stream",
);
assert.equal(
  recognitionCall.init.headers["X-VisualTeX-Ocr-Model"],
  "mathcraft-int8",
);
assert.equal(
  recognitionCall.init.headers["X-VisualTeX-Ocr-Extension"],
  "jpg",
);
assert.deepEqual(Array.from(recognitionCall.init.body), [1, 2, 3]);

// the warm-up takes no model (one local model): the header names it
await invoke("warmup_ocr_model");
const warmupCall = calls.find((call) => call.url === "/api/v1/ocr/warmup");
assert.ok(warmupCall);
assert.equal(
  warmupCall.init.headers["X-VisualTeX-Ocr-Model"],
  "mathcraft-int8",
);

// the model is managed in the app: downloads, files, removal and the device are not Office commands; nor are the
// removed Python runtime commands
for (const command of [
  "download_ocr_model",
  "install_ocr_model_from_file",
  "remove_ocr_model",
  "set_ocr_device",
  "install_ocr_runtime",
  "get_ocr_install_status",
  "cancel_ocr_install",
  "open_ocr_install_logs",
  "restart_ocr_worker",
  "reset_ocr_runtime",
]) {
  await assert.rejects(invoke(command), new RegExp(`Unsupported Office OCR command: ${command}`));
}
assert.equal(
  calls.some((call) => call.url.includes("/ocr/model") || call.url.includes("/ocr/download")),
  false,
  "Office transport must never start a model download implicitly",
);

const received = [];
const unlisten = await listen("ocr-recognition-progress", (event) => {
  received.push(event);
});
await new Promise((resolve) => setTimeout(resolve, 240));
unlisten();
assert.equal(received.length, 1);
assert.equal(received[0].id, 8);
assert.equal(received[0].payload.stage, "detect");
assert.ok(
  calls.some(
    (call) =>
      call.url.includes("/api/v1/ocr/events?cursor=7") &&
      call.url.includes("event=ocr-recognition-progress"),
  ),
);

console.log("Office OCR HTTP transport smoke test passed");
