import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import {
  configureOcrTransport,
  getOcrProviderConfiguration,
  listenOcrProviderConfigurationChanged,
  listenOcrRecognitionProgress,
  cancelOcrModelDownload,
  downloadOcrModel,
  installOcrModelFromFile,
  recognizeFormulaImage,
  removeOcrModel,
  saveOcrProviderConfiguration,
  setOcrDevice,
  warmupOcrModel,
  type OcrProviderConfigurationUpdate,
  type OcrTransport,
} from "../../shared/visualtex-app/src/ocr/ocrService.ts";
import {
  activeOcrQuickSelectionId,
  buildOcrQuickSelectionOptions,
  createOcrProviderQuickUpdate,
  parseOcrQuickSelection,
  providerOcrSelectionId,
} from "../src/ocr/ocrQuickSelection.ts";

const calls: Array<{ command: string; args?: Record<string, unknown> }> = [];
const eventHandlers = new Map<string, (event: {
  event: string;
  id: number;
  payload: unknown;
}) => void>();
const providerView = {
  activeProvider: "openai-compatible" as const,
  openAiCompatible: {
    protocol: "responses" as const,
    baseUrl: "https://api.example.test/v1",
    model: "vision-model",
    prompt: "Return formula JSON",
    hasApiKey: true,
  },
  ollama: {
    baseUrl: "http://127.0.0.1:11434",
    model: "vision-model",
    prompt: "Return formula JSON",
  },
  mathpix: {
    baseUrl: "https://api.mathpix.com",
    appId: "app-id",
    hasAppKey: false,
  },
  paddleOcr: {
    model: "PaddleOCR-VL-1.6" as const,
    hasAccessToken: true,
  },
  simpleTex: {
    model: "standard" as const,
    hasAccessToken: true,
  },
};

const localStatus = {
  engine: "mathcraft-int8",
  modelInstalled: true,
  modelVersion: "1",
  modelPath: "/data/ocr-models/mathcraft-int8",
  modelProblems: [],
  device: "gpu",
  gpuAvailable: true,
  gpuRequested: true,
  gpuName: "Test GPU",
  gpuFallbackReason: null,
  warm: true,
  downloadUrl: "https://example.invalid/pack.zip",
  downloadSizeBytes: 61_000_000,
  message: null,
};

const transport: OcrTransport = {
  environment: "desktop",
  async invoke<T>(command: string, args?: Record<string, unknown>): Promise<T> {
    calls.push({ command, args });
    if (command === "get_ocr_provider_configuration") return providerView as T;
    if (command === "save_ocr_provider_configuration") return providerView as T;
    if (command === "recognize_formula_image") {
      return {
        provider: "openai-compatible",
        model: "vision-model",
        elapsedMs: 37,
        processedWidth: 800,
        processedHeight: 240,
        formulas: [{ latex: "x=1" }, { latex: "y=2" }],
      } as T;
    }
    if (command === "warmup_ocr_model" || command === "cancel_ocr_model_download") return null as T;
    if (
      command === "download_ocr_model" ||
      command === "install_ocr_model_from_file" ||
      command === "remove_ocr_model" ||
      command === "set_ocr_device"
    ) {
      return localStatus as T;
    }
    throw new Error(`Unexpected command: ${command}`);
  },
  async listen(eventName, handler) {
    eventHandlers.set(eventName, handler);
    return () => eventHandlers.delete(eventName);
  },
};

// the desktop transport is used inside the Tauri runtime, which sets globalThis.isTauri
(globalThis as { isTauri?: boolean }).isTauri = true;
configureOcrTransport(transport);
assert.deepEqual(await getOcrProviderConfiguration(), providerView);

const update: OcrProviderConfigurationUpdate = {
  activeProvider: "openai-compatible",
  openAiCompatible: {
    protocol: "responses",
    baseUrl: "https://api.example.test/v1",
    model: "vision-model",
    prompt: "Return formula JSON",
    apiKey: "secret",
  },
  ollama: {
    baseUrl: "http://127.0.0.1:11434",
    model: "vision-model",
    prompt: "Return formula JSON",
  },
  mathpix: {
    baseUrl: "https://api.mathpix.com",
    appId: "app-id",
  },
  paddleOcr: {
    model: "PaddleOCR-VL-1.6",
    accessToken: "paddle-secret",
  },
  simpleTex: {
    model: "standard",
    accessToken: "simpletex-secret",
  },
};
assert.deepEqual(await saveOcrProviderConfiguration(update), providerView);
assert.deepEqual(calls[1], {
  command: "save_ocr_provider_configuration",
  args: { configuration: update },
});

const recognition = await recognizeFormulaImage({
  bytes: [137, 80, 78, 71],
  extension: "png",
  model: "mathcraft-int8",
});
assert.equal(recognition.provider, "openai-compatible");
assert.deepEqual(recognition.formulas.map((item) => item.latex), ["x=1", "y=2"]);
assert.equal(calls[2].command, "recognize_formula_image");
assert.deepEqual(calls[2].args, {
  request: {
    bytes: [137, 80, 78, 71],
    extension: "png",
    model: "mathcraft-int8",
  },
});

let synchronizedProvider = "";
await listenOcrProviderConfigurationChanged((configuration) => {
  synchronizedProvider = configuration.activeProvider;
});
eventHandlers.get("ocr-provider-configuration-changed")?.({
  event: "ocr-provider-configuration-changed",
  id: 2,
  payload: { ...providerView, activeProvider: "paddleocr" },
});
assert.equal(synchronizedProvider, "paddleocr");

const quickOptions = buildOcrQuickSelectionOptions(providerView);
assert.equal(
  activeOcrQuickSelectionId(providerView),
  providerOcrSelectionId("openai-compatible"),
);
assert.ok(
  quickOptions.some(
    (option) =>
      option.id === providerOcrSelectionId("paddleocr") &&
      option.labelZh.includes("PaddleOCR"),
  ),
);
assert.deepEqual(parseOcrQuickSelection("provider:simpletex:turbo"), {
  kind: "provider",
  provider: "simpletex",
  simpleTexModel: "turbo",
});
const quickUpdate = createOcrProviderQuickUpdate(
  providerView,
  parseOcrQuickSelection("provider:simpletex:turbo") as Extract<
    NonNullable<ReturnType<typeof parseOcrQuickSelection>>,
    { kind: "provider" }
  >,
);
assert.equal(quickUpdate.activeProvider, "simpletex");
assert.equal(quickUpdate.simpleTex.model, "turbo");
assert.equal(quickUpdate.openAiCompatible.model, "vision-model");
assert.ok(!("apiKey" in quickUpdate.openAiCompatible));

const receivedStages: string[] = [];
await listenOcrRecognitionProgress((progress) => {
  receivedStages.push(progress.stage);
});
for (const stage of ["api-submit", "api-queued", "api-inference", "api-result"]) {
  eventHandlers.get("ocr-recognition-progress")?.({
    event: "ocr-recognition-progress",
    id: 1,
    payload: {
      event: "progress",
      id: "remote-1",
      stage,
      message: `PaddleOCR ${stage}`,
      model: "mathcraft-int8",
    },
  });
}
assert.deepEqual(receivedStages, [
  "api-submit",
  "api-queued",
  "api-inference",
  "api-result",
]);

// the local engine's commands: the same names on both systems
calls.length = 0;
await warmupOcrModel();
await downloadOcrModel();
await cancelOcrModelDownload();
await installOcrModelFromFile("/downloads/VisualTeX-OCR-MathCraft-int8-v1.zip");
await removeOcrModel();
const deviceStatus = await setOcrDevice(true);
assert.equal(deviceStatus.engine, "mathcraft-int8");
assert.deepEqual(
  calls.map(({ command, args }) => [command, args ?? null]),
  [
    ["warmup_ocr_model", null],
    ["download_ocr_model", null],
    ["cancel_ocr_model_download", null],
    ["install_ocr_model_from_file", { packagePath: "/downloads/VisualTeX-OCR-MathCraft-int8-v1.zip" }],
    ["remove_ocr_model", null],
    ["set_ocr_device", { useGpu: true }],
  ],
);

for (const sourcePath of [
  "../../shared/visualtex-app/src/App.tsx",
  "../../shared/visualtex-app/src/components/OcrDialog.tsx",
  "../src/office/dialog/OfficeDialogApp.tsx",
]) {
  const source = readFileSync(new URL(sourcePath, import.meta.url), "utf8");
  const subscriptionLine = source
    .split("\n")
    .find((line) => line.includes("unlisten = await listenOcrRecognitionProgress"));
  assert.ok(subscriptionLine, `${sourcePath} must subscribe to OCR progress`);
  assert.ok(
    subscriptionLine.trimStart().startsWith("unlisten ="),
    `${sourcePath} must subscribe for remote providers as well as local OCR`,
  );
}

console.log("macOS OCR provider transport regression passed.");
