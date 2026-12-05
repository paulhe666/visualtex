import assert from "node:assert/strict";
import { PADDLE_OCR_API_MODELS, ocrResultMarkdown } from "../../shared/visualtex-app/src/ocr/ocrService.ts";
import {
  decodeNullableOcrModelDownloadSnapshot,
  decodeOcrModelDownloadSnapshot,
  decodeOcrProviderConfiguration,
  decodeOcrRecognitionProgress,
  decodeOcrRecognitionResult,
  decodeOcrRuntimeStatus,
} from "../../shared/visualtex-app/src/ocr/ocrPayloadValidation.ts";

assert.deepEqual(
  PADDLE_OCR_API_MODELS,
  ["PaddleOCR-VL-1.6"],
  "Paddle API UI must expose only the validated formula model",
);

const provider = {
  activeProvider: "local",
  openAiCompatible: {
    protocol: "responses",
    baseUrl: "https://example.invalid/v1",
    model: "vision",
    prompt: "read formula",
    hasApiKey: false,
  },
  ollama: {
    baseUrl: "http://127.0.0.1:11434",
    model: "vision",
    prompt: "read formula",
  },
  mathpix: {
    baseUrl: "https://api.mathpix.com",
    appId: "",
    hasAppKey: false,
  },
  paddleOcr: {
    model: "PaddleOCR-VL-1.6",
    hasAccessToken: true,
  },
  simpleTex: {
    model: "standard",
    hasAccessToken: true,
  },
};
assert.equal(decodeOcrProviderConfiguration(provider), provider);
const legacyProvider = {
  ...provider,
  openAiCompatible: { ...provider.openAiCompatible, hasApiKey: null },
  mathpix: { ...provider.mathpix, hasAppKey: null },
  paddleOcr: { ...provider.paddleOcr, hasAccessToken: null },
  simpleTex: { ...provider.simpleTex, hasAccessToken: null },
};
assert.equal(decodeOcrProviderConfiguration(legacyProvider), legacyProvider);
assert.throws(
  () => decodeOcrProviderConfiguration({ ...provider, activeProvider: "bad" }),
  /activeProvider/,
);
assert.throws(
  () => decodeOcrProviderConfiguration({
    ...provider,
    paddleOcr: { ...provider.paddleOcr, model: "PP-OCRv5" },
  }),
  /paddleOcr\.model/,
);
assert.throws(
  () => decodeOcrProviderConfiguration({
    ...provider,
    simpleTex: { ...provider.simpleTex, model: "invalid" },
  }),
  /simpleTex\.model/,
);

// the local engine's status (MathCraft int8, one model pack)
const runtime = {
  engine: "mathcraft-int8",
  modelInstalled: true,
  modelVersion: "1",
  modelPath: "/data/ocr-models/mathcraft-int8",
  modelProblems: [],
  device: "cpu",
  gpuAvailable: true,
  gpuRequested: true,
  gpuName: null,
  gpuFallbackReason: "DirectML session could not be created",
  warm: false,
  downloadUrl: "https://example.invalid/VisualTeX-OCR-MathCraft-int8-v1.zip",
  downloadSizeBytes: 61_000_000,
  message: null,
};
assert.equal(decodeOcrRuntimeStatus(runtime), runtime);
assert.equal(
  decodeOcrRuntimeStatus({ ...runtime, modelInstalled: false, modelVersion: null, modelPath: null, device: "gpu", gpuName: "GPU", gpuFallbackReason: null, message: "ready" }).device,
  "gpu",
);
assert.throws(() => decodeOcrRuntimeStatus({ ...runtime, engine: "PP-FormulaNet_plus-M" }), /\.engine/);
assert.throws(() => decodeOcrRuntimeStatus({ ...runtime, modelProblems: [null] }), /modelProblems\[0\]/);
assert.throws(() => decodeOcrRuntimeStatus({ ...runtime, device: "npu" }), /\.device/);
assert.throws(() => decodeOcrRuntimeStatus({ ...runtime, downloadSizeBytes: -1 }), /downloadSizeBytes/);
// the old Python runtime's status is not a status any more
assert.throws(
  () => decodeOcrRuntimeStatus({ installed: true, installedModels: ["PP-FormulaNet_plus-M"], defaultModel: "PP-FormulaNet_plus-M", message: "ready" }),
  /ocrRuntimeStatus/,
);

// a local result carries the page as Markdown and the layout blocks; an online result neither
const recognition = {
  provider: "local",
  model: "mathcraft-int8",
  elapsedMs: 120,
  processedWidth: 800,
  processedHeight: 400,
  formulas: [{ latex: String.raw`\text{Let }x^{2}\text{ be}` }, { latex: String.raw`\frac{a}{b}` }],
  markdown: "Let $x^{2}$ be\n\n$$\\frac{a}{b}$$",
  blocks: [{ kind: "text" }, { kind: "display" }],
};
assert.equal(decodeOcrRecognitionResult(recognition), recognition);
assert.equal(ocrResultMarkdown(recognition), recognition.markdown);
const online = {
  provider: "mathpix",
  model: "v3/text",
  elapsedMs: 300,
  processedWidth: 0,
  processedHeight: 0,
  formulas: [{ latex: "x^2" }],
};
assert.equal(decodeOcrRecognitionResult(online), online);
assert.equal(ocrResultMarkdown(online), null);
assert.equal(ocrResultMarkdown({ markdown: "  \r\n " }), null);
assert.equal(decodeOcrRecognitionResult({ ...online, markdown: null, blocks: null }).markdown, undefined);
assert.throws(() => decodeOcrRecognitionResult({ ...recognition, formulas: [{}] }), /formulas\[0\]\.latex/);
assert.throws(() => decodeOcrRecognitionResult({ ...recognition, provider: "" }), /\.provider/);
// local results: the rows with their kind (formula mode, background OCR)
const typed = { ...recognition, lines: [{ latex: "\\text{Speed }v=t", mode: "inline" }, { latex: "x=1", mode: "display" }] };
assert.equal(decodeOcrRecognitionResult(typed), typed);
assert.equal(decodeOcrRecognitionResult({ ...online, lines: null }).lines, undefined);
assert.throws(() => decodeOcrRecognitionResult({ ...recognition, lines: [{ latex: "x", mode: "block" }] }), /lines\[0\]\.mode/);
assert.throws(() => decodeOcrRecognitionResult({ ...recognition, lines: [{ mode: "inline" }] }), /lines\[0\]\.latex/);
assert.throws(() => decodeOcrRecognitionResult({ ...recognition, markdown: 7 }), /\.markdown/);
assert.throws(() => decodeOcrRecognitionResult({ ...recognition, blocks: {} }), /\.blocks/);

for (const stage of ["preprocess", "detect", "recognize-text", "recognize-formulas", "layout", "model-wait"]) {
  const progress = { event: "progress", id: "run-1", stage, message: "running", model: "mathcraft-int8" };
  assert.equal(decodeOcrRecognitionProgress(progress), progress);
}
assert.throws(
  () => decodeOcrRecognitionProgress({ event: "progress", id: "run-1", stage: "layout", message: "running", model: 1 }),
  /\.model/,
);

const download = {
  model: "mathcraft-int8",
  state: "downloading",
  downloadedBytes: 50,
  totalBytes: 100,
  percent: 50,
  speedBytesPerSecond: 10,
  etaSeconds: 5,
  message: "downloading",
  error: null,
};
assert.equal(decodeOcrModelDownloadSnapshot(download), download);
assert.equal(decodeNullableOcrModelDownloadSnapshot(null), null);
assert.throws(() => decodeOcrModelDownloadSnapshot({ ...download, percent: 101 }), /\.percent/);
assert.throws(() => decodeOcrModelDownloadSnapshot({ ...download, model: "PP-FormulaNet_plus-M" }), /\.model/);

console.log("VisualTeX Windows OCR payload safety regression passed");
