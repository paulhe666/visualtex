import type {
  OcrModelDownloadSnapshot,
  OcrModelDownloadState,
  OcrProviderConfiguration,
  OcrRecognitionProgress,
  OcrRecognitionResult,
  OcrRuntimeStatus,
} from "./ocrService";

type JsonRecord = Record<string, unknown>;

const OCR_MODEL_NAMES = new Set(["mathcraft-int8"]);
const OCR_DOWNLOAD_STATES = new Set<OcrModelDownloadState>([
  "idle",
  "downloading",
  "verifying",
  "installing",
  "complete",
  "cancelled",
  "failed",
]);
const OCR_PROVIDER_IDS = new Set([
  "local",
  "openai-compatible",
  "ollama",
  "mathpix",
  "paddleocr",
  "simpletex",
]);
const PADDLE_OCR_API_MODELS = new Set([
  "PaddleOCR-VL-1.6",
]);
const SIMPLETEX_API_MODELS = new Set(["standard", "turbo"]);

function invalid(path: string, expectation: string): never {
  throw new Error(
    `VisualTeX OCR returned invalid data at ${path}; expected ${expectation}.`,
  );
}

function record(value: unknown, path: string): JsonRecord {
  if (value === null || typeof value !== "object" || Array.isArray(value)) {
    invalid(path, "an object");
  }
  return value as JsonRecord;
}

function stringValue(value: unknown, path: string) {
  if (typeof value !== "string") invalid(path, "a string");
  return value;
}

function nonEmptyString(value: unknown, path: string) {
  const result = stringValue(value, path);
  if (!result.trim()) invalid(path, "a non-empty string");
  return result;
}

function nullableString(value: unknown, path: string) {
  if (value === null) return null;
  return stringValue(value, path);
}

function booleanValue(value: unknown, path: string) {
  if (typeof value !== "boolean") invalid(path, "a boolean");
  return value;
}

function nullableBoolean(value: unknown, path: string) {
  if (value === null) return null;
  return booleanValue(value, path);
}

function finiteNumber(value: unknown, path: string) {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    invalid(path, "a finite number");
  }
  return value;
}

function nonNegativeNumber(value: unknown, path: string) {
  const result = finiteNumber(value, path);
  if (result < 0) invalid(path, "a non-negative finite number");
  return result;
}

function nonNegativeInteger(value: unknown, path: string) {
  const result = nonNegativeNumber(value, path);
  if (!Number.isSafeInteger(result)) invalid(path, "a non-negative integer");
  return result;
}

function percentage(value: unknown, path: string) {
  const result = finiteNumber(value, path);
  if (result < 0 || result > 100) {
    invalid(path, "a percentage from 0 through 100");
  }
  return result;
}

function stringArray(value: unknown, path: string) {
  if (!Array.isArray(value)) invalid(path, "an array of strings");
  value.forEach((entry, index) => stringValue(entry, `${path}[${index}]`));
  return value as string[];
}

function supportedModel(value: unknown, path: string) {
  if (typeof value !== "string" || !OCR_MODEL_NAMES.has(value)) {
    invalid(path, "a supported OCR model name");
  }
  return value;
}

export function decodeOcrProviderConfiguration(
  value: unknown,
): OcrProviderConfiguration {
  const config = record(value, "ocrProviderConfiguration");
  if (typeof config.activeProvider !== "string" || !OCR_PROVIDER_IDS.has(config.activeProvider)) {
    invalid("ocrProviderConfiguration.activeProvider", "a supported OCR provider id");
  }
  const openAi = record(
    config.openAiCompatible,
    "ocrProviderConfiguration.openAiCompatible",
  );
  if (openAi.protocol !== "responses" && openAi.protocol !== "chat-completions") {
    invalid(
      "ocrProviderConfiguration.openAiCompatible.protocol",
      '"responses" or "chat-completions"',
    );
  }
  stringValue(openAi.baseUrl, "ocrProviderConfiguration.openAiCompatible.baseUrl");
  stringValue(openAi.model, "ocrProviderConfiguration.openAiCompatible.model");
  stringValue(openAi.prompt, "ocrProviderConfiguration.openAiCompatible.prompt");
  nullableBoolean(openAi.hasApiKey, "ocrProviderConfiguration.openAiCompatible.hasApiKey");

  const ollama = record(config.ollama, "ocrProviderConfiguration.ollama");
  stringValue(ollama.baseUrl, "ocrProviderConfiguration.ollama.baseUrl");
  stringValue(ollama.model, "ocrProviderConfiguration.ollama.model");
  stringValue(ollama.prompt, "ocrProviderConfiguration.ollama.prompt");

  const mathpix = record(config.mathpix, "ocrProviderConfiguration.mathpix");
  stringValue(mathpix.baseUrl, "ocrProviderConfiguration.mathpix.baseUrl");
  stringValue(mathpix.appId, "ocrProviderConfiguration.mathpix.appId");
  nullableBoolean(mathpix.hasAppKey, "ocrProviderConfiguration.mathpix.hasAppKey");

  const paddleOcr = record(config.paddleOcr, "ocrProviderConfiguration.paddleOcr");
  if (
    typeof paddleOcr.model !== "string" ||
    !PADDLE_OCR_API_MODELS.has(paddleOcr.model)
  ) {
    invalid(
      "ocrProviderConfiguration.paddleOcr.model",
      "a supported PaddleOCR AI Studio model",
    );
  }
  nullableBoolean(
    paddleOcr.hasAccessToken,
    "ocrProviderConfiguration.paddleOcr.hasAccessToken",
  );
  const simpleTex = record(
    config.simpleTex,
    "ocrProviderConfiguration.simpleTex",
  );
  if (
    typeof simpleTex.model !== "string" ||
    !SIMPLETEX_API_MODELS.has(simpleTex.model)
  ) {
    invalid(
      "ocrProviderConfiguration.simpleTex.model",
      "a supported SimpleTex formula model",
    );
  }
  nullableBoolean(
    simpleTex.hasAccessToken,
    "ocrProviderConfiguration.simpleTex.hasAccessToken",
  );
  return config as unknown as OcrProviderConfiguration;
}

export function decodeOcrRuntimeStatus(value: unknown): OcrRuntimeStatus {
  const status = record(value, "ocrRuntimeStatus");
  supportedModel(status.engine, "ocrRuntimeStatus.engine");
  booleanValue(status.modelInstalled, "ocrRuntimeStatus.modelInstalled");
  nullableString(status.modelVersion, "ocrRuntimeStatus.modelVersion");
  nullableString(status.modelPath, "ocrRuntimeStatus.modelPath");
  stringArray(status.modelProblems, "ocrRuntimeStatus.modelProblems");
  if (status.device !== "gpu" && status.device !== "cpu") {
    invalid("ocrRuntimeStatus.device", '"gpu" or "cpu"');
  }
  booleanValue(status.gpuAvailable, "ocrRuntimeStatus.gpuAvailable");
  booleanValue(status.gpuRequested, "ocrRuntimeStatus.gpuRequested");
  nullableString(status.gpuName, "ocrRuntimeStatus.gpuName");
  nullableString(status.gpuFallbackReason, "ocrRuntimeStatus.gpuFallbackReason");
  booleanValue(status.warm, "ocrRuntimeStatus.warm");
  stringValue(status.downloadUrl, "ocrRuntimeStatus.downloadUrl");
  nonNegativeInteger(status.downloadSizeBytes, "ocrRuntimeStatus.downloadSizeBytes");
  nullableString(status.message, "ocrRuntimeStatus.message");
  return status as unknown as OcrRuntimeStatus;
}

export function decodeOcrRecognitionResult(value: unknown): OcrRecognitionResult {
  const result = record(value, "ocrRecognitionResult");
  nonEmptyString(result.provider, "ocrRecognitionResult.provider");
  stringValue(result.model, "ocrRecognitionResult.model");
  nonNegativeNumber(result.elapsedMs, "ocrRecognitionResult.elapsedMs");
  nonNegativeNumber(result.processedWidth, "ocrRecognitionResult.processedWidth");
  nonNegativeNumber(result.processedHeight, "ocrRecognitionResult.processedHeight");
  if (!Array.isArray(result.formulas)) {
    invalid("ocrRecognitionResult.formulas", "an array of formula results");
  }
  result.formulas.forEach((entry, index) => {
    const formula = record(entry, `ocrRecognitionResult.formulas[${index}]`);
    stringValue(formula.latex, `ocrRecognitionResult.formulas[${index}].latex`);
  });
  // local results carry the page as Markdown and the layout blocks; online results neither
  if (result.markdown !== undefined && result.markdown !== null) {
    stringValue(result.markdown, "ocrRecognitionResult.markdown");
  } else {
    delete result.markdown;
  }
  if (result.lines !== undefined && result.lines !== null) {
    if (!Array.isArray(result.lines)) invalid("ocrRecognitionResult.lines", "an array of rows");
    result.lines.forEach((entry, index) => {
      const line = record(entry, `ocrRecognitionResult.lines[${index}]`);
      stringValue(line.latex, `ocrRecognitionResult.lines[${index}].latex`);
      if (line.mode !== "inline" && line.mode !== "display") {
        invalid(`ocrRecognitionResult.lines[${index}].mode`, '"inline" or "display"');
      }
    });
  } else {
    delete result.lines;
  }
  if (result.blocks !== undefined && result.blocks !== null) {
    if (!Array.isArray(result.blocks)) invalid("ocrRecognitionResult.blocks", "an array");
  } else {
    delete result.blocks;
  }
  return result as unknown as OcrRecognitionResult;
}

export function decodeOcrRecognitionProgress(value: unknown): OcrRecognitionProgress {
  const progress = record(value, "ocrRecognitionProgress");
  if (progress.event !== "progress") {
    invalid("ocrRecognitionProgress.event", '"progress"');
  }
  nonEmptyString(progress.id, "ocrRecognitionProgress.id");
  stringValue(progress.stage, "ocrRecognitionProgress.stage");
  stringValue(progress.message, "ocrRecognitionProgress.message");
  stringValue(progress.model, "ocrRecognitionProgress.model");
  return progress as unknown as OcrRecognitionProgress;
}

function downloadState(value: unknown, path: string): OcrModelDownloadState {
  if (
    typeof value !== "string" ||
    !OCR_DOWNLOAD_STATES.has(value as OcrModelDownloadState)
  ) {
    invalid(path, "a supported OCR model download state");
  }
  return value as OcrModelDownloadState;
}

export function decodeOcrModelDownloadSnapshot(
  value: unknown,
): OcrModelDownloadSnapshot {
  const status = record(value, "ocrModelDownload");
  supportedModel(status.model, "ocrModelDownload.model");
  downloadState(status.state, "ocrModelDownload.state");
  nonNegativeNumber(status.downloadedBytes, "ocrModelDownload.downloadedBytes");
  nonNegativeNumber(status.totalBytes, "ocrModelDownload.totalBytes");
  percentage(status.percent, "ocrModelDownload.percent");
  nonNegativeNumber(
    status.speedBytesPerSecond,
    "ocrModelDownload.speedBytesPerSecond",
  );
  if (status.etaSeconds !== null) {
    nonNegativeNumber(status.etaSeconds, "ocrModelDownload.etaSeconds");
  }
  stringValue(status.message, "ocrModelDownload.message");
  nullableString(status.error, "ocrModelDownload.error");
  return status as unknown as OcrModelDownloadSnapshot;
}

export function decodeNullableOcrModelDownloadSnapshot(
  value: unknown,
): OcrModelDownloadSnapshot | null {
  return value === null ? null : decodeOcrModelDownloadSnapshot(value);
}
