import { isTauri } from "@tauri-apps/api/core";
import { OCR_BACKEND } from "@platform/ocrBackend";
import { APP_FEATURES } from "@platform/appInfo";
import { VISUALTEX_ALIGNMENT_MARKER_LATEX } from "../editor/alignmentMarkers";
import {
  decodeNullableOcrModelDownloadSnapshot,
  decodeOcrModelDownloadSnapshot,
  decodeOcrProviderConfiguration,
  decodeOcrRecognitionProgress,
  decodeOcrRecognitionResult,
  decodeOcrRuntimeStatus,
} from "./ocrPayloadValidation";

export type UnlistenFn = () => void;

export interface OcrTransportEvent<T> {
  event: string;
  id: number;
  payload: T;
}

export interface OcrTransport {
  /** desktop: the app's backend; office: the Office editor's companion; web: the browser (apps/web), online
   *  services only */
  environment: "desktop" | "office" | "web";
  invoke<T>(command: string, args?: Record<string, unknown>): Promise<T>;
  listen<T>(
    eventName: string,
    handler: (event: OcrTransportEvent<T>) => void,
  ): Promise<UnlistenFn>;
}

/** What a system's OCR backend offers besides the local engine. */
export interface OcrBackendFeatures {
  /** the online services this app can reach (the recognizer menu lists them); all of them when absent */
  remoteProviders?: readonly RemoteOcrProviderId[];
}

let configuredTransport: OcrTransport | null = null;

export function configureOcrTransport(transport: OcrTransport) {
  configuredTransport = transport;
}

function activeTransport() {
  if (!configuredTransport) {
    throw new Error("VisualTeX OCR transport has not been initialized.");
  }
  return configuredTransport;
}

function invoke<T>(command: string, args?: Record<string, unknown>) {
  return activeTransport().invoke<T>(command, args);
}

function listen<T>(
  eventName: string,
  handler: (event: OcrTransportEvent<T>) => void,
) {
  return activeTransport().listen(eventName, handler);
}

export function formatOcrError(
  error: unknown,
  fallback = "Unknown OCR error",
): string {
  const seen = new Set<object>();
  const fragments: string[] = [];

  const append = (value: unknown, depth = 0) => {
    if (depth > 4 || value === null || value === undefined) return;
    if (typeof value === "string") {
      const trimmed = value.trim();
      if (trimmed && !fragments.includes(trimmed)) fragments.push(trimmed);
      return;
    }
    if (value instanceof Error) {
      append(value.message, depth + 1);
      append(value.cause, depth + 1);
      return;
    }
    if (Array.isArray(value)) {
      for (const item of value) append(item, depth + 1);
      return;
    }
    if (typeof value !== "object" || seen.has(value)) return;
    seen.add(value);
    const record = value as Record<string, unknown>;
    for (const key of [
      "message",
      "error",
      "detail",
      "details",
      "reason",
      "cause",
    ]) {
      append(record[key], depth + 1);
    }
    if (fragments.length === 0) {
      try {
        const serialized = JSON.stringify(value);
        if (serialized && serialized !== "{}") append(serialized, depth + 1);
      } catch {
        // Fall through to the caller-provided fallback.
      }
    }
  };

  append(error);
  return fragments.join("\n").trim() || fallback;
}

import { LOCAL_OCR_MODEL, type OcrModelName } from "./ocrModels";
export { LOCAL_OCR_MODEL, type OcrModelName } from "./ocrModels";

/** The local engine as the backend reports it (get_ocr_runtime_status and the model commands). */
export interface OcrRuntimeStatus {
  engine: OcrModelName;
  modelInstalled: boolean;
  modelVersion: string | null;
  modelPath: string | null;
  /** what is wrong with an installed model pack (missing or damaged files); empty when it is sound */
  modelProblems: string[];
  /** where recognition runs now */
  device: "gpu" | "cpu";
  /** whether this platform offers the GPU switch (not on macOS) */
  gpuAvailable: boolean;
  /** the GPU switch */
  gpuRequested: boolean;
  gpuName: string | null;
  /** why the GPU was asked for but the CPU runs */
  gpuFallbackReason: string | null;
  warm: boolean;
  downloadUrl: string;
  downloadSizeBytes: number;
  message: string | null;
}

export type OcrModelDownloadState =
  | "idle"
  | "downloading"
  | "verifying"
  | "installing"
  | "complete"
  | "cancelled"
  | "failed";

export interface OcrModelDownloadSnapshot {
  model: OcrModelName;
  state: OcrModelDownloadState;
  downloadedBytes: number;
  totalBytes: number;
  percent: number;
  speedBytesPerSecond: number;
  etaSeconds: number | null;
  message: string;
  error: string | null;
}

export interface OcrFormulaResult {
  latex: string;
}

/** A local result's row with its kind, as its LaTeX decides it: a display formula, or a line of text with
 *  its inline formulas (the text as \\text{…}, how the formula editor stores an inline row). */
export interface OcrLineResult {
  latex: string;
  mode: "inline" | "display";
}

export interface OcrRecognitionProgress {
  event: "progress";
  id: string;
  /** local: preprocess, detect, recognize-text, recognize-formulas, layout, model-wait; online services their own */
  stage:
    | "preprocess"
    | "detect"
    | "recognize-text"
    | "recognize-formulas"
    | "layout"
    | "model-wait"
    | string;
  message: string;
  model: string;
}

export type OcrProviderId =
  | "local"
  | "openai-compatible"
  | "ollama"
  | "mathpix"
  | "paddleocr"
  | "simpletex";

export type RemoteOcrProviderId = Exclude<OcrProviderId, "local">;

export type OcrRecognizerSelection =
  | `local:${OcrModelName}`
  | `provider:${RemoteOcrProviderId}`;

export interface OcrRecognizerOption {
  id: OcrRecognizerSelection;
  group: "local" | "api";
  labelZh: string;
  labelEn: string;
}

export const LOCAL_OCR_SELECTION: OcrRecognizerSelection = `local:${LOCAL_OCR_MODEL.id}`;

export const OCR_RECOGNIZER_OPTIONS: readonly OcrRecognizerOption[] = [
  {
    id: LOCAL_OCR_SELECTION,
    group: "local",
    labelZh: LOCAL_OCR_MODEL.labelZh,
    labelEn: LOCAL_OCR_MODEL.labelEn,
  },
  {
    id: "provider:openai-compatible",
    group: "api",
    labelZh: "OpenAI 兼容 API",
    labelEn: "OpenAI-compatible API",
  },
  {
    id: "provider:ollama",
    group: "api",
    labelZh: "Ollama",
    labelEn: "Ollama",
  },
  {
    id: "provider:mathpix",
    group: "api",
    labelZh: "Mathpix",
    labelEn: "Mathpix",
  },
  {
    id: "provider:paddleocr",
    group: "api",
    labelZh: "PaddleOCR 星河 API",
    labelEn: "PaddleOCR AI Studio",
  },
  {
    id: "provider:simpletex",
    group: "api",
    labelZh: "SimpleTex",
    labelEn: "SimpleTex",
  },
];

export function ocrProviderDisplayLabel(provider: OcrProviderId, isEn: boolean) {
  const option = OCR_RECOGNIZER_OPTIONS.find(
    (item) => item.id === `provider:${provider}`,
  );
  if (option) return isEn ? option.labelEn : option.labelZh;
  return isEn ? LOCAL_OCR_MODEL.labelEn : LOCAL_OCR_MODEL.labelZh;
}

export function ocrRecognizerSelection(provider: OcrProviderId): OcrRecognizerSelection {
  return provider === "local"
    ? LOCAL_OCR_SELECTION
    : (`provider:${provider}` as OcrRecognizerSelection);
}

export function parseOcrRecognizerSelection(value: string): {
  provider: OcrProviderId;
} | null {
  if (value === LOCAL_OCR_SELECTION) return { provider: "local" };
  if (value.startsWith("provider:")) {
    const provider = value.slice("provider:".length) as OcrProviderId;
    if (
      provider !== "local" &&
      OCR_RECOGNIZER_OPTIONS.some((item) => item.id === `provider:${provider}`)
    ) {
      return { provider };
    }
  }
  return null;
}

export type OpenAiCompatibleProtocol = "responses" | "chat-completions";
export type PaddleOcrApiModel =
  | "PaddleOCR-VL-1.6";

export const PADDLE_OCR_API_MODELS: readonly PaddleOcrApiModel[] = [
  "PaddleOCR-VL-1.6",
] as const;

export type SimpleTexApiModel = "standard" | "turbo";

export const SIMPLETEX_API_MODELS: readonly SimpleTexApiModel[] = [
  "standard",
  "turbo",
] as const;

// A secret's "has..." flag is null when the configuration was saved by a version that did not record it (macOS keeps
// the secrets in the Keychain and does not read them just to find out).
export interface OcrProviderConfiguration {
  activeProvider: OcrProviderId;
  openAiCompatible: {
    protocol: OpenAiCompatibleProtocol;
    baseUrl: string;
    model: string;
    prompt: string;
    hasApiKey: boolean | null;
  };
  ollama: {
    baseUrl: string;
    model: string;
    prompt: string;
  };
  mathpix: {
    baseUrl: string;
    appId: string;
    hasAppKey: boolean | null;
  };
  paddleOcr: {
    model: PaddleOcrApiModel;
    hasAccessToken: boolean | null;
  };
  simpleTex: {
    model: SimpleTexApiModel;
    hasAccessToken: boolean | null;
  };
}

export interface OcrProviderConfigurationUpdate {
  activeProvider: OcrProviderId;
  openAiCompatible: {
    protocol: OpenAiCompatibleProtocol;
    baseUrl: string;
    model: string;
    prompt: string;
    apiKey?: string;
    clearApiKey?: boolean;
  };
  ollama: {
    baseUrl: string;
    model: string;
    prompt: string;
  };
  mathpix: {
    baseUrl: string;
    appId: string;
    appKey?: string;
    clearAppKey?: boolean;
  };
  paddleOcr: {
    model: PaddleOcrApiModel;
    accessToken?: string;
    clearAccessToken?: boolean;
  };
  simpleTex: {
    model: SimpleTexApiModel;
    accessToken?: string;
    clearAccessToken?: boolean;
  };
}

export interface OcrRecognitionResult {
  provider: OcrProviderId | string;
  model: string;
  elapsedMs: number;
  processedWidth: number;
  processedHeight: number;
  /** one LaTeX row a line (text in a line as \\text{…}): the formula editor, Anywhere, Office, silent OCR */
  formulas: OcrFormulaResult[];
  /** local results: the recognised page as Markdown (text with $…$ / $$…$$), what document mode inserts */
  markdown?: string;
  /** local results: the rows with their kind (formula mode); the text the model put at a formula's edge is
   *  outside it */
  lines?: OcrLineResult[];
  /** local results: the engine's layout blocks */
  blocks?: unknown[];
}

/** The Markdown of a result for document mode; null when it has none (online services): then its formulas. */
export function ocrResultMarkdown(result: Pick<OcrRecognitionResult, "markdown">): string | null {
  const markdown = result.markdown?.replace(/\r\n?/g, "\n").trim();
  return markdown ? markdown : null;
}

/** A local result's rows with their kind for the formula editor; null when it has none (online services):
 *  then its formula rows. */
export function ocrResultLines(result: Pick<OcrRecognitionResult, "lines">): OcrLineResult[] | null {
  const lines = (result.lines ?? []).filter((line) => line.latex.trim());
  return lines.length ? lines : null;
}

const OCR_MULTILINE_ENVIRONMENTS = new Set([
  "align",
  "align*",
  "aligned",
  "alignedat",
  "gather",
  "gather*",
  "gathered",
  "split",
  "multline",
  "multline*",
]);

const OCR_TRANSPARENT_DISPLAY_ENVIRONMENTS = new Set([
  "equation",
  "equation*",
  "displaymath",
]);

function isEscapedLatexCharacter(value: string, index: number) {
  let slashCount = 0;
  for (let cursor = index - 1; cursor >= 0 && value[cursor] === "\\"; cursor -= 1) {
    slashCount += 1;
  }
  return slashCount % 2 === 1;
}

function findUnescapedDollar(value: string, startIndex = 0) {
  for (let index = Math.max(0, startIndex); index < value.length; index += 1) {
    if (value[index] !== "$" || isEscapedLatexCharacter(value, index)) continue;
    return index;
  }
  return -1;
}

function stripOcrOuterMathDelimiter(value: string) {
  const trimmed = value.trim();
  const pairs = [
    ["$$", "$$"],
    ["\\[", "\\]"],
    ["\\(", "\\)"],
    ["$", "$"],
  ] as const;
  for (const [opening, closing] of pairs) {
    if (
      !trimmed.startsWith(opening) ||
      !trimmed.endsWith(closing) ||
      trimmed.length <= opening.length + closing.length
    ) {
      continue;
    }
    const inner = trimmed.slice(opening.length, -closing.length);
    if (
      opening.includes("$") &&
      findUnescapedDollar(inner, 0) >= 0
    ) {
      // Multiple independently delimited rows must be split first; do not treat
      // the first opening dollar and last closing dollar as one giant formula.
      continue;
    }
    return inner.trim();
  }
  return trimmed;
}

function readOcrOuterEnvironment(value: string) {
  const match = value
    .trim()
    .match(/^\\begin\{([^{}]+)\}([\s\S]*)\\end\{\1\}$/);
  if (!match) return null;
  return { name: match[1].trim(), body: match[2].trim() };
}

function encodeTopLevelOcrAlignmentMarkers(value: string) {
  let result = "";
  let braceDepth = 0;
  const environments: string[] = [];
  for (let index = 0; index < value.length; index += 1) {
    const rest = value.slice(index);
    const environment = rest.match(/^\\(begin|end)\{([^{}]+)\}/);
    if (environment) {
      const token = environment[0];
      const name = environment[2];
      result += token;
      if (environment[1] === "begin") environments.push(name);
      else {
        const position = environments.lastIndexOf(name);
        if (position >= 0) environments.splice(position, 1);
      }
      index += token.length - 1;
      continue;
    }
    const character = value[index];
    if (character === "{" && !isEscapedLatexCharacter(value, index)) braceDepth += 1;
    else if (character === "}" && !isEscapedLatexCharacter(value, index)) {
      braceDepth = Math.max(0, braceDepth - 1);
    }
    if (
      character === "&" &&
      !isEscapedLatexCharacter(value, index) &&
      braceDepth === 0 &&
      environments.length === 0
    ) {
      result += VISUALTEX_ALIGNMENT_MARKER_LATEX;
      continue;
    }
    result += character;
  }
  return result.trim();
}

function splitTopLevelOcrRows(value: string) {
  const rows: string[] = [];
  const environments: string[] = [];
  let braceDepth = 0;
  let current = "";

  const flush = () => {
    const row = encodeTopLevelOcrAlignmentMarkers(current);
    if (row) rows.push(row);
    current = "";
  };

  for (let index = 0; index < value.length; index += 1) {
    const rest = value.slice(index);
    const environment = rest.match(/^\\(begin|end)\{([^{}]+)\}/);
    if (environment) {
      const token = environment[0];
      const name = environment[2];
      current += token;
      if (environment[1] === "begin") environments.push(name);
      else {
        const position = environments.lastIndexOf(name);
        if (position >= 0) environments.splice(position, 1);
      }
      index += token.length - 1;
      continue;
    }

    const character = value[index];
    if (character === "{" && !isEscapedLatexCharacter(value, index)) {
      braceDepth += 1;
      current += character;
      continue;
    }
    if (character === "}" && !isEscapedLatexCharacter(value, index)) {
      braceDepth = Math.max(0, braceDepth - 1);
      current += character;
      continue;
    }

    const atTopLevel = braceDepth === 0 && environments.length === 0;
    if (
      atTopLevel &&
      character === "\\" &&
      value[index + 1] === "\\" &&
      !isEscapedLatexCharacter(value, index)
    ) {
      flush();
      index += 1;
      // TeX permits an optional row-spacing argument after \\; it is layout
      // metadata and must not become part of the next independently editable row.
      let cursor = index + 1;
      while (cursor < value.length && /\s/.test(value[cursor])) cursor += 1;
      if (value[cursor] === "[") {
        let depth = 1;
        cursor += 1;
        while (cursor < value.length && depth > 0) {
          if (value[cursor] === "[" && !isEscapedLatexCharacter(value, cursor)) depth += 1;
          else if (value[cursor] === "]" && !isEscapedLatexCharacter(value, cursor)) depth -= 1;
          cursor += 1;
        }
      }
      index = cursor - 1;
      continue;
    }
    if (character === "\n" || character === "\r") {
      if (atTopLevel) flush();
      else if (current && !/\s$/.test(current)) current += " ";
      if (character === "\r" && value[index + 1] === "\n") index += 1;
      continue;
    }
    current += character;
  }
  flush();
  return rows;
}

export function splitOcrLatexIntoFormulaLines(value: string): string[] {
  let current = String(value ?? "").replace(/\r\n?/g, "\n").trim();
  if (!current) return [];

  for (let attempt = 0; attempt < 4; attempt += 1) {
    const withoutDelimiter = stripOcrOuterMathDelimiter(current);
    if (withoutDelimiter !== current) {
      current = withoutDelimiter;
      continue;
    }
    const environment = readOcrOuterEnvironment(current);
    if (!environment) break;
    if (OCR_TRANSPARENT_DISPLAY_ENVIRONMENTS.has(environment.name)) {
      current = environment.body;
      continue;
    }
    if (OCR_MULTILINE_ENVIRONMENTS.has(environment.name)) {
      return splitTopLevelOcrRows(environment.body);
    }
    // the formula model writes some multi-line derivations as an array of one column, or of a right and a left
    // column ({rl}, like aligned); wider arrays are tables and stay one formula
    const rowsArray = environment.name === "array" ? /^\{\s*(l|c|r|r\s*l)\s*\}([\s\S]*)$/.exec(environment.body) : null;
    if (rowsArray) {
      const rows = splitTopLevelOcrRows(rowsArray[2]);
      if (rows.length > 1) return rows;
    }
    break;
  }

  return splitTopLevelOcrRows(current)
    .map((row) => stripOcrOuterMathDelimiter(row))
    .filter(Boolean);
}

export function normalizeOcrFormulaLines(
  formulas: readonly (OcrFormulaResult | string)[],
): string[] {
  return formulas.flatMap((formula) =>
    splitOcrLatexIntoFormulaLines(
      typeof formula === "string" ? formula : formula.latex,
    ),
  );
}

export function normalizeOcrFormulaText(value: string): string[] {
  return splitOcrLatexIntoFormulaLines(value);
}

/** What the local engine reads an image as: one formula, or a page of text and formulas (document mode). */
export type OcrReadMode = "formula" | "document";

export interface OcrImageRequest {
  bytes: number[];
  extension: string;
  model: OcrModelName;
  /** local engine only; absent = "formula" */
  mode?: OcrReadMode;
}

const SUPPORTED_EXTENSIONS = new Set([
  "png",
  "jpg",
  "jpeg",
  "webp",
  "bmp",
  "tif",
  "tiff",
]);

export const isTauriEnvironment = () =>
  configuredTransport?.environment === "desktop" && isTauri();

export const isOfficeCompanionEnvironment = () => {
  if (typeof window === "undefined" || typeof document === "undefined") {
    return false;
  }
  const token =
    window.__VISUALTEX_INSTALL_TOKEN__ ??
    document
      .querySelector<HTMLMetaElement>('meta[name="visualtex-install-token"]')
      ?.content;
  return (
    configuredTransport?.environment === "office" &&
    window.location.protocol === "https:" &&
    window.location.hostname === "127.0.0.1" &&
    // the companion's port: 43127, or another one when that is taken or reserved
    window.location.port !== "" &&
    typeof token === "string" &&
    token.length >= 32
  );
};

export function getImageExtension(file: File): string {
  const fromName = file.name.split(".").pop()?.toLocaleLowerCase() ?? "";
  if (SUPPORTED_EXTENSIONS.has(fromName)) return fromName;

  const mimeMap: Record<string, string> = {
    "image/png": "png",
    "image/jpeg": "jpg",
    "image/webp": "webp",
    "image/bmp": "bmp",
    "image/tiff": "tiff",
  };
  const fromMime = mimeMap[file.type];
  if (fromMime) return fromMime;
  throw new Error("不支持该图片格式，请使用 PNG、JPEG、WebP、BMP 或 TIFF");
}

export function validateOcrImage(file: File) {
  getImageExtension(file);
  if (file.size <= 0) throw new Error("图片文件为空");
  if (file.size > 20 * 1024 * 1024) {
    throw new Error("图片不能超过 20 MB");
  }
}

export async function fileToOcrRequest(file: File, mode: OcrReadMode = "formula"): Promise<OcrImageRequest> {
  validateOcrImage(file);
  const buffer = await file.arrayBuffer();
  return {
    bytes: Array.from(new Uint8Array(buffer)),
    extension: getImageExtension(file),
    model: LOCAL_OCR_MODEL.id,
    mode,
  };
}

/** Whether this app can recognize formulas at all: the desktop app, the Office editor, or the web edition's online
 *  services. */
export function isOcrAvailable() {
  return isTauriEnvironment() || isOfficeCompanionEnvironment() || configuredTransport?.environment === "web";
}

/** The recognizers this app offers: the local models where it runs them, and the online services it reaches. */
export function availableOcrRecognizerOptions(): readonly OcrRecognizerOption[] {
  return OCR_RECOGNIZER_OPTIONS.filter((option) =>
    option.group === "local"
      ? APP_FEATURES.localOcr
      : !OCR_BACKEND.remoteProviders ||
        OCR_BACKEND.remoteProviders.some((provider) => option.id === `provider:${provider}`),
  );
}

function requireOcrEnvironment() {
  if (!isOcrAvailable()) {
    throw new Error(
      "OCR 只在 VisualTeX 桌面应用或本地 Office 编辑器中可用。",
    );
  }
}

function requireDesktopOcrEnvironment() {
  if (!isTauriEnvironment()) {
    throw new Error("OCR 模型只能在 VisualTeX 桌面应用中管理。");
  }
}

// The model commands answer with the engine's status; one that answers nothing: the status read again.
async function runtimeStatusAfter(value: unknown): Promise<OcrRuntimeStatus> {
  return value === null || value === undefined
    ? getOcrRuntimeStatus(true)
    : decodeOcrRuntimeStatus(value);
}

export async function getOcrProviderConfiguration(): Promise<OcrProviderConfiguration> {
  requireOcrEnvironment();
  return decodeOcrProviderConfiguration(
    await invoke<unknown>("get_ocr_provider_configuration"),
  );
}

export async function saveOcrProviderConfiguration(
  configuration: OcrProviderConfigurationUpdate,
): Promise<OcrProviderConfiguration> {
  requireOcrEnvironment();
  return decodeOcrProviderConfiguration(
    await invoke<unknown>("save_ocr_provider_configuration", { configuration }),
  );
}

export async function setActiveOcrProvider(
  provider: OcrProviderId,
): Promise<OcrProviderConfiguration> {
  const current = await getOcrProviderConfiguration();
  if (current.activeProvider === provider) return current;
  return saveOcrProviderConfiguration({
    activeProvider: provider,
    openAiCompatible: {
      protocol: current.openAiCompatible.protocol,
      baseUrl: current.openAiCompatible.baseUrl,
      model: current.openAiCompatible.model,
      prompt: current.openAiCompatible.prompt,
    },
    ollama: {
      baseUrl: current.ollama.baseUrl,
      model: current.ollama.model,
      prompt: current.ollama.prompt,
    },
    mathpix: {
      baseUrl: current.mathpix.baseUrl,
      appId: current.mathpix.appId,
    },
    paddleOcr: {
      model: current.paddleOcr.model,
    },
    simpleTex: {
      model: current.simpleTex.model,
    },
  });
}

/** The provider configuration saved in another window (the Office editor, the main window). */
export async function listenOcrProviderConfigurationChanged(
  listener: (configuration: OcrProviderConfiguration) => void,
): Promise<UnlistenFn> {
  requireOcrEnvironment();
  return listen<unknown>("ocr-provider-configuration-changed", (event) => {
    listener(decodeOcrProviderConfiguration(event.payload));
  });
}

export async function getOcrRuntimeStatus(
  forceRefresh = false,
): Promise<OcrRuntimeStatus> {
  requireOcrEnvironment();
  return decodeOcrRuntimeStatus(
    await invoke<unknown>("get_ocr_runtime_status", { forceRefresh }),
  );
}

export async function recognizeFormulaImage(
  request: OcrImageRequest,
): Promise<OcrRecognitionResult> {
  requireOcrEnvironment();
  return decodeOcrRecognitionResult(
    await invoke<unknown>("recognize_formula_image", { request }),
  );
}

export async function cancelOcrRecognition(): Promise<void> {
  requireOcrEnvironment();
  return invoke("cancel_ocr_recognition");
}

/** Loads the local engine before the first recognition (and runs it once on the GPU). */
export async function warmupOcrModel(): Promise<void> {
  requireOcrEnvironment();
  return invoke("warmup_ocr_model");
}

export async function getOcrModelDownloadStatus(): Promise<OcrModelDownloadSnapshot | null> {
  requireDesktopOcrEnvironment();
  return decodeNullableOcrModelDownloadSnapshot(
    await invoke<unknown>("get_ocr_model_download_status"),
  );
}

export async function downloadOcrModel(): Promise<OcrRuntimeStatus> {
  requireDesktopOcrEnvironment();
  return runtimeStatusAfter(await invoke<unknown>("download_ocr_model"));
}

export async function cancelOcrModelDownload(): Promise<void> {
  requireDesktopOcrEnvironment();
  await invoke<unknown>("cancel_ocr_model_download");
}

/** Installs the model pack (.zip) the user downloaded. */
export async function installOcrModelFromFile(
  packagePath: string,
): Promise<OcrRuntimeStatus> {
  requireDesktopOcrEnvironment();
  return runtimeStatusAfter(
    await invoke<unknown>("install_ocr_model_from_file", { packagePath }),
  );
}

export async function removeOcrModel(): Promise<OcrRuntimeStatus> {
  requireDesktopOcrEnvironment();
  return runtimeStatusAfter(await invoke<unknown>("remove_ocr_model"));
}

/** The 识别 menu's 保留编号: whether results keep their equation numbers (\\tag); saved in the backend, which
 *  applies it to every recognition (formula and document mode, background OCR, Office, Anywhere). */
export async function getOcrKeepEquationNumbers(): Promise<boolean> {
  requireDesktopOcrEnvironment();
  const keep = await invoke<unknown>("get_ocr_keep_equation_numbers");
  if (typeof keep !== "boolean") throw new Error("VisualTeX OCR returned an invalid equation-number setting");
  return keep;
}

export async function setOcrKeepEquationNumbers(keep: boolean): Promise<boolean> {
  requireDesktopOcrEnvironment();
  const saved = await invoke<unknown>("set_ocr_keep_equation_numbers", { keep });
  if (typeof saved !== "boolean") throw new Error("VisualTeX OCR returned an invalid equation-number setting");
  return saved;
}

/** The GPU switch: the backend falls back to the CPU when the GPU cannot run the models (the status says why). */
export async function setOcrDevice(useGpu: boolean): Promise<OcrRuntimeStatus> {
  requireDesktopOcrEnvironment();
  return runtimeStatusAfter(await invoke<unknown>("set_ocr_device", { useGpu }));
}

export async function listenOcrModelDownloadProgress(
  listener: (progress: OcrModelDownloadSnapshot) => void,
): Promise<UnlistenFn> {
  requireDesktopOcrEnvironment();
  return listen<unknown>("ocr-model-download-progress", (event) => {
    listener(decodeOcrModelDownloadSnapshot(event.payload));
  });
}

export async function listenOcrRecognitionProgress(
  listener: (progress: OcrRecognitionProgress) => void,
): Promise<UnlistenFn> {
  requireOcrEnvironment();
  return listen<unknown>("ocr-recognition-progress", (event) => {
    listener(decodeOcrRecognitionProgress(event.payload));
  });
}
