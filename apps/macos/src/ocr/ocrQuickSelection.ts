import {
  LOCAL_OCR_MODEL,
  type OcrProviderConfiguration,
  type OcrProviderConfigurationUpdate,
  type OcrProviderId,
  type SimpleTexApiModel,
} from "../../../shared/visualtex-app/src/ocr/ocrService";

export type OcrQuickSelectionGroup = "local" | "api";

export interface OcrQuickSelectionOption {
  id: string;
  group: OcrQuickSelectionGroup;
  labelZh: string;
  labelEn: string;
}

export type ParsedOcrQuickSelection =
  | { kind: "local" }
  | {
      kind: "provider";
      provider: Exclude<OcrProviderId, "local">;
      simpleTexModel?: SimpleTexApiModel;
    };

const API_PROVIDERS = new Set<Exclude<OcrProviderId, "local">>([
  "openai-compatible",
  "ollama",
  "mathpix",
  "paddleocr",
  "simpletex",
]);

export const LOCAL_OCR_QUICK_CONFIGURATION: OcrProviderConfiguration = {
  activeProvider: "local",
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

export const LOCAL_OCR_QUICK_SELECTION_ID = `local:${LOCAL_OCR_MODEL.id}`;

export function providerOcrSelectionId(
  provider: Exclude<OcrProviderId, "local">,
  simpleTexModel?: SimpleTexApiModel,
) {
  return simpleTexModel
    ? `provider:${provider}:${simpleTexModel}`
    : `provider:${provider}`;
}

export function parseOcrQuickSelection(
  value: string,
): ParsedOcrQuickSelection | null {
  const [kind, identifier, detail, ...extra] = value.split(":");
  if (extra.length > 0) return null;
  if (kind === "local") {
    return identifier === LOCAL_OCR_MODEL.id && detail === undefined ? { kind: "local" } : null;
  }
  if (
    kind !== "provider" ||
    !API_PROVIDERS.has(identifier as Exclude<OcrProviderId, "local">)
  ) {
    return null;
  }
  const provider = identifier as Exclude<OcrProviderId, "local">;
  if (provider === "simpletex") {
    if (detail !== "standard" && detail !== "turbo") return null;
    return { kind: "provider", provider, simpleTexModel: detail };
  }
  return detail === undefined ? { kind: "provider", provider } : null;
}

export function activeOcrQuickSelectionId(configuration: OcrProviderConfiguration) {
  if (configuration.activeProvider === "local") {
    return LOCAL_OCR_QUICK_SELECTION_ID;
  }
  if (configuration.activeProvider === "simpletex") {
    return providerOcrSelectionId(
      "simpletex",
      configuration.simpleTex.model,
    );
  }
  return providerOcrSelectionId(configuration.activeProvider);
}

function configuredModelLabel(model: string, isEn: boolean) {
  const normalized = model.trim();
  return normalized || (isEn ? "not configured" : "未配置");
}

export function buildOcrQuickSelectionOptions(
  configuration: OcrProviderConfiguration,
): OcrQuickSelectionOption[] {
  const localOptions: OcrQuickSelectionOption[] = [
    {
      id: LOCAL_OCR_QUICK_SELECTION_ID,
      group: "local",
      labelZh: LOCAL_OCR_MODEL.labelZh,
      labelEn: LOCAL_OCR_MODEL.labelEn,
    },
  ];
  const openAiModelZh = configuredModelLabel(
    configuration.openAiCompatible.model,
    false,
  );
  const openAiModelEn = configuredModelLabel(
    configuration.openAiCompatible.model,
    true,
  );
  const ollamaModelZh = configuredModelLabel(configuration.ollama.model, false);
  const ollamaModelEn = configuredModelLabel(configuration.ollama.model, true);
  const mathpixReady = Boolean(
    configuration.mathpix.appId.trim() && configuration.mathpix.hasAppKey !== false,
  );
  const paddleReady = configuration.paddleOcr.hasAccessToken !== false;
  const simpleTexReady = configuration.simpleTex.hasAccessToken !== false;

  return [
    ...localOptions,
    {
      id: providerOcrSelectionId("openai-compatible"),
      group: "api",
      labelZh: `OpenAI 兼容 · ${openAiModelZh}`,
      labelEn: `OpenAI compatible · ${openAiModelEn}`,
    },
    {
      id: providerOcrSelectionId("ollama"),
      group: "api",
      labelZh: `Ollama · ${ollamaModelZh}`,
      labelEn: `Ollama · ${ollamaModelEn}`,
    },
    {
      id: providerOcrSelectionId("mathpix"),
      group: "api",
      labelZh: mathpixReady ? "Mathpix" : "Mathpix · 未配置",
      labelEn: mathpixReady ? "Mathpix" : "Mathpix · not configured",
    },
    {
      id: providerOcrSelectionId("paddleocr"),
      group: "api",
      labelZh: paddleReady
        ? `PaddleOCR · ${configuration.paddleOcr.model}`
        : "PaddleOCR · 未配置",
      labelEn: paddleReady
        ? `PaddleOCR · ${configuration.paddleOcr.model}`
        : "PaddleOCR · not configured",
    },
    {
      id: providerOcrSelectionId("simpletex", "standard"),
      group: "api",
      labelZh: simpleTexReady
        ? "SimpleTex · 标准模型"
        : "SimpleTex 标准 · 未配置",
      labelEn: simpleTexReady
        ? "SimpleTex · Standard"
        : "SimpleTex Standard · not configured",
    },
    {
      id: providerOcrSelectionId("simpletex", "turbo"),
      group: "api",
      labelZh: simpleTexReady
        ? "SimpleTex · 极速模型"
        : "SimpleTex 极速 · 未配置",
      labelEn: simpleTexReady
        ? "SimpleTex · Turbo"
        : "SimpleTex Turbo · not configured",
    },
  ];
}

export function createOcrProviderQuickUpdate(
  configuration: OcrProviderConfiguration,
  selection: Extract<ParsedOcrQuickSelection, { kind: "provider" }> | null,
): OcrProviderConfigurationUpdate {
  return {
    activeProvider: selection?.provider ?? "local",
    openAiCompatible: {
      protocol: configuration.openAiCompatible.protocol,
      baseUrl: configuration.openAiCompatible.baseUrl,
      model: configuration.openAiCompatible.model,
      prompt: configuration.openAiCompatible.prompt,
    },
    ollama: {
      baseUrl: configuration.ollama.baseUrl,
      model: configuration.ollama.model,
      prompt: configuration.ollama.prompt,
    },
    mathpix: {
      baseUrl: configuration.mathpix.baseUrl,
      appId: configuration.mathpix.appId,
    },
    paddleOcr: {
      model: configuration.paddleOcr.model,
    },
    simpleTex: {
      model: selection?.simpleTexModel ?? configuration.simpleTex.model,
    },
  };
}
