import { open as openDialog } from "@tauri-apps/plugin-dialog";
import {
  AlertCircle,
  Check,
  CheckCircle2,
  ClipboardPaste,
  Cloud,
  Copy,
  Cpu,
  Download,
  ImagePlus,
  KeyRound,
  LoaderCircle,
  Plus,
  RefreshCw,
  Save,
  ScanLine,
  Server,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import {
  type ChangeEvent,
  type DragEvent,
  useCallback,
  useEffect,
  useRef,
  useState,
} from "react";
import { MathPreview } from "./MathPreview";
import { onPlatform } from "../runtime/platformConventions";
import {
  LOCAL_OCR_MODEL,
  PADDLE_OCR_API_MODELS,
  SIMPLETEX_API_MODELS,
  cancelOcrModelDownload,
  cancelOcrRecognition,
  downloadOcrModel,
  getOcrProviderConfiguration,
  getOcrModelDownloadStatus,
  installOcrModelFromFile,
  type OcrModelDownloadSnapshot,
  type OcrProviderConfiguration,
  type OcrProviderId,
  type PaddleOcrApiModel,
  type SimpleTexApiModel,
  type OcrRecognitionProgress,
  type OcrLineResult,
  type OcrRecognitionResult,
  type OcrRuntimeStatus,
  fileToOcrRequest,
  formatOcrError,
  getOcrRuntimeStatus,
  isOfficeCompanionEnvironment,
  isTauriEnvironment,
  listenOcrModelDownloadProgress,
  listenOcrRecognitionProgress,
  normalizeOcrFormulaLines,
  normalizeOcrFormulaText,
  ocrResultLines,
  ocrResultMarkdown,
  recognizeFormulaImage,
  removeOcrModel,
  saveOcrProviderConfiguration,
  setOcrDevice,
  warmupOcrModel,
  validateOcrImage,
} from "../ocr/ocrService";

export interface OcrDialogProps {
  open: boolean;
  language: "cn" | "en";
  onClose: () => void;
  onInsert: (latex: string) => void;
  onAppend: (latex: string) => void;
  /** Formula mode: a local result's rows with their kind, when the shown rows were not edited. */
  onInsertRows?: (rows: OcrLineResult[]) => void;
  onAppendRows?: (rows: OcrLineResult[]) => void;
  /** Document mode: a local result goes in as its Markdown (text and formulas). False: the place takes formulas only
   *  (an open formula), and the result's formula rows go in through onInsert. */
  onInsertMarkdown?: (markdown: string) => boolean;
  /** Document mode: whether the caret's place takes a page now; then the image is read as a page (text and
   *  formulas), otherwise as one formula. */
  readsPage?: () => boolean;
  onNotify: (message: string) => void;
  onProviderConfigurationChange?: (configuration: OcrProviderConfiguration) => void;
}

function readableBytes(bytes: number) {
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
  if (bytes < 1024 * 1024 * 1024) return (bytes / 1024 / 1024).toFixed(1) + " MB";
  return (bytes / 1024 / 1024 / 1024).toFixed(2) + " GB";
}

function readableEta(seconds: number | null) {
  if (seconds === null || !Number.isFinite(seconds)) return "";
  if (seconds < 60) return `${Math.max(0, Math.round(seconds))}s`;
  const minutes = Math.floor(seconds / 60);
  const remainder = Math.round(seconds % 60);
  return `${minutes}m ${remainder}s`;
}

function readError(error: unknown) {
  return formatOcrError(error);
}

function credentialStatusLabel(status: boolean | null, isEn: boolean, clearing: boolean) {
  if (clearing || status === false) return "";
  if (status === true) return isEn ? " · saved" : " · 已保存";
  return isEn ? " · not checked" : " · 未确认";
}

const FALLBACK_OCR_PROVIDER_CONFIGURATION: OcrProviderConfiguration = {
  activeProvider: "local",
  openAiCompatible: {
    protocol: "responses",
    baseUrl: "https://api.openai.com/v1",
    model: "",
    prompt:
      'Read every mathematical formula in this image in visual order. Return JSON only in the exact form {"formulas":[{"latex":"..."}]}. Return each independent visual formula row as a separate formulas-array item; keep matrices and cases as one item. Use valid LaTeX without markdown fences or surrounding dollar delimiters.',
    hasApiKey: false,
  },
  ollama: {
    baseUrl: "http://127.0.0.1:11434",
    model: "",
    prompt:
      'Read every mathematical formula in this image in visual order. Return JSON only in the exact form {"formulas":[{"latex":"..."}]}. Return each independent visual formula row as a separate formulas-array item; keep matrices and cases as one item. Use valid LaTeX without markdown fences or surrounding dollar delimiters.',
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

function normalizeResultLatex(value: string) {
  return normalizeOcrFormulaText(value).join("\n");
}

function providerLabel(provider: OcrProviderId, isEn: boolean) {
  switch (provider) {
    case "openai-compatible":
      return isEn ? "OpenAI-compatible API" : "OpenAI 兼容 API";
    case "ollama":
      return "Ollama";
    case "mathpix":
      return "Mathpix";
    case "paddleocr":
      return isEn ? "PaddleOCR AI Studio" : "PaddleOCR 星河 API";
    case "simpletex":
      return "SimpleTex";
    default:
      return isEn ? LOCAL_OCR_MODEL.labelEn : LOCAL_OCR_MODEL.labelZh;
  }
}

function hasTauriWebviewRuntime() {
  const internals = (
    window as Window & {
      __TAURI_INTERNALS__?: { metadata?: unknown };
    }
  ).__TAURI_INTERNALS__;
  return Boolean(internals?.metadata);
}

function isModelDownloadActive(download: OcrModelDownloadSnapshot | null) {
  return (
    download?.state === "downloading" ||
    download?.state === "verifying" ||
    download?.state === "installing"
  );
}

export function OcrDialog({
  open,
  language,
  onClose,
  onInsert,
  onAppend,
  onInsertRows,
  onAppendRows,
  onInsertMarkdown,
  readsPage,
  onNotify,
  onProviderConfigurationChange,
}: OcrDialogProps) {
  const isEn = language === "en";
  const dialogRef = useRef<HTMLElement>(null);
  const previousFocusRef = useRef<HTMLElement | null>(null);
  const recognizingRef = useRef(false);
  const cancellingRef = useRef(false);
  const modelCancelRequestedRef = useRef(false);
  const runtimeRequestGenerationRef = useRef(0);
  const providerRequestGenerationRef = useRef(0);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const objectUrlRef = useRef<string | null>(null);
  const [runtime, setRuntime] = useState<OcrRuntimeStatus | null>(null);
  const [providerConfiguration, setProviderConfiguration] =
    useState<OcrProviderConfiguration>(FALLBACK_OCR_PROVIDER_CONFIGURATION);
  const [providerLoaded, setProviderLoaded] = useState(false);
  const [providerDirty, setProviderDirty] = useState(false);
  const [savingProvider, setSavingProvider] = useState(false);
  const [openAiApiKey, setOpenAiApiKey] = useState("");
  const [clearOpenAiApiKey, setClearOpenAiApiKey] = useState(false);
  const [mathpixAppKey, setMathpixAppKey] = useState("");
  const [clearMathpixAppKey, setClearMathpixAppKey] = useState(false);
  const [paddleOcrAccessToken, setPaddleOcrAccessToken] = useState("");
  const [clearPaddleOcrAccessToken, setClearPaddleOcrAccessToken] = useState(false);
  const [simpleTexAccessToken, setSimpleTexAccessToken] = useState("");
  const [clearSimpleTexAccessToken, setClearSimpleTexAccessToken] = useState(false);
  const [modelDownload, setModelDownload] = useState<OcrModelDownloadSnapshot | null>(null);
  const [modelBusy, setModelBusy] = useState(false);
  const [deviceBusy, setDeviceBusy] = useState(false);
  const [checkingRuntime, setCheckingRuntime] = useState(false);
  const [file, setFile] = useState<File | null>(null);
  const [previewUrl, setPreviewUrl] = useState("");
  const [imageSize, setImageSize] = useState({ width: 0, height: 0 });
  const [dragging, setDragging] = useState(false);
  const [recognizing, setRecognizing] = useState(false);
  const [cancelling, setCancelling] = useState(false);
  const [recognitionSeconds, setRecognitionSeconds] = useState(0);
  const [recognitionProgress, setRecognitionProgress] =
    useState<OcrRecognitionProgress | null>(null);
  const [result, setResult] = useState<OcrRecognitionResult | null>(null);
  // the result as it is edited: formula rows (LaTeX), or in document mode a local result's Markdown
  const [latex, setLatex] = useState("");
  const [markdownResult, setMarkdownResult] = useState(false);
  const [error, setError] = useState("");
  const [copied, setCopied] = useState(false);

  const desktop = isTauriEnvironment();
  const modelInstalled = Boolean(runtime?.modelInstalled);
  const modelProblems = runtime?.modelProblems ?? [];
  const modelReady = modelInstalled && modelProblems.length === 0;
  const modelDownloadActive = isModelDownloadActive(modelDownload);
  const modelDownloadStopped =
    modelDownload?.state === "failed" || modelDownload?.state === "cancelled";
  const downloadSizeBytes = runtime?.downloadSizeBytes ?? 0;
  const activeProvider = providerConfiguration.activeProvider;
  const usingLocalProvider = activeProvider === "local";
  const activeProviderLabel = providerLabel(activeProvider, isEn);
  const localLabel = isEn ? LOCAL_OCR_MODEL.labelEn : LOCAL_OCR_MODEL.labelZh;

  const applyRuntimeStatus = useCallback((nextRuntime: OcrRuntimeStatus) => {
    // Invalidate any older status request that may still be resolving: it must not overwrite this one.
    runtimeRequestGenerationRef.current += 1;
    setCheckingRuntime(false);
    setRuntime(nextRuntime);
  }, []);

  const clearObjectUrl = useCallback(() => {
    if (objectUrlRef.current) {
      URL.revokeObjectURL(objectUrlRef.current);
      objectUrlRef.current = null;
    }
  }, []);

  const refreshRuntime = useCallback(async (forceRefresh = false) => {
    const requestGeneration = ++runtimeRequestGenerationRef.current;
    if (!isTauriEnvironment() && !isOfficeCompanionEnvironment()) {
      if (requestGeneration === runtimeRequestGenerationRef.current) {
        setRuntime({
          engine: LOCAL_OCR_MODEL.id,
          modelInstalled: false,
          modelVersion: null,
          modelPath: null,
          modelProblems: [],
          device: "cpu",
          gpuAvailable: false,
          gpuRequested: false,
          gpuName: null,
          gpuFallbackReason: null,
          warm: false,
          downloadUrl: "",
          downloadSizeBytes: 0,
          message: isEn ? "OCR is available in the desktop app." : "OCR 仅在桌面应用中可用。",
        });
      }
      return;
    }

    setCheckingRuntime(true);
    try {
      const nextRuntime = await getOcrRuntimeStatus(forceRefresh);
      if (requestGeneration === runtimeRequestGenerationRef.current) {
        setRuntime(nextRuntime);
      }
    } catch (runtimeError) {
      if (requestGeneration === runtimeRequestGenerationRef.current) {
        setError(readError(runtimeError));
      }
    } finally {
      if (requestGeneration === runtimeRequestGenerationRef.current) {
        setCheckingRuntime(false);
      }
    }
  }, [isEn]);

  const refreshModelDownload = useCallback(async () => {
    if (!isTauriEnvironment()) return;
    try {
      setModelDownload(await getOcrModelDownloadStatus());
    } catch {
      setModelDownload(null);
    }
  }, []);

  const refreshProviderConfiguration = useCallback(async () => {
    const requestGeneration = ++providerRequestGenerationRef.current;
    if (!isTauriEnvironment() && !isOfficeCompanionEnvironment()) {
      if (requestGeneration === providerRequestGenerationRef.current) {
        setProviderConfiguration(FALLBACK_OCR_PROVIDER_CONFIGURATION);
        setProviderLoaded(true);
        setProviderDirty(false);
      }
      return;
    }
    try {
      const configuration = await getOcrProviderConfiguration();
      if (requestGeneration !== providerRequestGenerationRef.current) return;
      setProviderConfiguration(configuration);
      onProviderConfigurationChange?.(configuration);
      setOpenAiApiKey("");
      setClearOpenAiApiKey(false);
      setMathpixAppKey("");
      setClearMathpixAppKey(false);
      setPaddleOcrAccessToken("");
      setClearPaddleOcrAccessToken(false);
      setSimpleTexAccessToken("");
      setClearSimpleTexAccessToken(false);
      setProviderDirty(false);
    } catch (providerError) {
      if (requestGeneration !== providerRequestGenerationRef.current) return;
      // Keep a complete editable fallback visible so a damaged native provider
      // configuration can be repaired by one explicit Save instead of trapping
      // the user behind a permanently disabled settings screen.
      setProviderConfiguration(FALLBACK_OCR_PROVIDER_CONFIGURATION);
      setOpenAiApiKey("");
      setClearOpenAiApiKey(false);
      setMathpixAppKey("");
      setClearMathpixAppKey(false);
      setPaddleOcrAccessToken("");
      setClearPaddleOcrAccessToken(false);
      setSimpleTexAccessToken("");
      setClearSimpleTexAccessToken(false);
      setProviderDirty(true);
      setError(readError(providerError));
    } finally {
      if (requestGeneration === providerRequestGenerationRef.current) {
        setProviderLoaded(true);
      }
    }
  }, [onProviderConfigurationChange]);

  const updateProviderConfiguration = useCallback(
    (update: (current: OcrProviderConfiguration) => OcrProviderConfiguration) => {
      setProviderConfiguration(update);
      setProviderDirty(true);
    },
    [],
  );

  const handleSaveProviderConfiguration = useCallback(async () => {
    if (!isTauriEnvironment() && !isOfficeCompanionEnvironment()) return;
    setSavingProvider(true);
    setError("");
    try {
      const saved = await saveOcrProviderConfiguration({
        activeProvider: providerConfiguration.activeProvider,
        openAiCompatible: {
          protocol: providerConfiguration.openAiCompatible.protocol,
          baseUrl: providerConfiguration.openAiCompatible.baseUrl,
          model: providerConfiguration.openAiCompatible.model,
          prompt: providerConfiguration.openAiCompatible.prompt,
          apiKey: openAiApiKey || undefined,
          clearApiKey: clearOpenAiApiKey,
        },
        ollama: {
          baseUrl: providerConfiguration.ollama.baseUrl,
          model: providerConfiguration.ollama.model,
          prompt: providerConfiguration.ollama.prompt,
        },
        mathpix: {
          baseUrl: providerConfiguration.mathpix.baseUrl,
          appId: providerConfiguration.mathpix.appId,
          appKey: mathpixAppKey || undefined,
          clearAppKey: clearMathpixAppKey,
        },
        paddleOcr: {
          model: providerConfiguration.paddleOcr.model,
          accessToken: paddleOcrAccessToken || undefined,
          clearAccessToken: clearPaddleOcrAccessToken,
        },
        simpleTex: {
          model: providerConfiguration.simpleTex.model,
          accessToken: simpleTexAccessToken || undefined,
          clearAccessToken: clearSimpleTexAccessToken,
        },
      });
      setProviderConfiguration(saved);
      onProviderConfigurationChange?.(saved);
      setOpenAiApiKey("");
      setClearOpenAiApiKey(false);
      setMathpixAppKey("");
      setClearMathpixAppKey(false);
      setPaddleOcrAccessToken("");
      setClearPaddleOcrAccessToken(false);
      setSimpleTexAccessToken("");
      setClearSimpleTexAccessToken(false);
      setProviderDirty(false);
      onNotify(
        isEn
          ? `OCR provider saved: ${providerLabel(saved.activeProvider, true)}`
          : `OCR 提供器已保存：${providerLabel(saved.activeProvider, false)}`,
      );
    } catch (providerError) {
      setError(readError(providerError));
    } finally {
      setSavingProvider(false);
    }
  }, [
    clearMathpixAppKey,
    clearOpenAiApiKey,
    clearPaddleOcrAccessToken,
    clearSimpleTexAccessToken,
    isEn,
    mathpixAppKey,
    onNotify,
    onProviderConfigurationChange,
    openAiApiKey,
    paddleOcrAccessToken,
    providerConfiguration,
    simpleTexAccessToken,
  ]);


  useEffect(() => {
    if (!open) {
      setProviderLoaded(false);
      return;
    }
    setError("");

    let cancelled = false;
    const frame = window.requestAnimationFrame(() => {
      if (cancelled) return;
      // Provider configuration is the only state every OCR mode needs; the local engine is checked only while the
      // local recognizer is active (the effect below).
      void refreshProviderConfiguration();
    });
    return () => {
      cancelled = true;
      providerRequestGenerationRef.current += 1;
      runtimeRequestGenerationRef.current += 1;
      window.cancelAnimationFrame(frame);
    };
  }, [open, refreshProviderConfiguration]);

  useEffect(() => {
    if (!open || !providerLoaded) return;
    if (!usingLocalProvider) {
      // Ignore a slow local status response if the user switches to an API while that check is still resolving.
      runtimeRequestGenerationRef.current += 1;
      setCheckingRuntime(false);
      return;
    }
    void refreshRuntime(false);
    void refreshModelDownload();
  }, [open, providerLoaded, refreshModelDownload, refreshRuntime, usingLocalProvider]);

  useEffect(() => {
    if (!open || !isTauriEnvironment() || !hasTauriWebviewRuntime()) return;
    let unlisten: (() => void) | undefined;
    let cancelled = false;
    void listenOcrModelDownloadProgress((progress) => {
      if (cancelled) return;
      if (
        modelCancelRequestedRef.current &&
        progress.state !== "cancelled" &&
        progress.state !== "failed" &&
        progress.state !== "complete"
      ) {
        return;
      }
      setModelDownload(progress);
      if (progress.state === "complete") {
        modelCancelRequestedRef.current = false;
        setModelBusy(false);
        setError("");
        void refreshRuntime(true);
      } else if (progress.state === "failed" || progress.state === "cancelled") {
        modelCancelRequestedRef.current = false;
        setModelBusy(false);
      }
    })
      .then((dispose) => {
        if (cancelled) dispose();
        else unlisten = dispose;
      })
      .catch((listenerError) => {
        if (!cancelled) {
          console.error("VisualTeX OCR model progress listener failed", listenerError);
        }
      });
    return () => {
      cancelled = true;
      unlisten?.();
    };
  }, [open, refreshRuntime]);

  useEffect(() => {
    if (!open) return;

    const handlePaste = (event: ClipboardEvent) => {
      const item = Array.from(event.clipboardData?.items ?? []).find((candidate) =>
        candidate.type.startsWith("image/"),
      );
      const pastedFile = item?.getAsFile();
      if (!pastedFile) return;
      event.preventDefault();
      try {
        validateOcrImage(pastedFile);
        clearObjectUrl();
        const nextUrl = URL.createObjectURL(pastedFile);
        objectUrlRef.current = nextUrl;
        setPreviewUrl(nextUrl);
        setFile(pastedFile);
        setImageSize({ width: 0, height: 0 });
        setResult(null);
        setLatex("");
        setError("");
      } catch (pasteError) {
        setError(readError(pasteError));
      }
    };

    window.addEventListener("paste", handlePaste);
    return () => window.removeEventListener("paste", handlePaste);
  }, [open, clearObjectUrl]);

  useEffect(
    () => () => {
      clearObjectUrl();
    },
    [clearObjectUrl],
  );

  useEffect(() => {
    if (!recognizing) return;
    setRecognitionSeconds(0);
    const startedAt = Date.now();
    const timer = window.setInterval(() => {
      setRecognitionSeconds(Math.floor((Date.now() - startedAt) / 1000));
    }, 1000);
    return () => window.clearInterval(timer);
  }, [recognizing]);

  useEffect(() => {
    recognizingRef.current = recognizing;
  }, [recognizing]);

  useEffect(() => {
    cancellingRef.current = cancelling;
  }, [cancelling]);

  const selectFile = useCallback(
    (nextFile: File) => {
      try {
        validateOcrImage(nextFile);
        clearObjectUrl();
        const nextUrl = URL.createObjectURL(nextFile);
        objectUrlRef.current = nextUrl;
        setPreviewUrl(nextUrl);
        setFile(nextFile);
        setImageSize({ width: 0, height: 0 });
        setResult(null);
        setLatex("");
        setError("");
      } catch (selectionError) {
        setError(readError(selectionError));
      }
    },
    [clearObjectUrl],
  );

  const handleFileInput = (event: ChangeEvent<HTMLInputElement>) => {
    const nextFile = event.target.files?.[0];
    if (nextFile) selectFile(nextFile);
    event.target.value = "";
  };

  const handleDrop = (event: DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setDragging(false);
    const nextFile = Array.from(event.dataTransfer.files).find((candidate) =>
      candidate.type.startsWith("image/"),
    );
    if (nextFile) selectFile(nextFile);
    else setError(isEn ? "Drop an image file here." : "请拖入图片文件。");
  };

  const handleDownloadModel = async () => {
    if (!desktop || modelBusy || modelDownloadActive) return;
    if (downloadSizeBytes > 0) {
      const confirmed = window.confirm(
        isEn
          ? `Download the OCR model (${readableBytes(downloadSizeBytes)})?`
          : `下载 OCR 模型（${readableBytes(downloadSizeBytes)}）？`,
      );
      if (!confirmed) return;
    }
    modelCancelRequestedRef.current = false;
    setModelBusy(true);
    setError("");
    try {
      applyRuntimeStatus(await downloadOcrModel());
      void warmupOcrModel().catch(() => undefined);
      onNotify(isEn ? "OCR model installed" : "OCR 模型已安装");
    } catch (downloadError) {
      const message = readError(downloadError);
      if (modelCancelRequestedRef.current || /cancel/i.test(message)) setError("");
      else setError(message);
    } finally {
      setModelBusy(false);
      void refreshModelDownload();
    }
  };

  const handleCancelModelDownload = async () => {
    modelCancelRequestedRef.current = true;
    setModelDownload((current) =>
      current
        ? {
            ...current,
            state: "cancelled",
            speedBytesPerSecond: 0,
            etaSeconds: null,
            message: isEn ? "Download cancelled" : "下载已取消",
            error: null,
          }
        : current,
    );
    setError("");
    try {
      await cancelOcrModelDownload();
    } catch (cancelError) {
      setError(readError(cancelError));
    }
  };

  const handleInstallModelFromFile = async () => {
    if (!desktop || modelBusy || modelDownloadActive) return;
    try {
      const selected = await openDialog({
        multiple: false,
        directory: false,
        filters: [{ name: "VisualTeX OCR model", extensions: ["zip"] }],
      });
      if (typeof selected !== "string") return;
      setModelBusy(true);
      setError("");
      applyRuntimeStatus(await installOcrModelFromFile(selected));
      void warmupOcrModel().catch(() => undefined);
      onNotify(isEn ? "OCR model installed" : "OCR 模型已安装");
    } catch (installError) {
      setError(readError(installError));
    } finally {
      setModelBusy(false);
    }
  };

  const handleRemoveModel = async () => {
    if (!desktop || modelBusy || modelDownloadActive || recognizing) return;
    if (!window.confirm(isEn ? "Remove the OCR model?" : "删除 OCR 模型？")) return;
    setModelBusy(true);
    setError("");
    try {
      applyRuntimeStatus(await removeOcrModel());
      setResult(null);
      setLatex("");
      onNotify(isEn ? "OCR model removed" : "OCR 模型已删除");
    } catch (removeError) {
      setError(readError(removeError));
    } finally {
      setModelBusy(false);
    }
  };

  const handleGpuChange = async (useGpu: boolean) => {
    if (!desktop || deviceBusy || recognizing) return;
    setDeviceBusy(true);
    setError("");
    try {
      const nextRuntime = await setOcrDevice(useGpu);
      applyRuntimeStatus(nextRuntime);
      if (nextRuntime.modelInstalled) void warmupOcrModel().catch(() => undefined);
    } catch (deviceError) {
      setError(readError(deviceError));
    } finally {
      setDeviceBusy(false);
    }
  };

  const handleRecognize = async () => {
    if (!file) {
      setError(isEn ? "Choose or paste a formula image first." : "请先选择或粘贴一张公式图片。");
      return;
    }
    if (!providerLoaded) {
      setError(isEn ? "OCR provider configuration is still loading." : "OCR 提供器配置仍在加载中。");
      return;
    }
    if (providerDirty) {
      setError(isEn ? "Save the provider configuration first." : "请先保存提供器配置。");
      return;
    }
    if (usingLocalProvider && !modelReady) {
      setError(isEn ? "Download or install the OCR model first." : "请先下载或安装 OCR 模型。");
      return;
    }

    setRecognizing(true);
    cancellingRef.current = false;
    setCancelling(false);
    setRecognitionProgress({
      event: "progress",
      id: "pending",
      stage: "preprocess",
      model: LOCAL_OCR_MODEL.id,
      message: usingLocalProvider
        ? isEn
          ? "Preparing the image"
          : "正在准备图片"
        : isEn
          ? `Preparing request for ${activeProviderLabel}`
          : `正在准备发送到${activeProviderLabel}`,
    });
    setResult(null);
    setLatex("");
    setMarkdownResult(false);
    setError("");

    let unlisten: (() => void) | undefined;
    try {
      unlisten = await listenOcrRecognitionProgress((progress) => {
        setRecognitionProgress(progress);
      });
      const request = await fileToOcrRequest(file, onInsertMarkdown && readsPage?.() ? "document" : "formula");
      const nextResult = await recognizeFormulaImage(request);
      const markdown = onInsertMarkdown ? ocrResultMarkdown(nextResult) : null;
      setResult(nextResult);
      setMarkdownResult(markdown !== null);
      setLatex(markdown ?? normalizeOcrFormulaLines(nextResult.formulas).join("\n"));
    } catch (recognitionError) {
      const message = readError(recognitionError);
      if (cancellingRef.current || message.includes("OCR_CANCELLED")) {
        onNotify(isEn ? "OCR recognition cancelled" : "OCR 识别已取消");
      } else {
        setError(message);
      }
    } finally {
      unlisten?.();
      setRecognizing(false);
      cancellingRef.current = false;
      setCancelling(false);
      setRecognitionProgress(null);
    }
  };

  const handleCancelRecognition = async () => {
    if (!recognizing || cancelling) return;
    cancellingRef.current = true;
    setCancelling(true);
    setRecognitionProgress((current) => ({
      event: "progress",
      id: current?.id ?? "pending",
      stage: "cancelling",
      model: current?.model ?? LOCAL_OCR_MODEL.id,
      message: isEn ? "Stopping the OCR request…" : "正在停止 OCR 请求…",
    }));
    try {
      await cancelOcrRecognition();
    } catch (cancelError) {
      setError(readError(cancelError));
      cancellingRef.current = false;
      setCancelling(false);
    }
  };

  const requestClose = () => {
    if (recognizingRef.current) void handleCancelRecognition();
    onClose();
  };

  useEffect(() => {
    if (!open) return;
    previousFocusRef.current = document.activeElement as HTMLElement | null;
    const frame = window.requestAnimationFrame(() => {
      dialogRef.current?.querySelector<HTMLElement>("button, input, select")?.focus();
    });

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        requestClose();
        return;
      }
      if (event.key !== "Tab" || !dialogRef.current) return;

      const focusable = Array.from(
        dialogRef.current.querySelectorAll<HTMLElement>(
          'button:not(:disabled), input:not(:disabled), select:not(:disabled), textarea:not(:disabled), [tabindex]:not([tabindex="-1"])',
        ),
      );
      const first = focusable[0];
      const last = focusable[focusable.length - 1];
      if (!first || !last) return;

      if (event.shiftKey && document.activeElement === first) {
        event.preventDefault();
        last.focus();
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault();
        first.focus();
      }
    };

    document.addEventListener("keydown", handleKeyDown);
    return () => {
      window.cancelAnimationFrame(frame);
      document.removeEventListener("keydown", handleKeyDown);
      previousFocusRef.current?.focus({ preventScroll: true });
    };
  }, [open]);


  // the text as it goes out: Markdown as edited, formula rows normalised
  const resultValue = () => (markdownResult ? latex.trim() : normalizeResultLatex(latex));

  /** The result's rows with their kind while the shown formula rows are as recognised (edited rows go in as text). */
  const untouchedResultLines = (value: string) =>
    result && value === normalizeResultLatex(normalizeOcrFormulaLines(result.formulas).join("\n"))
      ? ocrResultLines(result)
      : null;

  const handleCopy = async () => {
    const value = resultValue();
    if (!value) return;
    try {
      await navigator.clipboard.writeText(value);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1200);
    } catch (copyError) {
      setError(readError(copyError));
    }
  };

  /** Document mode: the Markdown; where only a formula fits (an open formula), the result's formula rows. */
  const insertMarkdownResult = (value: string) => {
    if (onInsertMarkdown?.(value)) return true;
    const rows = normalizeOcrFormulaLines(result?.formulas ?? []).join("\n");
    if (!rows) return false;
    onInsert(rows);
    return true;
  };

  const handleInsert = () => {
    const value = resultValue();
    if (!value) return;
    if (markdownResult) {
      if (!insertMarkdownResult(value)) return;
      onNotify(isEn ? "OCR result inserted" : "OCR 结果已插入");
    } else {
      const rows = untouchedResultLines(value);
      if (rows && onInsertRows) onInsertRows(rows);
      else onInsert(value);
      onNotify(isEn ? "OCR formula inserted at the cursor" : "OCR 公式已插入当前光标");
    }
    onClose();
  };

  const handleAppend = () => {
    const value = resultValue();
    if (!value) return;
    const rows = markdownResult ? null : untouchedResultLines(value);
    if (rows && onAppendRows) onAppendRows(rows);
    else onAppend(value);
    onNotify(isEn ? "OCR formula appended as a new line" : "OCR 公式已追加为新公式行");
    onClose();
  };

  if (!open) return null;

  return (
    <div
      className="modal-backdrop ocr-modal-backdrop"
      role="presentation"
      onMouseDown={requestClose}
    >
      <section
        ref={dialogRef}
        className="ocr-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="ocr-dialog-title"
        onMouseDown={(event) => event.stopPropagation()}
      >
        <header className="dialog-header ocr-dialog-header">
          <div className="ocr-heading">
            <span className="ocr-heading-icon">
              <ScanLine size={20} />
            </span>
            <div>
              <span className="eyebrow">VISUALTEX OCR</span>
              <h2 id="ocr-dialog-title">{isEn ? "Formula image recognition" : "图片公式识别"}</h2>
            </div>
          </div>
          <button
            type="button"
            className="icon-button"
            onClick={requestClose}
            aria-label={isEn ? "Close OCR" : "关闭 OCR"}
          >
            <X size={18} />
          </button>
        </header>

        <div className="ocr-dialog-body">
          <div className="ocr-input-column">
            <input
              ref={fileInputRef}
              type="file"
              className="visually-hidden"
              accept="image/png,image/jpeg,image/webp,image/bmp,image/tiff"
              onChange={handleFileInput}
            />

            <div
              className={
                "ocr-drop-zone" +
                (dragging ? " is-dragging" : "") +
                (previewUrl ? " has-image" : "")
              }
              onDragEnter={(event) => {
                event.preventDefault();
                setDragging(true);
              }}
              onDragOver={(event) => event.preventDefault()}
              onDragLeave={(event) => {
                if (event.currentTarget === event.target) setDragging(false);
              }}
              onDrop={handleDrop}
            >
              {previewUrl ? (
                <>
                  <img
                    src={previewUrl}
                    alt={isEn ? "Formula source preview" : "公式原图预览"}
                    onLoad={(event) =>
                      setImageSize({
                        width: event.currentTarget.naturalWidth,
                        height: event.currentTarget.naturalHeight,
                      })
                    }
                  />
                  <div className="ocr-image-actions">
                    <button type="button" onClick={() => fileInputRef.current?.click()}>
                      <RefreshCw size={14} />
                      {isEn ? "Replace" : "更换图片"}
                    </button>
                  </div>
                </>
              ) : (
                <div className="ocr-drop-empty">
                  <span className="ocr-drop-icon">
                    <ImagePlus size={28} />
                  </span>
                  <strong>{isEn ? "Drop an image" : "拖入图片"}</strong>
                  <button type="button" onClick={() => fileInputRef.current?.click()}>
                    <Upload size={15} />
                    {isEn ? "Choose image" : "选择图片"}
                  </button>
                  <small>
                    <ClipboardPaste size={13} />
                    {isEn ? `Paste (${onPlatform("Ctrl+V", "⌘V")})` : `粘贴（${onPlatform("Ctrl+V", "⌘V")}）`}
                  </small>
                </div>
              )}
            </div>

            {file && (
              <div className="ocr-file-meta">
                <span>{file.name || (isEn ? "Clipboard image" : "剪贴板图片")}</span>
                <span>
                  {imageSize.width > 0 ? imageSize.width + "×" + imageSize.height + " · " : ""}
                  {readableBytes(file.size)}
                </span>
              </div>
            )}

            <section className="ocr-provider-card" aria-label={isEn ? "OCR provider" : "OCR 提供器"}>
              <div className="ocr-provider-heading">
                <span className={`ocr-provider-icon${usingLocalProvider ? " is-local" : " is-api"}`}>
                  {usingLocalProvider ? <Server size={17} /> : <Cloud size={17} />}
                </span>
                <div>
                  <strong>{isEn ? "Recognition provider" : "识别提供器"}</strong>
                  <span>{activeProviderLabel}</span>
                </div>
              </div>

              <label className="ocr-provider-field">
                <span>{isEn ? "Provider" : "提供器"}</span>
                <select
                  value={activeProvider}
                  disabled={recognizing || savingProvider}
                  onChange={(event) =>
                    updateProviderConfiguration((current) => ({
                      ...current,
                      activeProvider: event.target.value as OcrProviderId,
                    }))
                  }
                >
                  <option value="local">{localLabel}</option>
                  <option value="openai-compatible">{isEn ? "OpenAI-compatible API" : "OpenAI 兼容 API"}</option>
                  <option value="ollama">Ollama</option>
                  <option value="mathpix">Mathpix</option>
                  <option value="paddleocr">{isEn ? "PaddleOCR AI Studio" : "PaddleOCR 星河 API"}</option>
                  <option value="simpletex">SimpleTex</option>
                </select>
              </label>

              {activeProvider === "openai-compatible" && (
                <div className="ocr-provider-fields">
                  <label className="ocr-provider-field">
                    <span>{isEn ? "Protocol" : "协议"}</span>
                    <select
                      value={providerConfiguration.openAiCompatible.protocol}
                      disabled={recognizing || savingProvider}
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          openAiCompatible: {
                            ...current.openAiCompatible,
                            protocol: event.target.value as "responses" | "chat-completions",
                          },
                        }))
                      }
                    >
                      <option value="responses">Responses API</option>
                      <option value="chat-completions">Chat Completions</option>
                    </select>
                  </label>
                  <label className="ocr-provider-field is-wide">
                    <span>{isEn ? "Base URL" : "基础地址"}</span>
                    <input
                      value={providerConfiguration.openAiCompatible.baseUrl}
                      disabled={recognizing || savingProvider}
                      spellCheck={false}
                      placeholder="https://api.openai.com/v1"
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          openAiCompatible: {
                            ...current.openAiCompatible,
                            baseUrl: event.target.value,
                          },
                        }))
                      }
                    />
                  </label>
                  <label className="ocr-provider-field">
                    <span>{isEn ? "Vision model" : "视觉模型"}</span>
                    <input
                      value={providerConfiguration.openAiCompatible.model}
                      disabled={recognizing || savingProvider}
                      spellCheck={false}
                      placeholder={isEn ? "Enter a model supported by the endpoint" : "填写接口支持的视觉模型"}
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          openAiCompatible: {
                            ...current.openAiCompatible,
                            model: event.target.value,
                          },
                        }))
                      }
                    />
                  </label>
                  <label className="ocr-provider-field">
                    <span>
                      {isEn ? "API key" : "API 密钥"}
                      {credentialStatusLabel(providerConfiguration.openAiCompatible.hasApiKey, isEn, clearOpenAiApiKey)}
                    </span>
                    <input
                      type="password"
                      value={openAiApiKey}
                      disabled={recognizing || savingProvider || clearOpenAiApiKey}
                      autoComplete="new-password"
                      placeholder={
                        providerConfiguration.openAiCompatible.hasApiKey !== false
                          ? isEn
                            ? "Unchanged if blank"
                            : "留空则不更改"
                          : isEn
                            ? "Optional"
                            : "可选"
                      }
                      onChange={(event) => {
                        setOpenAiApiKey(event.target.value);
                        setProviderDirty(true);
                      }}
                    />
                  </label>
                  {providerConfiguration.openAiCompatible.hasApiKey !== false && (
                    <label className="ocr-provider-clear-secret">
                      <input
                        type="checkbox"
                        checked={clearOpenAiApiKey}
                        disabled={recognizing || savingProvider}
                        onChange={(event) => {
                          setClearOpenAiApiKey(event.target.checked);
                          setProviderDirty(true);
                        }}
                      />
                      <span>{isEn ? "Remove the saved API key" : "删除已保存的 API 密钥"}</span>
                    </label>
                  )}
                  <label className="ocr-provider-field is-wide">
                    <span>{isEn ? "Recognition prompt" : "识别提示词"}</span>
                    <textarea
                      value={providerConfiguration.openAiCompatible.prompt}
                      disabled={recognizing || savingProvider}
                      spellCheck={false}
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          openAiCompatible: {
                            ...current.openAiCompatible,
                            prompt: event.target.value,
                          },
                        }))
                      }
                    />
                  </label>
                </div>
              )}

              {activeProvider === "ollama" && (
                <div className="ocr-provider-fields">
                  <label className="ocr-provider-field is-wide">
                    <span>{isEn ? "Ollama address" : "Ollama 地址"}</span>
                    <input
                      value={providerConfiguration.ollama.baseUrl}
                      disabled={recognizing || savingProvider}
                      spellCheck={false}
                      placeholder="http://127.0.0.1:11434"
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          ollama: { ...current.ollama, baseUrl: event.target.value },
                        }))
                      }
                    />
                  </label>
                  <label className="ocr-provider-field is-wide">
                    <span>{isEn ? "Vision model" : "视觉模型"}</span>
                    <input
                      value={providerConfiguration.ollama.model}
                      disabled={recognizing || savingProvider}
                      spellCheck={false}
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          ollama: { ...current.ollama, model: event.target.value },
                        }))
                      }
                    />
                  </label>
                  <label className="ocr-provider-field is-wide">
                    <span>{isEn ? "Recognition prompt" : "识别提示词"}</span>
                    <textarea
                      value={providerConfiguration.ollama.prompt}
                      disabled={recognizing || savingProvider}
                      spellCheck={false}
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          ollama: { ...current.ollama, prompt: event.target.value },
                        }))
                      }
                    />
                  </label>
                </div>
              )}

              {activeProvider === "mathpix" && (
                <div className="ocr-provider-fields">
                  <label className="ocr-provider-field is-wide">
                    <span>{isEn ? "Mathpix address" : "Mathpix 地址"}</span>
                    <input
                      value={providerConfiguration.mathpix.baseUrl}
                      disabled={recognizing || savingProvider}
                      spellCheck={false}
                      placeholder="https://api.mathpix.com"
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          mathpix: { ...current.mathpix, baseUrl: event.target.value },
                        }))
                      }
                    />
                  </label>
                  <label className="ocr-provider-field">
                    <span>app_id</span>
                    <input
                      value={providerConfiguration.mathpix.appId}
                      disabled={recognizing || savingProvider}
                      spellCheck={false}
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          mathpix: { ...current.mathpix, appId: event.target.value },
                        }))
                      }
                    />
                  </label>
                  <label className="ocr-provider-field">
                    <span>
                      app_key
                      {credentialStatusLabel(providerConfiguration.mathpix.hasAppKey, isEn, clearMathpixAppKey)}
                    </span>
                    <input
                      type="password"
                      value={mathpixAppKey}
                      disabled={recognizing || savingProvider || clearMathpixAppKey}
                      autoComplete="new-password"
                      placeholder={
                        providerConfiguration.mathpix.hasAppKey !== false
                          ? isEn
                            ? "Unchanged if blank"
                            : "留空则不更改"
                          : "app_key"
                      }
                      onChange={(event) => {
                        setMathpixAppKey(event.target.value);
                        setProviderDirty(true);
                      }}
                    />
                  </label>
                  {providerConfiguration.mathpix.hasAppKey !== false && (
                    <label className="ocr-provider-clear-secret">
                      <input
                        type="checkbox"
                        checked={clearMathpixAppKey}
                        disabled={recognizing || savingProvider}
                        onChange={(event) => {
                          setClearMathpixAppKey(event.target.checked);
                          setProviderDirty(true);
                        }}
                      />
                      <span>{isEn ? "Remove the saved app_key" : "删除已保存的 app_key"}</span>
                    </label>
                  )}
                </div>
              )}

              {activeProvider === "paddleocr" && (
                <div className="ocr-provider-fields">
                  <label className="ocr-provider-field">
                    <span>{isEn ? "PaddleOCR model" : "PaddleOCR 模型"}</span>
                    <select
                      value={providerConfiguration.paddleOcr.model}
                      disabled={recognizing || savingProvider}
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          paddleOcr: {
                            ...current.paddleOcr,
                            model: event.target.value as PaddleOcrApiModel,
                          },
                        }))
                      }
                    >
                      {PADDLE_OCR_API_MODELS.map((candidate) => (
                        <option key={candidate} value={candidate}>
                          {`${candidate} · ${isEn ? "Formula recognition" : "公式识别"}`}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="ocr-provider-field is-wide">
                    <span>
                      {isEn ? "Access token" : "访问令牌"}
                      {credentialStatusLabel(providerConfiguration.paddleOcr.hasAccessToken, isEn, clearPaddleOcrAccessToken)}
                    </span>
                    <input
                      type="password"
                      value={paddleOcrAccessToken}
                      disabled={recognizing || savingProvider || clearPaddleOcrAccessToken}
                      autoComplete="new-password"
                      placeholder={
                        providerConfiguration.paddleOcr.hasAccessToken !== false
                          ? isEn
                            ? "Unchanged if blank"
                            : "留空则不更改"
                          : "AI Studio Access Token"
                      }
                      onChange={(event) => {
                        setPaddleOcrAccessToken(event.target.value);
                        setProviderDirty(true);
                      }}
                    />
                  </label>
                  {providerConfiguration.paddleOcr.hasAccessToken !== false && (
                    <label className="ocr-provider-clear-secret">
                      <input
                        type="checkbox"
                        checked={clearPaddleOcrAccessToken}
                        disabled={recognizing || savingProvider}
                        onChange={(event) => {
                          setClearPaddleOcrAccessToken(event.target.checked);
                          setProviderDirty(true);
                        }}
                      />
                      <span>{isEn ? "Remove the saved access token" : "删除已保存的访问令牌"}</span>
                    </label>
                  )}
                </div>
              )}

              {activeProvider === "simpletex" && (
                <div className="ocr-provider-fields">
                  <label className="ocr-provider-field">
                    <span>{isEn ? "Formula model" : "公式模型"}</span>
                    <select
                      value={providerConfiguration.simpleTex.model}
                      disabled={recognizing || savingProvider}
                      onChange={(event) =>
                        updateProviderConfiguration((current) => ({
                          ...current,
                          simpleTex: {
                            ...current.simpleTex,
                            model: event.target.value as SimpleTexApiModel,
                          },
                        }))
                      }
                    >
                      {SIMPLETEX_API_MODELS.map((candidate) => (
                        <option key={candidate} value={candidate}>
                          {candidate === "standard"
                            ? isEn
                              ? "Standard"
                              : "标准"
                            : isEn
                              ? "Turbo"
                              : "轻量"}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="ocr-provider-field is-wide">
                    <span>
                      {isEn ? "User access token (UAT)" : "用户授权令牌（UAT）"}
                      {credentialStatusLabel(providerConfiguration.simpleTex.hasAccessToken, isEn, clearSimpleTexAccessToken)}
                    </span>
                    <input
                      type="password"
                      value={simpleTexAccessToken}
                      disabled={recognizing || savingProvider || clearSimpleTexAccessToken}
                      autoComplete="new-password"
                      placeholder={
                        providerConfiguration.simpleTex.hasAccessToken !== false
                          ? isEn
                            ? "Unchanged if blank"
                            : "留空则不更改"
                          : "SimpleTex UAT"
                      }
                      onChange={(event) => {
                        setSimpleTexAccessToken(event.target.value);
                        setProviderDirty(true);
                      }}
                    />
                  </label>
                  {providerConfiguration.simpleTex.hasAccessToken !== false && (
                    <label className="ocr-provider-clear-secret">
                      <input
                        type="checkbox"
                        checked={clearSimpleTexAccessToken}
                        disabled={recognizing || savingProvider}
                        onChange={(event) => {
                          setClearSimpleTexAccessToken(event.target.checked);
                          setProviderDirty(true);
                        }}
                      />
                      <span>
                        {isEn
                          ? "Remove the saved SimpleTex token"
                          : "删除已保存的 SimpleTex 令牌"}
                      </span>
                    </label>
                  )}
                </div>
              )}


              <div className="ocr-provider-actions">
                <span>
                  <KeyRound size={13} />
                  {isEn
                    ? ""
                    : ""}
                </span>
                <button
                  type="button"
                  className={providerDirty ? "primary-button" : "secondary-button"}
                  disabled={!providerLoaded || !providerDirty || savingProvider || recognizing}
                  onClick={() => void handleSaveProviderConfiguration()}
                >
                  {savingProvider ? (
                    <LoaderCircle size={14} className="is-spinning" />
                  ) : (
                    <Save size={14} />
                  )}
                  {savingProvider
                    ? isEn
                      ? "Saving…"
                      : "正在保存…"
                    : isEn
                      ? "Save provider"
                      : "保存提供器"}
                </button>
              </div>
            </section>

            {usingLocalProvider && (
              <div className={"ocr-model-warning ocr-model-drop-zone" + (modelReady ? " is-ready" : "")} role="status">
                {modelReady ? <CheckCircle2 size={15} /> : <AlertCircle size={15} />}
                <div>
                  <strong>
                    {localLabel}
                    {" · "}
                    {modelReady
                      ? isEn
                        ? "installed"
                        : "已安装"
                      : modelProblems.length > 0
                        ? isEn
                          ? "damaged"
                          : "已损坏"
                        : isEn
                          ? "not installed"
                          : "未安装"}
                  </strong>
                  {runtime?.modelVersion && (
                    <span>{(isEn ? "Version " : "版本 ") + runtime.modelVersion}</span>
                  )}
                  {modelProblems.length > 0 && (
                    <pre className="ocr-install-error">{modelProblems.join("\n")}</pre>
                  )}
                  {modelDownload && (modelDownloadActive || modelDownloadStopped) && (
                    <>
                      <div className="ocr-progress-label">
                        <span>{modelDownload.message}</span>
                        <strong>{Math.round(modelDownload.percent)}%</strong>
                      </div>
                      <div className="ocr-progress-track">
                        <span style={{ width: modelDownload.percent + "%" }} />
                      </div>
                      <small>
                        {readableBytes(modelDownload.downloadedBytes)} / {readableBytes(modelDownload.totalBytes)}
                        {modelDownload.speedBytesPerSecond > 0
                          ? ` · ${readableBytes(modelDownload.speedBytesPerSecond)}/s`
                          : ""}
                        {modelDownload.etaSeconds !== null
                          ? ` · ${isEn ? "ETA" : "剩余"} ${readableEta(modelDownload.etaSeconds)}`
                          : ""}
                      </small>
                      {modelDownload.error && <pre className="ocr-install-error">{modelDownload.error}</pre>}
                    </>
                  )}
                  {desktop && (
                    <div className="ocr-install-actions">
                      {!modelReady && !modelDownloadActive && (
                        <button
                          type="button"
                          className="primary-button"
                          onClick={() => void handleDownloadModel()}
                          disabled={modelBusy || checkingRuntime}
                        >
                          <Download size={14} />
                          {(modelDownloadStopped
                            ? isEn
                              ? "Resume download"
                              : "继续下载"
                            : isEn
                              ? "Download model"
                              : "下载模型") +
                            (downloadSizeBytes > 0
                              ? isEn
                                ? ` (${readableBytes(downloadSizeBytes)})`
                                : `（${readableBytes(downloadSizeBytes)}）`
                              : "")}
                        </button>
                      )}
                      {modelDownloadActive && (
                        <button type="button" onClick={() => void handleCancelModelDownload()}>
                          <X size={14} />
                          {isEn ? "Cancel download" : "取消下载"}
                        </button>
                      )}
                      {!modelReady && (
                        <button
                          type="button"
                          onClick={() => void handleInstallModelFromFile()}
                          disabled={modelBusy || modelDownloadActive}
                        >
                          <Upload size={14} />
                          {isEn ? "Install from file…" : "从文件安装…"}
                        </button>
                      )}
                      {(modelInstalled || modelProblems.length > 0) && (
                        <button
                          type="button"
                          className="is-danger"
                          onClick={() => void handleRemoveModel()}
                          disabled={modelBusy || modelDownloadActive || recognizing}
                        >
                          <Trash2 size={14} />
                          {isEn ? "Remove model" : "删除模型"}
                        </button>
                      )}
                    </div>
                  )}
                </div>
              </div>
            )}
          </div>

          <div className="ocr-output-column">
            {usingLocalProvider ? (
              <section className="ocr-runtime-card">
                <div className="ocr-runtime-summary">
                  <span className={"ocr-runtime-icon" + (modelReady && !checkingRuntime ? " is-ready" : "")}>
                    {checkingRuntime ? (
                      <LoaderCircle size={17} className="is-spinning" />
                    ) : modelReady ? (
                      <CheckCircle2 size={17} />
                    ) : (
                      <Cpu size={17} />
                    )}
                  </span>
                  <div>
                    <strong>
                      {checkingRuntime
                        ? isEn
                          ? "Checking local OCR"
                          : "正在检查本地 OCR"
                        : modelReady
                          ? isEn
                            ? "Local OCR ready"
                            : "本地 OCR 已就绪"
                          : isEn
                            ? "OCR model not installed"
                            : "OCR 模型未安装"}
                    </strong>
                    <span>{runtime?.message ?? ""}</span>
                  </div>
                </div>
                {runtime && (
                  <div className="ocr-runtime-details">
                    <span>
                      {runtime.device === "gpu"
                        ? `GPU${runtime.gpuName ? ` · ${runtime.gpuName}` : ""}`
                        : "CPU"}
                    </span>
                    {desktop && runtime.gpuAvailable && (
                      <label className="ocr-gpu-switch">
                        <input
                          type="checkbox"
                          checked={runtime.gpuRequested}
                          disabled={deviceBusy || recognizing || checkingRuntime}
                          onChange={(event) => void handleGpuChange(event.target.checked)}
                        />
                        <span>{isEn ? "Use GPU acceleration" : "使用 GPU 加速"}</span>
                      </label>
                    )}
                  </div>
                )}
                {runtime?.gpuRequested && runtime.device === "cpu" && runtime.gpuFallbackReason && (
                  <pre className="ocr-install-error">
                    {(isEn ? "GPU unavailable: " : "GPU 不可用：") + runtime.gpuFallbackReason}
                  </pre>
                )}
              </section>
            ) : (
              <section className="ocr-runtime-card ocr-api-runtime-card">
                <div className="ocr-runtime-summary">
                  <span className={`ocr-runtime-icon${providerDirty ? "" : " is-ready"}`}>
                    {savingProvider ? (
                      <LoaderCircle size={17} className="is-spinning" />
                    ) : providerDirty ? (
                      <AlertCircle size={17} />
                    ) : (
                      <Cloud size={17} />
                    )}
                  </span>
                  <div>
                    <strong>
                      {providerDirty
                        ? isEn
                          ? "OCR API changes are not saved"
                          : "OCR API 修改尚未保存"
                        : isEn
                          ? `${activeProviderLabel} is active`
                          : `当前使用${activeProviderLabel}`}
                    </strong>
                    <span>
                      {providerDirty
                        ? isEn
                          ? "Configuration not saved"
                          : "配置未保存"
                        : isEn
                          ? ""
                          : ""}
                    </span>
                  </div>
                </div>
                <div className="ocr-runtime-details ocr-api-provider-details">
                  {activeProvider === "openai-compatible" && (
                    <>
                      <span>{providerConfiguration.openAiCompatible.protocol === "responses" ? "Responses API" : "Chat Completions"}</span>
                      <span>{providerConfiguration.openAiCompatible.model || (isEn ? "model not set" : "未填写模型")}</span>
                      <code>{providerConfiguration.openAiCompatible.baseUrl}</code>
                    </>
                  )}
                  {activeProvider === "ollama" && (
                    <>
                      <span>/api/chat</span>
                      <span>{providerConfiguration.ollama.model || (isEn ? "model not set" : "未填写模型")}</span>
                      <code>{providerConfiguration.ollama.baseUrl}</code>
                    </>
                  )}
                  {activeProvider === "mathpix" && (
                    <>
                      <span>POST /v3/text</span>
                      <span>{providerConfiguration.mathpix.appId || "app_id"}</span>
                      <code>{providerConfiguration.mathpix.baseUrl}</code>
                    </>
                  )}
                  {activeProvider === "paddleocr" && (
                    <>
                      <span>{providerConfiguration.paddleOcr.model}</span>
                      <span>{isEn ? "Asynchronous job API" : "异步任务 API"}</span>
                      <code>paddleocr.aistudio-app.com/api/v2/ocr/jobs</code>
                    </>
                  )}
                  {activeProvider === "simpletex" && (
                    <>
                      <span>
                        {providerConfiguration.simpleTex.model === "standard"
                          ? isEn
                            ? "Standard formula model"
                            : "标准公式模型"
                          : isEn
                            ? "Turbo formula model"
                            : "轻量公式模型"}
                      </span>
                      <span>SimpleTex V2.5</span>
                      <code>
                        {providerConfiguration.simpleTex.model === "standard"
                          ? "server.simpletex.cn/api/latex_ocr"
                          : "server.simpletex.cn/api/latex_ocr_turbo"}
                      </code>
                    </>
                  )}
                </div>
              </section>
            )}

            <section className="ocr-result-card">
              <div className="ocr-result-heading">
                <div>
                  <span className="eyebrow">{markdownResult ? "MARKDOWN RESULT" : "LATEX RESULT"}</span>
                  <strong>{isEn ? "Recognition result" : "识别结果"}</strong>
                </div>
                {result && (
                  <span>
                    {providerLabel(result.provider as OcrProviderId, isEn)} · {result.elapsedMs} ms
                    {result.processedWidth > 0 && result.processedHeight > 0
                      ? ` · ${result.processedWidth}×${result.processedHeight}`
                      : ""}
                  </span>
                )}
              </div>

              {recognizing ? (
                <div className="ocr-recognizing-state">
                  <LoaderCircle size={24} className="is-spinning" />
                  <strong>
                    {recognitionProgress?.message ??
                      (isEn ? "Recognizing…" : "正在识别…")}
                  </strong>
                  <span>
                    {usingLocalProvider
                      ? isEn
                        ? `${localLabel} · ${recognitionSeconds}s elapsed`
                        : `${localLabel} · 已等待 ${recognitionSeconds} 秒`
                      : isEn
                        ? `${activeProviderLabel} · ${recognitionSeconds}s elapsed`
                        : `${activeProviderLabel} · 已等待 ${recognitionSeconds} 秒`}
                  </span>
                </div>
              ) : latex ? (
                <>
                  {!markdownResult && (
                    <div className="ocr-formula-preview">
                      <MathPreview latex={latex.split("\n")[0]} />
                    </div>
                  )}
                  <label className="ocr-latex-editor">
                    <span>
                      {markdownResult
                        ? isEn
                          ? "Editable Markdown"
                          : "可编辑 Markdown"
                        : isEn
                          ? "Editable LaTeX"
                          : "可编辑 LaTeX"}
                    </span>
                    <textarea value={latex} onChange={(event) => setLatex(event.target.value)} spellCheck={false} />
                  </label>
                </>
              ) : (
                <div className="ocr-empty-result">
                  <ScanLine size={24} />
                </div>
              )}
            </section>

            {error && (
              <div className="ocr-error-box" role="alert">
                <AlertCircle size={16} />
                <pre>{error}</pre>
              </div>
            )}
          </div>
        </div>

        <footer className="dialog-footer ocr-dialog-footer">
          {recognizing ? (
            <button
              type="button"
              className="secondary-button is-danger"
              onClick={handleCancelRecognition}
              disabled={cancelling}
            >
              {cancelling ? (
                <LoaderCircle size={15} className="is-spinning" />
              ) : (
                <X size={15} />
              )}
              {cancelling
                ? isEn
                  ? "Stopping…"
                  : "正在停止…"
                : isEn
                  ? "Cancel recognition"
                  : "取消识别"}
            </button>
          ) : (
            <button
              type="button"
              className="secondary-button"
              onClick={handleRecognize}
              disabled={
                !file ||
                !providerLoaded ||
                providerDirty ||
                savingProvider ||
                (usingLocalProvider && (!modelReady || modelBusy || modelDownloadActive))
              }
            >
              <ScanLine size={15} />
              {isEn ? "Recognize" : "开始识别"}
            </button>
          )}
          <div className="ocr-result-actions">
            <button type="button" className="secondary-button" onClick={handleCopy} disabled={!latex.trim()}>
              {copied ? <Check size={15} /> : <Copy size={15} />}
              {copied
                ? isEn
                  ? "Copied"
                  : "已复制"
                : markdownResult
                  ? isEn
                    ? "Copy Markdown"
                    : "复制 Markdown"
                  : isEn
                    ? "Copy LaTeX"
                    : "复制 LaTeX"}
            </button>
            {!markdownResult && (
              <button type="button" className="secondary-button" onClick={handleAppend} disabled={!latex.trim()}>
                <Plus size={15} />
                {isEn ? "Append line" : "追加为新行"}
              </button>
            )}
            <button type="button" className="primary-button" onClick={handleInsert} disabled={!latex.trim()}>
              <ScanLine size={15} />
              {isEn ? "Insert at cursor" : "插入当前光标"}
            </button>
          </div>
        </footer>
      </section>
    </div>
  );
}
