import type { OcrBackendFeatures } from "../../../shared/visualtex-app/src/ocr/ocrService";

/**
 * The web edition recognizes formulas through online services only (src/ocr/webOcrTransport.ts: the browser, and
 * the site's relay worker for the services that do not accept browser requests). No local engine, no models.
 */
export const OCR_BACKEND: OcrBackendFeatures = {
  remoteProviders: ["openai-compatible", "mathpix", "paddleocr", "simpletex"],
};
