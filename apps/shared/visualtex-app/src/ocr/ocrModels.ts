// The local recognizer: MathCraft OCR (int8, mixed text + formulas) on ONNX Runtime in the app's backend, the same in
// both apps. One model pack, downloaded or installed from a file.

export const LOCAL_OCR_MODEL = {
  id: "mathcraft-int8",
  labelZh: "MathCraft 混合识别",
  labelEn: "MathCraft mixed recognition",
} as const;

export type OcrModelName = (typeof LOCAL_OCR_MODEL)["id"];
