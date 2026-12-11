// Word's equation numbering defaults in a configuration file (the "word" block): the same format in both apps.
// Reading and applying them is the app's (src/platform/wordPreferences.ts).

export interface VisualTexConfigurationWordPreferences {
  defaultDisplayEquationNumbered?: boolean;
  defaultEquationNumberFormat?: string;
}

const validWordNumberFormats = new Set([
  "continuous",
  "heading1-dot",
  "heading1-dash",
  "heading2-dot",
  "heading2-dash",
]);

// A preset, or a custom format as the Word add-in writes it: custom:<format as MathType writes it>, which the add-in
// checks itself.
function isWordNumberFormat(value: string): boolean {
  if (validWordNumberFormats.has(value)) return true;
  const format = value.startsWith("custom:") ? value.slice("custom:".length) : "";
  if (format.length === 0 || format.length > 255) return false;
  for (let index = 0; index < format.length; index += 1) {
    const code = format.charCodeAt(index);
    if (code < 32 || (code >= 127 && code <= 159)) return false;
  }
  return true;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return Boolean(value) && typeof value === "object" && !Array.isArray(value);
}

export function normalizeWordPreferences(value: unknown): VisualTexConfigurationWordPreferences | undefined {
  if (!isRecord(value)) return undefined;
  const result: VisualTexConfigurationWordPreferences = {};
  if (typeof value.defaultDisplayEquationNumbered === "boolean") {
    result.defaultDisplayEquationNumbered = value.defaultDisplayEquationNumbered;
  }
  if (
    typeof value.defaultEquationNumberFormat === "string" &&
    isWordNumberFormat(value.defaultEquationNumberFormat)
  ) {
    result.defaultEquationNumberFormat = value.defaultEquationNumberFormat;
  }
  return Object.keys(result).length ? result : undefined;
}
