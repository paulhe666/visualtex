import type { CustomSymbolGlyphAsset } from "./designerTypes.ts";
import { glyphAssetFromEngineDrawing, type EngineGlyphDrawing } from "./glyphAsset.ts";
import type { CustomSymbolTextShape } from "./symbolTypes.ts";
import { applySyntheticMathItalic, mathItalicCharacter, type NativeSystemMathGlyphAsset } from "./systemGlyphs.ts";

// The reference characters drawn beside the symbol on the canvas, each in a font of its own: one the formula
// engine draws (Computer Modern, newtxmath) or an installed one (Cambria Math, Times New Roman, ...), upright or
// italic. They are only shown on the canvas; the symbol never contains them. An installed font is drawn as text
// where the web view has it; where it has not (the Mac's web view leaves out fonts in ~/Library/Fonts, such as the
// Termes and Latin Modern math fonts VisualTeX installs there) its outlines come from the application's font service.

export type ReferenceFontId =
  | "cm"
  | "ntx"
  | "cambria-math"
  | "times-new-roman"
  | "stix-two-math"
  | "termes-math"
  | "latin-modern-math";

export interface ReferenceFont {
  id: ReferenceFontId;
  label: string;
  /** under the character on the canvas */
  short: string;
  /** the formula engine draws it, in this profile */
  engine?: "cm" | "ntx";
  /** an installed font: its family names, the first one installed is used */
  families?: readonly string[];
  /** a math font: its italic letters are its Mathematical Italic characters */
  math?: boolean;
  /** a math font's text companion, for the italic of what has no Mathematical Italic character (Cyrillic, digits) */
  italicFamilies?: readonly string[];
}

export const REFERENCE_FONTS: readonly ReferenceFont[] = [
  { id: "cm", label: "Computer Modern", short: "CM", engine: "cm" },
  { id: "ntx", label: "newtxmath", short: "newtx", engine: "ntx" },
  { id: "cambria-math", label: "Cambria Math", short: "Cambria", families: ["Cambria Math"], math: true, italicFamilies: ["Cambria"] },
  { id: "times-new-roman", label: "Times New Roman", short: "Times", families: ["Times New Roman"] },
  { id: "stix-two-math", label: "STIX Two Math", short: "STIX", families: ["STIX Two Math"], math: true, italicFamilies: ["STIX Two Text"] },
  {
    id: "termes-math",
    label: "TeX Gyre Termes Math",
    short: "Termes",
    families: ["VisualTeX TeX Gyre Termes Math", "TeX Gyre Termes Math"],
    math: true,
    italicFamilies: ["TeX Gyre Termes"],
  },
  {
    id: "latin-modern-math",
    label: "Latin Modern Math",
    short: "Latin Modern",
    families: ["Latin Modern Math", "VisualTeX Latin Modern Math"],
    math: true,
    italicFamilies: ["Latin Modern Roman"],
  },
];

export function referenceFontById(id: string): ReferenceFont | null {
  return REFERENCE_FONTS.find((font) => font.id === id) ?? null;
}

export interface DesignerReference {
  character: string;
  font: ReferenceFontId;
  italic: boolean;
}

export function referenceKey(reference: DesignerReference) {
  return `${reference.font}:${reference.italic ? "i" : "u"}:${reference.character}`;
}

export type ReferenceGroupId = "latin" | "greek" | "cyrillic" | "symbols";

export const REFERENCE_GROUPS: ReadonlyArray<{ id: ReferenceGroupId; zh: string; en: string; characters: readonly string[] }> = [
  { id: "latin", zh: "拉丁", en: "Latin", characters: Array.from("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyzıȷ0123456789") },
  { id: "greek", zh: "希腊", en: "Greek", characters: Array.from("ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩαβγδεζηθικλμνξοπρςστυφχψωϵϑϰϕϱϖ") },
  {
    id: "cyrillic",
    zh: "西里尔",
    en: "Cyrillic",
    characters: Array.from("АБВГДЕЁЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯабвгдеёжзийклмнопрстуфхцчшщъыьэюя"),
  },
  { id: "symbols", zh: "符号", en: "Symbols", characters: Array.from("∂∇ℵℏℓ∞∫∑∏†‡+−×±=≠≈≡<>≤≥⩽⩾≪≫⋘⋙⋚⋛←→⇐⇒⇔()[]{}") },
];

// --- the formula engine: each character as LaTeX ---

/** Greek capitals TeX sets as Latin letters, and omicron. */
const GREEK_AS_LATIN: Record<string, string> = {
  Α: "A", Β: "B", Ε: "E", Ζ: "Z", Η: "H", Ι: "I", Κ: "K", Μ: "M", Ν: "N", Ο: "O", Ρ: "P", Τ: "T", Χ: "X", ο: "o",
};

const GREEK_CAPITALS: Record<string, string> = {
  Γ: "Gamma", Δ: "Delta", Θ: "Theta", Λ: "Lambda", Ξ: "Xi", Π: "Pi", Σ: "Sigma", Υ: "Upsilon", Φ: "Phi", Ψ: "Psi", Ω: "Omega",
};

/** Lowercase Greek: TeX's italic commands; upright: upgreek's \up... (none for \varkappa). */
const GREEK_SMALL: Record<string, string> = {
  α: "alpha", β: "beta", γ: "gamma", δ: "delta", ε: "varepsilon", ζ: "zeta", η: "eta", θ: "theta", ι: "iota",
  κ: "kappa", λ: "lambda", μ: "mu", ν: "nu", ξ: "xi", π: "pi", ρ: "rho", ς: "varsigma", σ: "sigma", τ: "tau",
  υ: "upsilon", φ: "varphi", χ: "chi", ψ: "psi", ω: "omega", ϵ: "epsilon", ϑ: "vartheta", ϰ: "varkappa", ϕ: "phi",
  ϱ: "varrho", ϖ: "varpi",
};

/** Symbols TeX has in one shape whatever the style asked for; the large operators in their display size. */
const SYMBOLS: Record<string, string> = {
  ℵ: "\\aleph", ℏ: "\\hbar", ℓ: "\\ell", "∞": "\\infty", "∫": "\\displaystyle\\int", "∑": "\\displaystyle\\sum",
  "∏": "\\displaystyle\\prod", "†": "\\dagger", "‡": "\\ddagger", "+": "+", "−": "-", "×": "\\times", "±": "\\pm", "=": "=", "≠": "\\neq", "≈": "\\approx",
  "≡": "\\equiv", "<": "<", ">": ">", "≤": "\\leq", "≥": "\\geq", "⩽": "\\leqslant", "⩾": "\\geqslant", "≪": "\\ll",
  "≫": "\\gg", "⋘": "\\lll", "⋙": "\\ggg", "⋚": "\\lesseqgtr", "⋛": "\\gtreqless", "←": "\\leftarrow",
  "→": "\\rightarrow", "⇐": "\\Leftarrow", "⇒": "\\Rightarrow", "⇔": "\\Leftrightarrow", "(": "(", ")": ")",
  "[": "[", "]": "]", "{": "\\{", "}": "\\}",
};

const CYRILLIC = /\p{Script=Cyrillic}/u;

/**
 * The LaTeX the formula engine draws `character` with, upright or italic; null when TeX has no such shape (an
 * upright ∂ or dotless i, an italic ∇, Cyrillic).
 */
export function referenceLatex(character: string, italic: boolean): string | null {
  if (/^[A-Za-z]$/.test(character)) return italic ? character : `\\mathrm{${character}}`;
  if (/^[0-9]$/.test(character)) return italic ? `\\mathit{${character}}` : character;
  if (character === "ı") return italic ? "\\imath" : null;
  if (character === "ȷ") return italic ? "\\jmath" : null;
  if (character === "∂") return italic ? "\\partial" : null;
  if (character === "∇") return italic ? null : "\\nabla";
  const latin = GREEK_AS_LATIN[character];
  if (latin) return italic ? latin : `\\mathrm{${latin}}`;
  const capital = GREEK_CAPITALS[character];
  if (capital) return italic ? `\\mathit{\\${capital}}` : `\\${capital}`;
  const small = GREEK_SMALL[character];
  if (small) return italic ? `\\${small}` : small === "varkappa" ? null : `\\up${small}`;
  if (SYMBOLS[character]) return SYMBOLS[character];
  if (CYRILLIC.test(character)) return null;
  // any other character: as typed (the engine reads Unicode math characters)
  return Array.from(character).length === 1 ? character : null;
}

// --- installed fonts: the character as text ---

const familyInstalled = new Map<string, boolean>();

/**
 * Whether the web view draws text in `family`: a sample measured in it differs from the generic fonts it would
 * fall back to.
 */
export function fontFamilyInstalled(family: string): boolean {
  const known = familyInstalled.get(family);
  if (known !== undefined) return known;
  let installed = false;
  const context = typeof document === "undefined" ? null : document.createElement("canvas").getContext("2d");
  if (context) {
    const sample = "mmmmmmmmmmwwwwwlliiII0123456789";
    installed = ["monospace", "serif", "sans-serif"].some((generic) => {
      context.font = `72px ${generic}`;
      const fallback = context.measureText(sample).width;
      context.font = `72px "${family}", ${generic}`;
      return Math.abs(context.measureText(sample).width - fallback) > 0.01;
    });
  }
  familyInstalled.set(family, installed);
  return installed;
}

const characterInFamily = new Map<string, boolean>();

/**
 * Whether `family` has its own glyph of `text`: measured in front of three generic fonts it comes out the same
 * (a character it lacks is drawn by the generic font behind it).
 */
export function fontHasCharacter(family: string, text: string, italic: boolean): boolean {
  const key = `${family}\u0000${italic ? "i" : "u"}\u0000${text}`;
  const known = characterInFamily.get(key);
  if (known !== undefined) return known;
  const context = typeof document === "undefined" ? null : document.createElement("canvas").getContext("2d");
  let found = false;
  if (context) {
    const widths = ["monospace", "serif", "sans-serif"].map((generic) => {
      context.font = `${italic ? "italic " : ""}100px "${family}", ${generic}`;
      return context.measureText(text).width;
    });
    found = widths.every((width) => Math.abs(width - widths[0]) < 0.01);
  }
  characterInFamily.set(key, found);
  return found;
}

/** The family of a font the web view draws text in, or null when it has none of its names. */
export function referenceFontFamily(font: ReferenceFont): string | null {
  return font.families?.find(fontFamilyInstalled) ?? null;
}

/**
 * The application's font service: the families it found installed (null: no such service, a browser) and a
 * character's outline in the first of `families` that has it.
 */
export interface ReferenceNativeFonts {
  installed: ReadonlySet<string> | null;
  extract(character: string, families: readonly string[]): Promise<NativeSystemMathGlyphAsset | null>;
}

/** The installed family of a font the web view lacks but the font service has, or null. */
export function referenceNativeFamily(font: ReferenceFont, installed: ReadonlySet<string> | null | undefined) {
  if (font.engine || !installed || referenceFontFamily(font)) return null;
  return font.families?.find((family) => installed.has(family)) ?? null;
}

/** Whether the font can be drawn here: the engine's always, an installed one as text or from its outlines. */
export function referenceFontAvailable(font: ReferenceFont, installed?: ReadonlySet<string> | null): boolean {
  return Boolean(font.engine) || referenceFontFamily(font) !== null || referenceNativeFamily(font, installed) !== null;
}

export interface ReferenceText {
  text: string;
  family: string;
  italic: boolean;
}

/**
 * How an installed font draws the character: a math font's italic letters are its Mathematical Italic characters;
 * letters and digits without one take the italic of its text companion (or of the font itself); symbols stay as
 * they are. A text font's italic is its italic face.
 */
export function referenceText(character: string, font: ReferenceFont, italic: boolean): ReferenceText | null {
  const family = referenceFontFamily(font);
  if (!family) return null;
  const drawn = ((): ReferenceText => {
    if (!italic) return { text: character, family, italic: false };
    if (!font.math) return { text: character, family, italic: true };
    const mathItalic = mathItalicCharacter(character);
    if (mathItalic) return { text: mathItalic, family, italic: false };
    if (!/^[\p{L}\p{Nd}]$/u.test(character)) return { text: character, family, italic: false };
    const companion = font.italicFamilies?.find(fontFamilyInstalled) ?? family;
    return { text: character, family: companion, italic: true };
  })();
  // a character the font lacks would be another font's
  return fontHasCharacter(drawn.family, drawn.text, drawn.italic) ? drawn : null;
}

/** A character set in an installed font, as the canvas draws it: text on the baseline, boxed by its ink. */
export function textReferenceAsset(character: string, drawn: ReferenceText): CustomSymbolGlyphAsset | null {
  const context = typeof document === "undefined" ? null : document.createElement("canvas").getContext("2d");
  if (!context) return null;
  const size = 1000;
  context.font = `${drawn.italic ? "italic " : ""}400 ${size}px "${drawn.family}"`;
  context.textBaseline = "alphabetic";
  const measured = context.measureText(drawn.text);
  // the ink's left edge from the origin (an italic letter may reach left of it)
  const shift = Math.max(0, measured.actualBoundingBoxLeft || 0);
  const width = Math.max(measured.width, measured.actualBoundingBoxRight || 0) + shift;
  const ascent = Math.max(1, measured.actualBoundingBoxAscent || size * 0.7);
  const descent = Math.max(0, measured.actualBoundingBoxDescent || 0);
  if (!(width > 0)) return null;
  const shape: CustomSymbolTextShape = {
    kind: "text",
    text: drawn.text,
    x: shift,
    y: ascent,
    fontFamily: `"${drawn.family}"`,
    fontSize: size,
    fontStyle: drawn.italic ? "italic" : "normal",
    fontWeight: 400,
    fill: true,
  };
  return {
    sourceLatex: character,
    metrics: { widthEm: width / 1000, ascentEm: ascent / 1000, descentEm: descent / 1000 },
    shapes: [shape],
  };
}

/**
 * Whether the font has the character in that style: the engine when TeX has the shape, an installed font as text
 * when the font has it; from the font service it is known only once drawn (true until then).
 */
export function referenceDrawable(character: string, font: ReferenceFont, italic: boolean, installed?: ReadonlySet<string> | null) {
  if (font.engine) return referenceLatex(character, italic) !== null;
  if (referenceFontFamily(font)) return referenceText(character, font, italic) !== null;
  return referenceNativeFamily(font, installed) !== null;
}

/**
 * A character's outline from the font service: a math font's italic is its Mathematical Italic character; a letter
 * or digit without one is its upright glyph slanted. Null when the family lacks it (the service fell back).
 */
async function nativeReferenceAsset(
  character: string,
  font: ReferenceFont,
  italic: boolean,
  family: string,
  native: ReferenceNativeFonts,
): Promise<CustomSymbolGlyphAsset | null> {
  const mathItalic = italic && font.math ? mathItalicCharacter(character) : null;
  const found = await native.extract(mathItalic ?? character, [family]).catch(() => null);
  if (!found || found.fallbackUsed) return null;
  const slanted = italic && !mathItalic && /^[\p{L}\p{Nd}]$/u.test(character);
  const asset = slanted ? applySyntheticMathItalic(found.asset) : found.asset;
  return { ...asset, sourceLatex: character };
}

/**
 * A reference's drawing: the engine's, the installed font's text, or its outline from the font service; null when
 * the font has no such character.
 */
export async function createReferenceAsset(
  reference: DesignerReference,
  draw: (latex: string, font: "cm" | "ntx") => Promise<EngineGlyphDrawing>,
  native?: ReferenceNativeFonts,
): Promise<CustomSymbolGlyphAsset | null> {
  const font = referenceFontById(reference.font);
  if (!font) return null;
  if (font.engine) {
    const latex = referenceLatex(reference.character, reference.italic);
    if (!latex) return null;
    try {
      const asset = glyphAssetFromEngineDrawing(latex, await draw(latex, font.engine));
      // a character the engine has no font for is drawn as nothing
      return asset.shapes.length ? { ...asset, sourceLatex: reference.character } : null;
    } catch {
      return null;
    }
  }
  if (referenceFontFamily(font)) {
    const drawn = referenceText(reference.character, font, reference.italic);
    return drawn ? textReferenceAsset(reference.character, drawn) : null;
  }
  const family = referenceNativeFamily(font, native?.installed);
  return family && native ? nativeReferenceAsset(reference.character, font, reference.italic, family, native) : null;
}

// --- the chosen references, kept between sessions ---

const STORAGE_KEY = "visualtex.custom-symbol-designer.references";
export const MAX_REFERENCES = 24;

function validReference(value: unknown): value is DesignerReference {
  if (!value || typeof value !== "object") return false;
  const item = value as Record<string, unknown>;
  return (
    typeof item.character === "string" &&
    Array.from(item.character).length === 1 &&
    typeof item.italic === "boolean" &&
    typeof item.font === "string" &&
    referenceFontById(item.font) !== null
  );
}

/** The references chosen before, or null when none were. */
export function readStoredReferences(): DesignerReference[] | null {
  try {
    const raw = globalThis.localStorage?.getItem(STORAGE_KEY);
    if (!raw) return null;
    const parsed: unknown = JSON.parse(raw);
    if (!Array.isArray(parsed)) return null;
    return parsed.filter(validReference).slice(0, MAX_REFERENCES);
  } catch {
    return null;
  }
}

export function storeReferences(references: readonly DesignerReference[]) {
  try {
    globalThis.localStorage?.setItem(STORAGE_KEY, JSON.stringify(references));
  } catch {
    // storage full or unavailable: the references last for this session
  }
}

/** One character from what was typed: the character itself, or U+XXXX. */
export function referenceCharacterFromInput(value: string): string | null {
  const trimmed = value.trim();
  const code = /^(?:U\+|u\+|0x)?([0-9A-Fa-f]{4,6})$/.exec(trimmed);
  if (code && trimmed.length >= 4 && /^(?:U\+|u\+|0x)/.test(trimmed)) {
    const point = Number.parseInt(code[1], 16);
    return point <= 0x10ffff ? String.fromCodePoint(point) : null;
  }
  const characters = Array.from(trimmed.normalize("NFC"));
  if (characters.length !== 1 || /[\p{Cc}\p{Cs}\p{Cn}\s]/u.test(characters[0])) return null;
  return characters[0];
}
