import { mathjax } from "mathjax-full/js/mathjax.js";
import { TeX } from "mathjax-full/js/input/tex.js";
import { SVG } from "mathjax-full/js/output/svg.js";
import { liteAdaptor } from "mathjax-full/js/adaptors/liteAdaptor.js";
import { RegisterHTMLHandler } from "mathjax-full/js/handlers/html.js";
import { AllPackages } from "mathjax-full/js/input/tex/AllPackages.js";
import { EXPLICIT_MATH_FONT_PACKAGE } from "./explicit-math-font.ts";
import { createExplicitMathFontSvgFactory } from "./explicit-math-font-svg.ts";
import { STATE } from "mathjax-full/js/core/MathItem.js";
import { RolePreservingMmlVisitor } from "./role-preserving-mml-visitor.ts";
import type { MmlNode } from "mathjax-full/js/core/MmlTree/MmlNode.js";
import { materializeEffectiveOperatorVariants } from "./effectiveMathMlGlyphVariants.ts";
import { groupBigOperatorOperands } from "./operandMathMl.ts";
import { bareSvgFontFamilies } from "./svgFontFamilies.ts";
import { normalizeMathLiveCanonicalUprightCommands } from "../editor/normalizeChineseLatex.ts";
import { normalizeExtendedIntegralLatexCommands } from "../math/extendedIntegralCompatibility.ts";
import { normalizeTensorIndexCommands } from "../math/tensorIndexCompatibility.ts";
import { normalizeForeignLatex } from "../math/foreignLatexCompatibility.ts";
import {
  isSingleCompleteLatexEnvironment,
  unwrapSingleLatexDisplayMath,
} from "../math/latexEnvironment.ts";
import { applyVisualTexIntegralSvgGlyphs } from "../math/integralSvgExportCompatibility.ts";
import {
  applyCustomSymbolArtworkToSvg,
  expandCustomSymbolsForMathMl,
  expandCustomSymbolsForSvg,
} from "../math/customSymbolRendering.ts";
import { errorMessage } from "../runtime/errorMessage.ts";
import { splitFormulaEquationTag } from "../office/shared/formulaEquationTag.ts";
import {
  assertNoUnfilledStructuralPlaceholders,
  assertResolvedMathJaxSvg,
  assertResolvedPresentationMathMl,
  normalizePackageLatexCommands,
  VISUALTEX_MATHML_MACROS,
  VISUALTEX_SVG_MACROS,
  type VisualTexMathJaxMacro,
} from "../math/latexCompatibility.ts";
import { APP_PLATFORM } from "@platform/appInfo";
import type {
  PngExportOptions,
  PngExportResult,
  SvgExportOptions,
  SvgExportResult,
} from "./exportTypes";
import {
  DEFAULT_FORMULA_CHINESE_FONT,
  DEFAULT_FORMULA_LETTER_FONT,
  formulaChineseFontFamily,
  formulaLetterFontFamilies,
  normalizeFormulaChineseFont,
  normalizeFormulaLetterFont,
  readPersistedFormulaFontPreferences,
} from "../editor/formulaFontPreferences.ts";

const DEFAULT_OPTIONS: SvgExportOptions = {
  displayMode: true,
  fontSizePt: 12,
  paddingPx: 8,
  background: "transparent",
};

const adaptor = liteAdaptor();
RegisterHTMLHandler(adaptor);

function createTexInput(macros: Record<string, VisualTexMathJaxMacro>) {
  return new TeX({
    // Export must fail at the parser boundary, never turn an unknown command
    // or syntax error into a successful colored/text rendering. This also lets
    // literal mtext/verb content pass without guessing from its characters.
    packages: [...AllPackages.filter((name) => name !== "noundefined" && name !== "noerrors"), EXPLICIT_MATH_FONT_PACKAGE],
    macros,
    formatError: (_jax: unknown, error: unknown) => {
      const message = errorMessage(error, "MathJax 无法解析当前 LaTeX 公式。");
      // an unknown command is worded as the other export guards word it (office/shared/conversionErrors.ts
      // translates that sentence for the user)
      const unknownCommand = message.match(/^Undefined control sequence (\\[A-Za-z@]+|\\.)/);
      if (unknownCommand) {
        throw new Error(`MathJax did not resolve LaTeX command ${unknownCommand[1]}.`, { cause: error });
      }
      if (error instanceof Error && error.message.trim() === message) throw error;
      throw new Error(message, { cause: error });
    },
  });
}

const mathMlTexInput = createTexInput(VISUALTEX_MATHML_MACROS);
const svgTexInput = createTexInput(VISUALTEX_SVG_MACROS);
const mathMlOutput = new SVG({
  fontCache: "local",
  internalSpeechTitles: false,
});
const svgOutput = new SVG({
  wrapperFactory: createExplicitMathFontSvgFactory(),
  fontCache: "local",
  internalSpeechTitles: false,
});
const mathMlDocument = mathjax.document("", {
  InputJax: mathMlTexInput,
  OutputJax: mathMlOutput,
});
const svgDocument = mathjax.document("", {
  InputJax: svgTexInput,
  OutputJax: svgOutput,
});
const serializedMmlVisitor = new RolePreservingMmlVisitor(mathMlDocument.mmlFactory);

function positiveFinite(value: number, fallback: number) {
  return Number.isFinite(value) && value > 0 ? value : fallback;
}

function nonNegativeFinite(value: number, fallback: number) {
  return Number.isFinite(value) && value >= 0 ? value : fallback;
}

/** Characters of an equation number as \\text{...} content. */
function escapeTextModeLatex(value: string) {
  return value.replace(/[\\{}#$%&_^~]/g, (c) =>
    c === "\\" ? "\\textbackslash{}" : c === "^" ? "\\textasciicircum{}" : c === "~" ? "\\textasciitilde{}" : `\\${c}`,
  );
}

/** Formula rows (one per line) as one image: rows anchored on their left edge, as the editor stacks them. */
function joinFormulaRows(normalized: string) {
  const lines = normalized
    .split("\n")
    .map((line) => line.trim())
    .filter(Boolean);
  if (lines.length <= 1) return normalized;
  // Preserve a source string that is itself one complete TeX environment.
  // A document with multiple VisualTeX formula rows may still contain an
  // inner matrix/cases environment on one row; that must not make all rows
  // collapse into a single horizontal TeX expression.
  if (isSingleCompleteLatexEnvironment(normalized)) return normalized;
  return `\\begin{aligned}${lines.map((line) => `&${line}`).join("\\\\")}\\end{aligned}`;
}

function prepareLatex(latex: string) {
  const normalized = normalizeMathLiveCanonicalUprightCommands(
    normalizeExtendedIntegralLatexCommands(
      normalizePackageLatexCommands(normalizeTensorIndexCommands(normalizeForeignLatex(latex.replace(/\r\n?/g, "\n")))),
    ),
  ).trim();
  if (!normalized) throw new Error("Cannot export an empty formula.");
  assertNoUnfilledStructuralPlaceholders(normalized);
  // VisualTeX source formats legitimately serialize display formulas as
  // `\\[ ... \\]`. MathJax's direct conversion API is already invoked in
  // display mode, so those source delimiters must not become literal glyphs or
  // be split into extra rows around an inner aligned/align environment.
  const unwrapped = unwrapSingleLatexDisplayMath(normalized) ?? normalized;
  // `aligned` uses a right/left pair around every alignment marker. Without
  // an explicit marker MathJax right-aligns rows of different widths. Keep
  // the whole document as one image, but anchor every formula row on its left
  // edge and preserve the editor's vertical ordering.
  return joinFormulaRows(unwrapped);
}

function extractSvg(markup: string) {
  const start = markup.indexOf("<svg");
  const end = markup.lastIndexOf("</svg>");
  if (start < 0 || end < start) {
    throw new Error("MathJax did not produce an SVG element.");
  }
  return markup.slice(start, end + "</svg>".length);
}

type SvgViewBox = {
  x: number;
  y: number;
  width: number;
  height: number;
};

type SvgRootGeometry = {
  viewBox: SvgViewBox;
  unitsPerPx: number;
  baselinePx: number | null;
  fullViewportNestedSvg: boolean;
};

function readSvgAttribute(opening: string, name: string) {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return opening.match(new RegExp(`\\s${escaped}=["']([^"']*)["']`, "i"))?.[1] ?? null;
}

function readStyleDeclaration(style: string | null, name: string) {
  if (!style) return null;
  const normalizedName = name.toLowerCase();
  for (const declaration of style.split(";")) {
    const separator = declaration.indexOf(":");
    if (separator <= 0) continue;
    if (declaration.slice(0, separator).trim().toLowerCase() === normalizedName) {
      return declaration.slice(separator + 1).trim();
    }
  }
  return null;
}

function parseSvgViewBox(value: string | null) {
  if (!value) return null;
  const match = value.match(
    /^\s*([-+\d.eE]+)[\s,]+([-+\d.eE]+)[\s,]+([-+\d.eE]+)[\s,]+([-+\d.eE]+)\s*$/,
  );
  if (!match) throw new Error("Exported SVG has an invalid viewBox.");
  const values = match.slice(1).map(Number);
  if (values.some((number) => !Number.isFinite(number))) {
    throw new Error("Exported SVG has an invalid viewBox.");
  }
  const [x, y, width, height] = values;
  if (width <= 0 || height <= 0) {
    throw new Error("Exported SVG has non-positive dimensions.");
  }
  return { x, y, width, height };
}

function parseCssSvgLength(
  value: string | null,
  fontSizePx: number,
  exPx: number,
) {
  if (!value) return null;
  const match = value.trim().match(/^([-+\d.eE]+)\s*(px|ex|em)?$/i);
  if (!match) return null;
  const number = Number(match[1]);
  if (!Number.isFinite(number)) return null;
  const unit = (match[2] ?? "px").toLowerCase();
  return unit === "ex" ? number * exPx : unit === "em" ? number * fontSizePx : number;
}

function resolveSvgRootGeometry(
  svg: string,
  fontSizePx: number,
  exPx: number,
): SvgRootGeometry {
  const rootOpening = svg.match(/^<svg\b[^>]*>/i)?.[0];
  if (!rootOpening) throw new Error("MathJax did not produce an SVG root element.");

  const rootViewBox = parseSvgViewBox(readSvgAttribute(rootOpening, "viewBox"));
  if (rootViewBox) {
    return {
      viewBox: rootViewBox,
      unitsPerPx: 1000 / fontSizePx,
      baselinePx: null,
      fullViewportNestedSvg: false,
    };
  }

  // MathJax renders a top-level equation tag as a full-width labeled table.
  // In that special layout the root SVG intentionally has width="100%" and no
  // viewBox; its intrinsic width is carried in style.min-width, while the table
  // and label are nested SVG viewports. Materialized Office SVGs have no CSS
  // layout container, so make that implicit CSS-pixel viewport explicit.
  const style = readSvgAttribute(rootOpening, "style");
  const widthPx = parseCssSvgLength(
    readStyleDeclaration(style, "min-width") ?? readSvgAttribute(rootOpening, "width"),
    fontSizePx,
    exPx,
  );
  const heightPx = parseCssSvgLength(
    readSvgAttribute(rootOpening, "height"),
    fontSizePx,
    exPx,
  );
  const verticalAlignPx = parseCssSvgLength(
    readStyleDeclaration(style, "vertical-align"),
    fontSizePx,
    exPx,
  ) ?? 0;
  if (!widthPx || widthPx <= 0 || !heightPx || heightPx <= 0) {
    throw new Error("Exported SVG is missing a valid root viewBox and intrinsic size.");
  }
  return {
    viewBox: { x: 0, y: 0, width: widthPx, height: heightPx },
    unitsPerPx: 1,
    baselinePx: Math.max(0, Math.min(heightPx, heightPx + verticalAlignPx)),
    fullViewportNestedSvg: true,
  };
}

function normalizeFullViewportNestedSvg(
  svg: string,
  width: number,
  height: number,
) {
  return svg.replace(
    /<svg\b([^>]*\bdata-(?:table|labels)=["'][^"']+["'][^>]*)>/gi,
    (_opening, rawAttributes: string) => {
      let attributes = rawAttributes;
      const append: string[] = [];
      if (!/\swidth=["']/i.test(attributes)) append.push(`width="${width}"`);
      if (!/\sheight=["']/i.test(attributes)) append.push(`height="${height}"`);
      if (!/\sx=["']/i.test(attributes)) append.push('x="0"');
      if (!/\sy=["']/i.test(attributes)) append.push('y="0"');
      if (!/\soverflow=["']/i.test(attributes)) append.push('overflow="visible"');
      attributes = attributes.trim();
      return `<svg${attributes ? ` ${attributes}` : ""}${append.length ? ` ${append.join(" ")}` : ""}>`;
    },
  );
}

function rewriteRootSvgOpening(
  svg: string,
  width: number,
  height: number,
  viewBox: SvgViewBox,
) {
  return svg.replace(/^<svg\b([^>]*)>/i, (_opening, rawAttributes: string) => {
    const attributes = rawAttributes
      .replace(
        /\s(?:xmlns|width|height|role|focusable|style|viewBox)=["'][^"']*["']/gi,
        "",
      )
      .trim();
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" role="img" focusable="false" viewBox="${viewBox.x} ${viewBox.y} ${viewBox.width} ${viewBox.height}"${
      attributes ? ` ${attributes}` : ""
    }>`;
  });
}

function assertSelfContained(svg: string) {
  if (/<foreignObject\b/i.test(svg)) {
    throw new Error("SVG export must not contain foreignObject.");
  }
  if (/<link\b|@import\b/i.test(svg)) {
    throw new Error("SVG export must not depend on external CSS.");
  }
  if (/\b(?:href|xlink:href)=["'](?!#|data:)[^"']+/i.test(svg)) {
    throw new Error("SVG export contains an external resource reference.");
  }
  if (/url\(\s*["']?https?:/i.test(svg)) {
    throw new Error("SVG export contains a remote URL.");
  }
}

function escapeSvgAttribute(value: string) {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll('"', "&quot;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
}

function escapeSvgText(value: string) {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
}

function mathAlphabetBaseCharacter(codePointHex: string) {
  const codePoint = Number.parseInt(codePointHex, 16);
  if (!Number.isFinite(codePoint)) return "";
  const source = String.fromCodePoint(codePoint);
  const normalized = source.normalize("NFKD");
  const characters = Array.from(normalized);
  if (characters.length !== 1 || !/\p{L}/u.test(characters[0])) return "";
  return characters[0];
}

function applyVisualTexSvgFontPreferences(
  svg: string,
  options: SvgExportOptions,
) {
  const letterFont = normalizeFormulaLetterFont(
    options.formulaLetterFont ?? DEFAULT_FORMULA_LETTER_FONT,
  );
  const chineseFont = normalizeFormulaChineseFont(
    options.formulaChineseFont ?? DEFAULT_FORMULA_CHINESE_FONT,
  );
  let output = svg;

  const chineseFamily = escapeSvgAttribute(formulaChineseFontFamily(chineseFont));
  output = output.replace(
    /(<g\b[^>]*data-mml-node=["']mtext["'][^>]*>)([\s\S]*?)(<\/g>)/gi,
    (_whole, opening: string, body: string, closing: string) =>
      `${opening}${body.replace(
        /font-family=["'][^"']*["']/gi,
        `font-family="${chineseFamily}" data-visualtex-output-text-font="${escapeSvgAttribute(chineseFont)}"`,
      )}${closing}`,
  );

  if (letterFont === DEFAULT_FORMULA_LETTER_FONT) return output;
  const families = formulaLetterFontFamilies(letterFont);
  output = output.replace(/<use\b([^>]*)><\/use>/gi, (whole, attributes: string) => {
    const codePoint = attributes.match(/\bdata-c=["']([0-9A-F]+)["']/i)?.[1];
    const href = attributes.match(/\bxlink:href=["']#([^"']+)["']/i)?.[1] ?? "";
    const variant = href.match(/-TEX-(BI|B|I|N)-[0-9A-F]+$/i)?.[1]?.toUpperCase();
    if (!codePoint || !variant) return whole;
    const character = mathAlphabetBaseCharacter(codePoint);
    if (!character) return whole;
    const italic = variant === "I" || variant === "BI";
    const bold = variant === "B" || variant === "BI";
    const family = escapeSvgAttribute(italic ? families.italic : families.upright);
    const originalTransform = attributes.match(/\btransform=["']([^"']*)["']/i)?.[1]?.trim();
    const originalX = attributes.match(/\bx=["']([^"']*)["']/i)?.[1]?.trim();
    const originalY = attributes.match(/\by=["']([^"']*)["']/i)?.[1]?.trim();
    const placement = `${originalX ? ` x="${escapeSvgAttribute(originalX)}"` : ""}${originalY ? ` y="${escapeSvgAttribute(originalY)}"` : ""} transform="${originalTransform ? `${escapeSvgAttribute(originalTransform)} ` : ""}scale(1,-1)"`;
    return `<text data-c="${codePoint}" data-visualtex-output-letter-font="${escapeSvgAttribute(letterFont)}"${placement} font-size="1000px" font-family="${family}"${italic ? ' font-style="italic"' : ""}${bold ? ' font-weight="700"' : ""}>${escapeSvgText(character)}</text>`;
  });
  return output;
}

const WORD_EXPLICIT_BLACK = "#000000";

function wordCompatiblePaintValue(value: string) {
  const trimmed = value.trim();
  if (/^(?:none|transparent)$/i.test(trimmed)) {
    return trimmed.toLowerCase();
  }
  return WORD_EXPLICIT_BLACK;
}

function removeCssCustomProperties(value: string) {
  return value.replace(
    /(^|[;{])\s*--[a-zA-Z0-9_-]+\s*:[^;}]*;?/g,
    "$1",
  );
}

function forceStylePaintBlack(value: string) {
  return removeCssCustomProperties(value).replace(
    /(^|[;{]\s*)(color|fill|stroke)\s*:\s*([^;}]+)/gi,
    (_match, prefix: string, property: string, paint: string) =>
      `${prefix}${property}:${wordCompatiblePaintValue(paint)}`,
  );
}

/**
 * Word 16.89 can initially paint an SVG formula as transparent when its first
 * resolved colour comes from currentColor, a CSS variable, a white inherited
 * paint, or another deferred style carrier. Normalize every SVG paint carrier
 * before either the SVG or PNG is emitted so both compatibility representations
 * are byte-for-byte derived from the same explicit-black artwork.
 */
function forceWordCompatibleBlack(svg: string) {
  let output = svg.replace(/currentColor/gi, WORD_EXPLICIT_BLACK);
  output = output.replace(
    /\b(color|fill|stroke)=(['"])(.*?)\2/gi,
    (_match, property: string, quote: string, paint: string) =>
      `${property}=${quote}${wordCompatiblePaintValue(paint)}${quote}`,
  );
  output = output.replace(
    /\bstyle=(['"])(.*?)\1/gi,
    (_match, quote: string, style: string) =>
      `style=${quote}${forceStylePaintBlack(style)}${quote}`,
  );
  output = output.replace(
    /<style\b([^>]*)>([\s\S]*?)<\/style>/gi,
    (_match, attributes: string, css: string) =>
      `<style${attributes}>${forceStylePaintBlack(css)}</style>`,
  );

  const lower = output.toLowerCase();
  if (
    lower.includes("currentcolor") ||
    lower.includes("var(") ||
    /\b(?:color|fill|stroke)\s*[:=]\s*['"]?(?:inherit|white|#fff(?:fff)?)(?:['";\s>]|$)/i.test(
      output,
    )
  ) {
    throw new Error(
      "Word SVG export still contains a deferred or white paint style.",
    );
  }
  if (!/\b(?:fill|stroke)=["']#000000["']/i.test(output)) {
    throw new Error("Word SVG export is missing explicit black formula paint.");
  }
  return output;
}

function encodeUtf8Base64(value: string) {
  const bytes = new TextEncoder().encode(value);
  let binary = "";
  const chunkSize = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + chunkSize));
  }
  return btoa(binary);
}

export function svgToBase64(svg: string) {
  return encodeUtf8Base64(svg);
}

// Synchronous (MathJax converts synchronously): a validation that calls it fails at once, and callers that await it
// still may. macOS builds its Word equations from this function (src/office/wordMathMl).
export function latexToMathMl(latex: string, displayMode = true) {
  const source = expandCustomSymbolsForMathMl(prepareLatex(latex));
  const root = mathMlDocument.convert(source, {
    display: displayMode,
    end: STATE.COMPILED,
  }) as unknown as MmlNode;
  materializeEffectiveOperatorVariants(root, mathMlOutput.font);
  // a big operator's operand as one row: what the Word writers make the body of the native n-ary object
  groupBigOperatorOperands(root, mathMlDocument.mmlFactory);
  const mathMl = serializedMmlVisitor.visitTree(root).trim();
  if (!mathMl.startsWith("<math") || !mathMl.includes("MathML")) {
    throw new Error("MathJax did not produce valid Presentation MathML.");
  }
  assertResolvedPresentationMathMl(mathMl);
  return mathMl;
}

export async function latexToSvg(
  latex: string,
  options: SvgExportOptions = DEFAULT_OPTIONS,
): Promise<SvgExportResult> {
  return options.renderer === "mathjax"
    ? latexToMathJaxSvg(latex, options)
    : latexToEngineSvg(latex, options);
}

/**
 * The image drawn by the editor's layout engine: the formula exactly as the
 * editor shows it (font, spacing configuration, custom symbols), its glyphs
 * as outlines, so it looks the same in every program and on every computer.
 */
async function latexToEngineSvg(
  latex: string,
  options: SvgExportOptions,
): Promise<SvgExportResult> {
  let normalized = latex.replace(/\r\n?/g, "\n").trim();
  if (!normalized) throw new Error("Cannot export an empty formula.");
  assertNoUnfilledStructuralPlaceholders(normalized);
  // display sources may carry their own `\\[ ... \\]` delimiters
  normalized = unwrapSingleLatexDisplayMath(normalized) ?? normalized;
  const fontSizePt = positiveFinite(options.fontSizePt, DEFAULT_OPTIONS.fontSizePt);
  const paddingPx = nonNegativeFinite(options.paddingPx, DEFAULT_OPTIONS.paddingPx);
  const paddingXPx = nonNegativeFinite(options.paddingXPx ?? paddingPx, paddingPx);
  const paddingYPx = nonNegativeFinite(options.paddingYPx ?? paddingPx, paddingPx);
  // loaded when an image is first drawn: MathML callers (and node scripts) never need the editor engine
  const { renderEngineSvg } = await import("./engineSvg.ts");
  const fontSizePx = fontSizePt * (96 / 72);
  // Word for Mac paints explicit black on the first frame (see forceWordCompatibleBlack)
  const color = options.forceExplicitBlack ? WORD_EXPLICIT_BLACK : inkColor(options);
  // a formula saved with its own fonts is drawn in them, with that letter
  // font's active spacing configuration (absent: the editor's chosen fonts)
  const fonts = options.formulaLetterFont || options.formulaChineseFont
    ? {
        letter: normalizeFormulaLetterFont(options.formulaLetterFont ?? readPersistedFormulaFontPreferences().formulaLetterFont ?? DEFAULT_FORMULA_LETTER_FONT),
        chinese: normalizeFormulaChineseFont(options.formulaChineseFont ?? readPersistedFormulaFontPreferences().formulaChineseFont ?? DEFAULT_FORMULA_CHINESE_FONT),
      }
    : undefined;
  // An equation number (\tag{...}, as numbered Office equations carry it) is
  // set apart from the formula as MathJax drew it (the same image size): the
  // number at the right, its baseline on the formula's.
  const split = splitFormulaEquationTag(normalized);
  const tagged = split.equationTag !== null && split.latex.length > 0;
  const body = tagged ? split.latex : normalized;
  let formula = await renderEngineSvg(joinFormulaRows(body), {
    displayMode: options.displayMode,
    fontSizePx,
    color,
    fonts,
  });
  if (tagged) {
    const starred = /^\\tag\s*\*/.test(normalized.slice(split.latex.length).trim());
    const text = escapeTextModeLatex(split.equationTag ?? "");
    const label = await renderEngineSvg(starred ? `\\text{${text}}` : `\\text{(${text})}`, {
      displayMode: options.displayMode,
      fontSizePx,
      color,
      idPrefix: "vtx-tag-",
      fonts,
    });
    // MathJax's geometry: the formula centred, 0.8em and the number's width on either side
    const gap = 0.8 * fontSizePx;
    const side = gap + label.left + label.right;
    const labelX = formula.right + gap + label.left;
    formula = {
      ...formula,
      body: `${formula.body}<g transform="translate(${labelX} 0)">${label.body}</g>`,
      left: formula.left + side,
      right: formula.right + side,
      ascent: Math.max(formula.ascent, label.ascent),
      descent: Math.max(formula.descent, label.descent),
    };
  }
  const width = Math.max(1, formula.left + formula.right + 2 * paddingXPx);
  const height = Math.max(1, formula.ascent + formula.descent + 2 * paddingYPx);
  const x = -formula.left - paddingXPx;
  const y = -formula.ascent - paddingYPx;
  // PowerPoint otherwise hit-tests only the painted glyph paths of a
  // transparent SVG. A practically invisible filled rectangle makes the
  // entire formula bounds selectable and double-clickable at normal zoom.
  const backdrop = options.background === "white"
    ? `<rect x="${x}" y="${y}" width="${width}" height="${height}" fill="#ffffff"/>`
    : `<rect x="${x}" y="${y}" width="${width}" height="${height}" fill="#000000" fill-opacity="0.001"/>`;
  // Characters drawn in a system font (Chinese) stay <text>; Word for Mac
  // turns them into CoreText outlines (macOS src-tauri svg_font_stabilizer.rs),
  // which reads the marker and the engine's y-down coordinates.
  const markedBody = formula.body.replace(
    /<text /g,
    '<text data-visualtex-output-text-font="engine" data-visualtex-y-down="true" ',
  );
  let svg =
    `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${width}" height="${height}" ` +
    `role="img" focusable="false" viewBox="${x} ${y} ${width} ${height}">${backdrop}${markedBody}</svg>`;
  if (options.forceExplicitBlack) svg = forceWordCompatibleBlack(svg);
  // font names bare where CSS allows it: WPS draws quoted ones in a fallback font
  svg = bareSvgFontFamilies(svg);
  assertSelfContained(svg);
  return {
    svg,
    base64: svgToBase64(svg),
    width,
    height,
    baseline: Math.max(0, Math.min(height, paddingYPx + formula.ascent)),
  };
}

/** The formula's ink: the caller's colour (#rrggbb), else near-black. */
function inkColor(options: SvgExportOptions) {
  return options.color && /^#[0-9a-f]{6}$/i.test(options.color) ? options.color : "#111111";
}

async function latexToMathJaxSvg(
  latex: string,
  options: SvgExportOptions,
): Promise<SvgExportResult> {
  const source = expandCustomSymbolsForSvg(prepareLatex(latex));
  const fontSizePt = positiveFinite(options.fontSizePt, DEFAULT_OPTIONS.fontSizePt);
  const paddingPx = nonNegativeFinite(options.paddingPx, DEFAULT_OPTIONS.paddingPx);
  const paddingXPx = nonNegativeFinite(options.paddingXPx ?? paddingPx, paddingPx);
  const paddingYPx = nonNegativeFinite(options.paddingYPx ?? paddingPx, paddingPx);
  const fontSizePx = fontSizePt * (96 / 72);
  const exPx = fontSizePx * 0.442;

  const container = svgDocument.convert(source, {
    display: options.displayMode,
    em: fontSizePx,
    ex: exPx,
    containerWidth: 100_000,
  });
  let svg = extractSvg(adaptor.outerHTML(container));
  svg = applyVisualTexIntegralSvgGlyphs(svg, options.displayMode);
  svg = applyCustomSymbolArtworkToSvg(svg);
  svg = applyVisualTexSvgFontPreferences(svg, options);
  const rootGeometry = resolveSvgRootGeometry(svg, fontSizePx, exPx);
  const viewBox = rootGeometry.viewBox;
  if (rootGeometry.fullViewportNestedSvg) {
    svg = normalizeFullViewportNestedSvg(svg, viewBox.width, viewBox.height);
  }

  const paddingXUnits = paddingXPx * rootGeometry.unitsPerPx;
  const paddingYUnits = paddingYPx * rootGeometry.unitsPerPx;
  const padded = {
    x: viewBox.x - paddingXUnits,
    y: viewBox.y - paddingYUnits,
    width: viewBox.width + 2 * paddingXUnits,
    height: viewBox.height + 2 * paddingYUnits,
  };
  const width = Math.max(1, padded.width / rootGeometry.unitsPerPx);
  const height = Math.max(1, padded.height / rootGeometry.unitsPerPx);
  const baseline = rootGeometry.baselinePx === null
    ? Math.max(0, Math.min(height, -padded.y / rootGeometry.unitsPerPx))
    : Math.max(0, Math.min(height, paddingYPx + rootGeometry.baselinePx));

  svg = rewriteRootSvgOpening(svg, width, height, padded)
    .replaceAll("currentColor", options.forceExplicitBlack ? WORD_EXPLICIT_BLACK : inkColor(options));

  const openingEnd = svg.indexOf(">");
  if (options.background === "white") {
    const background = `<rect x="${padded.x}" y="${padded.y}" width="${padded.width}" height="${padded.height}" fill="#ffffff"/>`;
    svg = `${svg.slice(0, openingEnd + 1)}${background}${svg.slice(openingEnd + 1)}`;
  } else {
    // PowerPoint otherwise hit-tests only the painted glyph paths of a
    // transparent SVG. A practically invisible filled rectangle makes the
    // entire formula bounds selectable and double-clickable at normal zoom.
    const hitTarget = `<rect x="${padded.x}" y="${padded.y}" width="${padded.width}" height="${padded.height}" fill="#000000" fill-opacity="0.001"/>`;
    svg = `${svg.slice(0, openingEnd + 1)}${hitTarget}${svg.slice(openingEnd + 1)}`;
  }

  if (options.forceExplicitBlack) {
    svg = forceWordCompatibleBlack(svg);
  }

  assertResolvedMathJaxSvg(svg);
  svg = bareSvgFontFamilies(svg);
  assertSelfContained(svg);
  return {
    svg,
    base64: svgToBase64(svg),
    width,
    height,
    baseline,
  };
}

function blobToBase64(blob: Blob) {
  return new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(reader.error ?? new Error("Unable to read PNG blob."));
    reader.onload = () => {
      const result = typeof reader.result === "string" ? reader.result : "";
      const comma = result.indexOf(",");
      resolve(comma >= 0 ? result.slice(comma + 1) : result);
    };
    reader.readAsDataURL(blob);
  });
}

function pngDataUrlToBlob(value: string) {
  const prefix = "data:image/png;base64,";
  if (!value.startsWith(prefix)) {
    throw new Error("Canvas did not produce a PNG data URL.");
  }
  const binary = atob(value.slice(prefix.length));
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return new Blob([bytes], { type: "image/png" });
}

async function encodeCanvasPng(canvas: HTMLCanvasElement) {
  if (typeof canvas.toBlob === "function") {
    const blob = await new Promise<Blob | null>((resolve) => {
      let settled = false;
      const finish = (value: Blob | null) => {
        if (settled) return;
        settled = true;
        window.clearTimeout(timeout);
        resolve(value);
      };
      const timeout = window.setTimeout(() => finish(null), 750);
      try {
        canvas.toBlob(finish, "image/png");
      } catch {
        finish(null);
      }
    });
    if (blob) return blob;
  }

  // WKWebView can expose canvas.toBlob() but return null for SVG-backed
  // canvases. toDataURL() uses a different WebKit encoding path and is stable
  // on the same canvas, so use it as the required Word compatibility fallback.
  return pngDataUrlToBlob(canvas.toDataURL("image/png"));
}

/** The rows the formula's ink covers, as fractions of the image height (Word for Mac places inline pictures
 *  by the ink centre). */
function measurePngInk(
  context: CanvasRenderingContext2D,
  width: number,
  height: number,
  opaqueBackground: string,
) {
  const backgroundRgb = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(
    opaqueBackground,
  );
  const backgroundChannels = backgroundRgb
    ? backgroundRgb.slice(1).map((channel) => Number.parseInt(channel, 16))
    : null;
  const pixels = context.getImageData(0, 0, width, height).data;
  let inkTop = height;
  let inkBottom = -1;
  for (let index = 0; index < pixels.length; index += 4) {
    const alpha = pixels[index + 3];
    if (alpha < 16) continue;
    const differsFromBackground = backgroundChannels
      ? Math.abs(pixels[index] - backgroundChannels[0]) > 10 ||
        Math.abs(pixels[index + 1] - backgroundChannels[1]) > 10 ||
        Math.abs(pixels[index + 2] - backgroundChannels[2]) > 10
      : pixels[index] < 245 ||
        pixels[index + 1] < 245 ||
        pixels[index + 2] < 245;
    if (!differsFromBackground) continue;
    const row = Math.floor(index / 4 / width);
    if (row < inkTop) inkTop = row;
    if (row > inkBottom) inkBottom = row;
  }
  if (inkBottom < inkTop) {
    throw new Error("PNG rasterization produced no visible formula ink.");
  }
  const inkTopRatio = inkTop / height;
  const inkBottomRatio = (inkBottom + 1) / height;
  return { inkTopRatio, inkBottomRatio, inkCenterYRatio: (inkTopRatio + inkBottomRatio) / 2 };
}

export async function svgToPng(
  svgResult: Pick<SvgExportResult, "base64" | "width" | "height">,
  options: PngExportOptions = {},
): Promise<PngExportResult> {
  if (typeof document === "undefined" || typeof Image === "undefined") {
    throw new Error("PNG export requires a browser canvas environment.");
  }

  const scale = positiveFinite(options.scale ?? 2, 2);
  const width = Math.max(1, Math.ceil(svgResult.width * scale));
  const height = Math.max(1, Math.ceil(svgResult.height * scale));
  const image = new Image();
  image.decoding = "async";
  const source = `data:image/svg+xml;base64,${svgResult.base64}`;

  await new Promise<void>((resolve, reject) => {
    image.onload = () => resolve();
    image.onerror = () => reject(new Error("Unable to rasterize the generated SVG."));
    image.src = source;
  });

  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d");
  if (!context) throw new Error("Unable to create a PNG canvas context.");
  const requestedBackground = options.background ?? "transparent";
  const opaqueBackground =
    requestedBackground === "white" ? "#ffffff" : requestedBackground;
  if (opaqueBackground !== "transparent") {
    context.fillStyle = opaqueBackground;
    context.fillRect(0, 0, width, height);
  }
  context.drawImage(image, 0, 0, width, height);

  if (APP_PLATFORM === "macos") {
    // macOS: the ink rows travel with the picture, and the PNG is encoded the way WKWebView does reliably
    const ink = measurePngInk(context, width, height, opaqueBackground);
    const blob = await encodeCanvasPng(canvas);
    return { blob, base64: await blobToBase64(blob), width, height, ...ink };
  }

  // Windows: the Office payload needs base64. Encode it directly: async canvas encoding
  // waits for a one-second idle-task timeout in a hidden converter WebView.
  const dataUrl = canvas.toDataURL("image/png");
  const base64 = dataUrl.slice(dataUrl.indexOf(",") + 1);
  if (!base64) {
    // a canvas larger than the browser allows encodes as "data:,"
    throw new Error(`The PNG of this formula is empty (canvas ${width}×${height} px).`);
  }
  const blob = new Blob(
    [Uint8Array.from(atob(base64), (character) => character.charCodeAt(0))],
    { type: "image/png" },
  );
  return {
    blob,
    base64,
    width,
    height,
  };
}
