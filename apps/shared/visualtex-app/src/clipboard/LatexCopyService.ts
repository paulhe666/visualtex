import { validateLatex } from "mathlive/ssr";
import { commandRegistry } from "../autocomplete/commandRegistry.ts";
import { normalizeMathModeSource } from "../math/mathModeSource";
import {
  normalizeCanonicalUprightCommands,
  normalizeMathLiveCanonicalUprightCommands,
} from "../editor/normalizeChineseLatex.ts";
import { findCustomSymbolByCommand } from "../math/customSymbolRegistry.ts";
import { isSingleCompleteLatexEnvironment } from "../math/latexEnvironment.ts";
import { VISUALTEX_PHYSICS_KERNEL_MACROS } from "../math/physicsKernelMacros.ts";
import {
  compatibilityCommandNames,
  compatibilityRequiredArgumentCounts,
} from "../autocomplete/compatibilityCommands.ts";
import {
  restoreLatexAlignmentMarkers,
  stripVisualTexAlignmentMarkers,
  VISUALTEX_ALIGNMENT_MARKER_LATEX,
} from "../editor/alignmentMarkers.ts";
import type {
  FormulaDisplayStyle,
  FormulaLine,
  FormulaLineMode,
  LatexCodeFormat,
  LatexFormatProfile,
} from "../types/formula";
import { resolveFormulaDisplayStyle } from "./latexFormatProfile";
import { toPortableBoldLatex } from "./portableBoldLatex";
import { storedLatexToUser } from "../math/examZhSymbols";

export type LatexCodeFormatGroup = "single" | "multi";

export interface LatexCodeFormatDefinition {
  id: LatexCodeFormat;
  group: LatexCodeFormatGroup;
  titleZh: string;
  titleEn: string;
  hint: string;
  descriptionZh: string;
  descriptionEn: string;
  numbered?: boolean;
}

export const DEFAULT_LATEX_CODE_FORMAT: LatexCodeFormat = "display-dollar";

export const latexCodeFormats: readonly LatexCodeFormatDefinition[] = [
  {
    id: "raw",
    group: "single",
    titleZh: "纯 LaTeX 源码",
    titleEn: "Raw LaTeX",
    hint: "\\frac{x}{y}",
    descriptionZh: "每个公式占一行，不添加环境",
    descriptionEn: "One formula per line without wrappers",
  },
  {
    id: "mixed-inline-display",
    group: "single",
    titleZh: "混合 LaTeX · 行内 / 行间",
    titleEn: "Mixed LaTeX · inline / display",
    hint: "文字$x$  /  $$y$$",
    descriptionZh:
      "每行独立选择行内/行间；回车继承，新建行内/行间行与切换当前行的快捷键见快捷键设置；行内文字放在 $...$ 外",
    descriptionEn:
      "Choose per row; Enter inherits; new inline/display rows and switching a row use the shortcuts in the hotkey settings; inline text stays outside $...$",
  },
  {
    id: "inline-dollar",
    group: "single",
    titleZh: "行内公式 · 美元符号",
    titleEn: "Inline math · dollar signs",
    hint: "$ ... $",
    descriptionZh: "每个公式分别使用 $...$",
    descriptionEn: "Wrap every formula with $...$",
  },
  {
    // Keep the historical id so persisted user preferences continue to load.
    // The public format now uses the standard inline-math $...$ delimiter.
    id: "inline-text-double-dollar",
    group: "single",
    titleZh: "行内公式 · 文字在公式外",
    titleEn: "Inline formula · text outside math",
    hint: "文字$x^2$文字",
    descriptionZh:
      "顶层文字直接放在公式环境外，公式片段使用 $...$；上下标等公式结构中的中文仍保留 \\text{}",
    descriptionEn:
      "Keep top-level text outside math and wrap formula fragments with $...$; Chinese inside scripts and other math structures remains in \\text{}",
  },
  {
    id: "inline-paren",
    group: "single",
    titleZh: "行内公式 · 圆括号",
    titleEn: "Inline math · parentheses",
    hint: "\\( ... \\)",
    descriptionZh: "每个公式分别使用 \\( ... \\)",
    descriptionEn: "Wrap every formula with \\( ... \\)",
  },
  {
    id: "display-dollar",
    group: "single",
    titleZh: "行间公式 · 双美元符号",
    titleEn: "Display math · double dollars",
    hint: "$$ ... $$",
    descriptionZh: "每个公式分别使用 $$...$$",
    descriptionEn: "Wrap every formula with $$...$$",
  },
  {
    id: "display-bracket",
    group: "single",
    titleZh: "行间公式 · 方括号",
    titleEn: "Display math · brackets",
    hint: "\\[ ... \\]",
    descriptionZh: "每个公式分别使用 \\[ ... \\]",
    descriptionEn: "Wrap every formula with \\[ ... \\]",
  },
  {
    id: "equation",
    group: "single",
    titleZh: "equation · 自动编号",
    titleEn: "equation · numbered",
    hint: "\\begin{equation}",
    descriptionZh: "每个公式一个 equation 环境并自动编号",
    descriptionEn: "One numbered equation environment per formula",
    numbered: true,
  },
  {
    id: "equation-star",
    group: "single",
    titleZh: "equation* · 不编号",
    titleEn: "equation* · unnumbered",
    hint: "\\begin{equation*}",
    descriptionZh: "每个公式一个 equation* 环境，不显示编号",
    descriptionEn: "One unnumbered equation* environment per formula",
    numbered: false,
  },
  {
    id: "align",
    group: "multi",
    titleZh: "align · 多行自动编号",
    titleEn: "align · numbered rows",
    hint: "\\begin{align}",
    descriptionZh: "所有公式合并为一个 align 环境，每行自动编号",
    descriptionEn: "Combine all formulas into one numbered align environment",
    numbered: true,
  },
  {
    id: "align-star",
    group: "multi",
    titleZh: "align* · 多行不编号",
    titleEn: "align* · unnumbered rows",
    hint: "\\begin{align*}",
    descriptionZh: "所有公式合并为一个 align* 环境，不显示编号",
    descriptionEn: "Combine all formulas into one unnumbered align* environment",
    numbered: false,
  },
  {
    id: "aligned",
    group: "multi",
    titleZh: "aligned · 方括号行间公式",
    titleEn: "aligned · bracket display",
    hint: "\\[ \\begin{aligned}",
    descriptionZh: "所有公式合并到 \\[...\\] 内的 aligned 环境",
    descriptionEn: "Combine all formulas in an aligned environment inside \\[...\\]",
    numbered: false,
  },
  {
    id: "gather",
    group: "multi",
    titleZh: "gather · 多行自动编号",
    titleEn: "gather · numbered rows",
    hint: "\\begin{gather}",
    descriptionZh: "所有公式居中排列，每行自动编号",
    descriptionEn: "Center all formulas and number every row",
    numbered: true,
  },
  {
    id: "gather-star",
    group: "multi",
    titleZh: "gather* · 多行不编号",
    titleEn: "gather* · unnumbered rows",
    hint: "\\begin{gather*}",
    descriptionZh: "所有公式居中排列，不显示编号",
    descriptionEn: "Center all formulas without row numbers",
    numbered: false,
  },
  {
    id: "multline",
    group: "multi",
    titleZh: "multline · 长公式自动编号",
    titleEn: "multline · numbered",
    hint: "\\begin{multline}",
    descriptionZh: "把多行内容视为一个长公式并生成一个编号",
    descriptionEn: "Treat the rows as one long equation with one number",
    numbered: true,
  },
  {
    id: "multline-star",
    group: "multi",
    titleZh: "multline* · 长公式不编号",
    titleEn: "multline* · unnumbered",
    hint: "\\begin{multline*}",
    descriptionZh: "把多行内容视为一个长公式，不显示编号",
    descriptionEn: "Treat the rows as one long equation without a number",
    numbered: false,
  },
  {
    id: "equation-split",
    group: "multi",
    titleZh: "equation + split · 单一编号",
    titleEn: "equation + split · one number",
    hint: "\\begin{equation} \\begin{split}",
    descriptionZh: "所有公式放入 split，并由外层 equation 生成一个编号",
    descriptionEn: "Put all formulas in split with one outer equation number",
    numbered: true,
  },
  {
    id: "equation-star-split",
    group: "multi",
    titleZh: "equation* + split · 不编号",
    titleEn: "equation* + split · unnumbered",
    hint: "\\begin{equation*} \\begin{split}",
    descriptionZh: "所有公式放入 split，外层 equation* 不显示编号",
    descriptionEn: "Put all formulas in split inside an unnumbered equation*",
    numbered: false,
  },
] as const;

export function isLatexCodeFormat(value: unknown): value is LatexCodeFormat {
  return latexCodeFormats.some((format) => format.id === value);
}

export function getLatexCodeFormatDefinition(
  format: LatexCodeFormat,
): LatexCodeFormatDefinition {
  return (
    latexCodeFormats.find((definition) => definition.id === format) ??
    latexCodeFormats.find(
      (definition) => definition.id === DEFAULT_LATEX_CODE_FORMAT,
    )!
  );
}

export function splitLatexLines(latex: string): string[] {
  const lines = latex.replace(/\r\n?/g, "\n").split("\n");
  return lines.length ? lines : [""];
}

function filledLogicalFormulaLines(lines: readonly string[]): string[] {
  const normalized = lines
    .map((line) =>
      normalizeMathLiveCanonicalUprightCommands(
        normalizeMathModeSource(String(line ?? "").replace(/\r\n?/g, "\n")),
      ).trim(),
    )
    .filter(Boolean);
  return normalized.length ? normalized : [""];
}

function filledFormulaLines(latex: string): string[] {
  return filledLogicalFormulaLines(splitLatexLines(latex));
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function wrapEnvironment(name: string, body: string): string {
  return `\\begin{${name}}\n${body}\n\\end{${name}}`;
}

function isEscaped(source: string, index: number): boolean {
  let slashCount = 0;
  for (let cursor = index - 1; cursor >= 0 && source[cursor] === "\\"; cursor -= 1) {
    slashCount += 1;
  }
  return slashCount % 2 === 1;
}

interface EnvironmentToken {
  kind: "begin" | "end";
  name: string;
  end: number;
}

function readEnvironmentToken(source: string, index: number): EnvironmentToken | null {
  if (source[index] !== "\\" || isEscaped(source, index)) return null;
  const match = source.slice(index).match(/^\\(begin|end)\s*\{\s*([A-Za-z]+\*?)\s*\}/);
  if (!match) return null;
  return {
    kind: match[1] as EnvironmentToken["kind"],
    name: match[2],
    end: index + match[0].length,
  };
}

function updateEnvironmentStack(stack: string[], token: EnvironmentToken) {
  if (token.kind === "begin") {
    stack.push(token.name);
    return;
  }
  const matchingIndex = stack.lastIndexOf(token.name);
  if (matchingIndex >= 0) stack.splice(matchingIndex, 1);
}

function encodeTopLevelAlignmentMarkers(latex: string): string {
  let result = "";
  let braceDepth = 0;
  const environments: string[] = [];

  for (let index = 0; index < latex.length; index += 1) {
    const token = readEnvironmentToken(latex, index);
    if (token) {
      result += latex.slice(index, token.end);
      updateEnvironmentStack(environments, token);
      index = token.end - 1;
      continue;
    }

    const character = latex[index];
    if (character === "{" && !isEscaped(latex, index)) braceDepth += 1;
    else if (character === "}" && !isEscaped(latex, index)) {
      braceDepth = Math.max(0, braceDepth - 1);
    }

    if (
      character === "&" &&
      !isEscaped(latex, index) &&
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

// gather/multline have a single column: a top-level '&' (for example the empty
// left cell of a row typed in align mode) is a LaTeX error there.
function stripTopLevelAlignmentTabs(latex: string): string {
  let result = "";
  let braceDepth = 0;
  const environments: string[] = [];
  for (let index = 0; index < latex.length; index += 1) {
    const token = readEnvironmentToken(latex, index);
    if (token) {
      result += latex.slice(index, token.end);
      updateEnvironmentStack(environments, token);
      index = token.end - 1;
      continue;
    }
    const character = latex[index];
    if (character === "{" && !isEscaped(latex, index)) braceDepth += 1;
    else if (character === "}" && !isEscaped(latex, index)) {
      braceDepth = Math.max(0, braceDepth - 1);
    }
    if (
      character === "&" &&
      !isEscaped(latex, index) &&
      braceDepth === 0 &&
      environments.length === 0
    ) {
      continue;
    }
    result += character;
  }
  return result.replace(/\s{2,}/g, " ").trim();
}

function formatRows(lines: string[], preserveAlignmentMarkers: boolean): string {
  return lines
    .map((line, index) => {
      const content = preserveAlignmentMarkers
        ? restoreLatexAlignmentMarkers(line)
        : stripTopLevelAlignmentTabs(stripVisualTexAlignmentMarkers(line));
      return index < lines.length - 1 ? `${content} \\\\` : content;
    })
    .join("\n");
}

type InlineTextSegment = {
  kind: "math" | "text";
  value: string;
};

function readBalancedGroupEnd(
  source: string,
  openingIndex: number,
  opening = "{",
  closing = "}",
): number | null {
  if (source[openingIndex] !== opening) return null;
  let depth = 0;
  for (let index = openingIndex; index < source.length; index += 1) {
    if (source[index] === "%" && !isEscaped(source, index)) {
      const lineEnd = source.indexOf("\n", index);
      if (lineEnd < 0) return null;
      index = lineEnd;
      continue;
    }
    if (source[index] === opening && !isEscaped(source, index)) depth += 1;
    else if (source[index] === closing && !isEscaped(source, index)) {
      depth -= 1;
      if (depth === 0) return index + 1;
      if (depth < 0) return null;
    }
  }
  return null;
}

function appendInlineTextSegment(
  segments: InlineTextSegment[],
  kind: InlineTextSegment["kind"],
  value: string,
) {
  if (!value) return;
  const previous = segments.at(-1);
  if (previous?.kind === kind) previous.value += value;
  else segments.push({ kind, value });
}

function splitTopLevelTextSegments(latex: string): InlineTextSegment[] {
  const segments: InlineTextSegment[] = [];
  const environments: string[] = [];
  let math = "";
  let braceDepth = 0;
  let fenceDepth = 0;

  const flushMath = () => {
    appendInlineTextSegment(segments, "math", math);
    math = "";
  };

  for (let index = 0; index < latex.length; index += 1) {
    if (latex[index] === "%" && !isEscaped(latex, index)) {
      const lineEnd = latex.indexOf("\n", index);
      const end = lineEnd < 0 ? latex.length : lineEnd + 1;
      math += latex.slice(index, end);
      index = end - 1;
      continue;
    }
    const token = readEnvironmentToken(latex, index);
    if (token) {
      math += latex.slice(index, token.end);
      updateEnvironmentStack(environments, token);
      index = token.end - 1;
      continue;
    }

    if (
      braceDepth === 0 &&
      fenceDepth === 0 &&
      environments.length === 0 &&
      !isEscaped(latex, index) &&
      /^\\text\s*\{/.test(latex.slice(index))
    ) {
      const openingBrace = skipLatexWhitespace(latex, index + "\\text".length);
      const end = readBalancedGroupEnd(latex, openingBrace);
      if (end !== null && !/[_^]/.test(latex[skipLatexWhitespace(latex, end)] ?? "")) {
        flushMath();
        appendInlineTextSegment(
          segments,
          "text",
          latex.slice(openingBrace + 1, end - 1),
        );
        index = end - 1;
        continue;
      }
    }

    if (latex[index] === "\\" && !isEscaped(latex, index)) {
      const commandEnd = readLatexCommandEnd(latex, index);
      const command = latex.slice(index + 1, commandEnd);
      if (braceDepth === 0 && fenceDepth === 0 && environments.length === 0 &&
          /^(?:over|atop|choose|brace|brack|above|overwithdelims|atopwithdelims|abovewithdelims)$/.test(command)) {
        // An infix fraction consumes the whole surrounding math group, including
        // text before/after the command. It cannot be split into separate spans.
        return [{ kind: "math", value: latex }];
      }
      if (command === "left" || command === "mleft") fenceDepth += 1;
      if (command === "right" || command === "mright") {
        fenceDepth = Math.max(0, fenceDepth - 1);
      }
      // An unbraced argument is still part of its command. Moving its text
      // outside math would change the formula, just as splitting a fence does.
      const end = readCompleteMathAtomEnd(latex, index) ?? commandEnd;
      math += latex.slice(index, end);
      index = end - 1;
      continue;
    }
    if ((latex[index] === "_" || latex[index] === "^") && !isEscaped(latex, index)) {
      const end = readCompleteMathAtomEnd(latex, index + 1);
      if (end !== null) {
        math += latex.slice(index, end);
        index = end - 1;
        continue;
      }
    }

    const character = latex[index];
    if (character === "{" && !isEscaped(latex, index)) braceDepth += 1;
    else if (character === "}" && !isEscaped(latex, index)) {
      braceDepth = Math.max(0, braceDepth - 1);
    }
    math += character;
  }

  flushMath();
  return segments;
}

function formatInlineTextDollar(latex: string): string {
  const segments = splitTopLevelTextSegments(latex);
  if (!segments.length) return "";
  return segments
    .map((segment) => {
      if (segment.kind === "text") return segment.value;
      const math = segment.value.trim();
      return math ? `$${math}$` : "";
    })
    .join("");
}

function escapeOutsideTextForMath(value: string): string {
  return value.replace(/(?<!\\)([{}])/g, "\\$1");
}

function findUnescapedDollar(value: string, from: number): number {
  for (let index = Math.max(0, from); index < value.length; index += 1) {
    if (value[index] !== "$" || isEscaped(value, index)) continue;
    return index;
  }
  return -1;
}

function parseInlineTextSingleDollarLine(line: string): string | null {
  let result = "";
  let cursor = 0;
  while (cursor < line.length) {
    const opening = findUnescapedDollar(line, cursor);
    if (opening < 0) {
      const text = line.slice(cursor);
      if (text) result += `\\text{${escapeOutsideTextForMath(text)}}`;
      break;
    }
    // A doubled delimiter belongs to the legacy format and is handled by the
    // compatibility parser below, never interpreted as an empty $...$ fragment.
    if (line[opening + 1] === "$" && !isEscaped(line, opening + 1)) return null;
    const text = line.slice(cursor, opening);
    if (text) result += `\\text{${escapeOutsideTextForMath(text)}}`;
    const closing = findUnescapedDollar(line, opening + 1);
    if (closing < 0) return null;
    const math = line.slice(opening + 1, closing).trim();
    result += math;
    cursor = closing + 1;
  }
  return result || "";
}

function parseInlineTextLegacyDoubleDollarLine(line: string): string | null {
  let result = "";
  let cursor = 0;
  while (cursor < line.length) {
    const opening = line.indexOf("$$", cursor);
    if (opening < 0) {
      const text = line.slice(cursor);
      if (text) result += `\\text{${escapeOutsideTextForMath(text)}}`;
      break;
    }
    const text = line.slice(cursor, opening);
    if (text) result += `\\text{${escapeOutsideTextForMath(text)}}`;
    const closing = line.indexOf("$$", opening + 2);
    if (closing < 0) return null;
    const math = line.slice(opening + 2, closing).trim();
    result += math;
    cursor = closing + 2;
  }
  return result || "";
}

function parseInlineTextDollarLine(line: string): string | null {
  const single = parseInlineTextSingleDollarLine(line);
  if (single !== null) return single;
  // Existing clipboard/history text written by older VisualTeX builds remains
  // importable, while every newly formatted result is emitted with single dollars.
  return parseInlineTextLegacyDoubleDollarLine(line);
}

function parseInlineTextDollarLines(source: string): string[] {
  const values: string[] = [];
  for (const line of source.split("\n")) {
    if (!line.trim()) continue;
    const value = parseInlineTextDollarLine(line);
    if (value === null) return [];
    values.push(value);
  }
  return values;
}

interface MixedLatexRow {
  value: string;
  mode: FormulaLineMode;
}

function parseMixedLatexRows(source: string): MixedLatexRow[] | null {
  const rows: MixedLatexRow[] = [];
  for (const rawLine of source.split("\n")) {
    const line = rawLine.trim();
    if (!line) continue;
    if (line.startsWith("$$")) {
      if (!line.endsWith("$$") || line.length < 4) return null;
      const value = line.slice(2, -2).trim();
      rows.push({ value, mode: "display" });
      continue;
    }
    if (line.includes("$$")) return null;
    const value = parseInlineTextDollarLine(line);
    if (value === null) return null;
    rows.push({ value, mode: "inline" });
  }
  return rows.length ? rows : null;
}

export function formatFormulaLines(
  formulaLines: readonly FormulaLine[],
  format: LatexCodeFormat,
): string {
  if (format !== "mixed-inline-display") {
    return formatLatexLines(
      formulaLines.map((line) => line.latex),
      format,
    );
  }
  const lines = formulaLines
    .map((line) => ({
      latex: normalizeMathLiveCanonicalUprightCommands(
        normalizeMathModeSource(String(line.latex ?? "").replace(/\r\n?/g, "\n")),
      ).trim(),
      mode: line.mode === "inline" ? ("inline" as const) : ("display" as const),
    }))
    .filter((line) => line.latex.length > 0);
  if (!lines.length) return "";
  return lines
    .map(({ latex, mode }) => {
      const plain = stripVisualTexAlignmentMarkers(latex);
      return mode === "inline"
        ? formatInlineTextDollar(plain)
        : `$$${plain}$$`;
    })
    .join("\n");
}

function wrapInlineMathWithProfile(
  latex: string,
  profile: LatexFormatProfile,
): string {
  return profile.inlineWrapper === "paren"
    ? `\\(${latex}\\)`
    : `$${latex}$`;
}

function formatInlineTextOutsideMath(
  latex: string,
  profile: LatexFormatProfile,
): string {
  const segments = splitTopLevelTextSegments(latex);
  if (!segments.length) return "";
  return segments
    .map((segment) => {
      if (segment.kind === "text") return segment.value;
      const math = segment.value.trim();
      return math ? wrapInlineMathWithProfile(math, profile) : "";
    })
    .join("");
}

function rootInternalMultiline(
  latex: string,
): { environment: "aligned" | "gathered"; rows: string[] } | null {
  const trimmed = latex.trim();
  const match = trimmed.match(
    /^\\begin\{(aligned|gathered)\}([\s\S]*)\\end\{\1\}$/,
  );
  if (!match) return null;
  const rows = splitTopLevelRows(match[2] ?? "");
  return rows.length
    ? {
        environment: match[1] as "aligned" | "gathered",
        rows,
      }
    : null;
}

function formatUniversalDisplayLine(
  latex: string,
  style: FormulaDisplayStyle | undefined,
  profile: LatexFormatProfile,
) {
  const resolved = resolveFormulaDisplayStyle(style, profile);
  if (resolved === "bracket") {
    return `\\[\n${latex}\n\\]`;
  }
  if (resolved === "equation" || resolved === "equation-star") {
    return wrapEnvironment(
      resolved === "equation" ? "equation" : "equation*",
      latex,
    );
  }
  return `$$\n${latex}\n$$`;
}

/**
 * A multi-line formula in its own environment. The profile's gather/align choice is only what a new one starts as;
 * its numbering always decides the star. A wrapper written around aligned/gathered rows stays.
 */
function formatUniversalMultiline(
  rows: string[],
  environment: "aligned" | "gathered",
  style: FormulaDisplayStyle | undefined,
  profile: LatexFormatProfile,
) {
  const body = formatRows(rows, environment === "aligned");
  if (
    style === "double-dollar" ||
    style === "bracket" ||
    style === "equation" ||
    style === "equation-star"
  ) {
    return formatUniversalDisplayLine(wrapEnvironment(environment, body), style, profile);
  }
  return wrapEnvironment((environment === "aligned" ? "align" : "gather") + (profile.numbered ? "" : "*"), body);
}

/**
 * Serialize the mixed visual document with one persistent format profile.
 * Row mode, per-row display overrides and a multi-line formula's environment
 * are document data; the profile only supplies reusable defaults.
 */
export function formatFormulaLinesUniversal(
  formulaLines: readonly FormulaLine[],
  profile: LatexFormatProfile,
): string {
  const blocks = formulaLines.flatMap((line) => {
    const normalized = normalizeCanonicalUprightCommands(
      String(line.latex ?? "").replace(/\r\n?/g, "\n"),
    ).trim();
    if (!normalized) return [];

    const multiline = rootInternalMultiline(normalized);
    if (multiline) {
      return [
        formatUniversalMultiline(multiline.rows, multiline.environment, line.displayStyle, profile),
      ];
    }

    const plain = stripVisualTexAlignmentMarkers(normalized);
    if (line.mode === "inline") {
      if (profile.inlineTextPolicy === "outside-math") {
        return [formatInlineTextOutsideMath(plain, profile)];
      }
      return [wrapInlineMathWithProfile(plain, profile)];
    }

    return [formatUniversalDisplayLine(plain, line.displayStyle, profile)];
  });

  return blocks.join("\n\n");
}

export function formatFormulaSelectionUniversal(
  line: FormulaLine,
  selectedLatex: string,
  profile: LatexFormatProfile,
  wholeLine: boolean,
): string {
  if (wholeLine) {
    return formatFormulaLinesUniversal([line], profile);
  }

  const normalizedSelection = normalizeCanonicalUprightCommands(
    String(selectedLatex ?? "").replace(/\r\n?/g, "\n"),
  ).trim();
  if (!normalizedSelection) return "";

  const originalMultiline = rootInternalMultiline(
    normalizeCanonicalUprightCommands(
      String(line.latex ?? "").replace(/\r\n?/g, "\n"),
    ).trim(),
  );
  if (originalMultiline) {
    const rows = splitTopLevelRows(normalizedSelection);
    return formatUniversalMultiline(
      rows.length ? rows : [normalizedSelection],
      originalMultiline.environment,
      line.displayStyle,
      profile,
    );
  }

  return formatFormulaLinesUniversal(
    [{ ...line, latex: normalizedSelection }],
    profile,
  );
}

export function formatLatexLines(
  logicalLines: readonly string[],
  format: LatexCodeFormat,
): string {
  const lines = filledLogicalFormulaLines(logicalLines);
  const plainLines = lines.map(stripVisualTexAlignmentMarkers);

  switch (format) {
    case "raw":
      return plainLines.join("\n");
    case "mixed-inline-display":
      return plainLines.map((line) => `$$${line}$$`).join("\n");
    case "inline-dollar":
      return plainLines.map((line) => `$${line}$`).join("\n");
    case "inline-text-double-dollar":
      return plainLines.map(formatInlineTextDollar).join("\n");
    case "inline-paren":
      return plainLines.map((line) => `\\(${line}\\)`).join("\n");
    case "display-dollar":
      return plainLines.map((line) => `$$\n${line}\n$$`).join("\n\n");
    case "display-bracket":
      return plainLines.map((line) => `\\[\n${line}\n\\]`).join("\n\n");
    case "equation":
      return plainLines.map((line) => wrapEnvironment("equation", line)).join("\n\n");
    case "equation-star":
      return plainLines.map((line) => wrapEnvironment("equation*", line)).join("\n\n");
    case "align":
      return wrapEnvironment("align", formatRows(lines, true));
    case "align-star":
      return wrapEnvironment("align*", formatRows(lines, true));
    case "aligned":
      return `\\[\n${wrapEnvironment("aligned", formatRows(lines, true))}\n\\]`;
    case "gather":
      return wrapEnvironment("gather", formatRows(lines, false));
    case "gather-star":
      return wrapEnvironment("gather*", formatRows(lines, false));
    case "multline":
      return wrapEnvironment("multline", formatRows(lines, false));
    case "multline-star":
      return wrapEnvironment("multline*", formatRows(lines, false));
    case "equation-split":
      return wrapEnvironment(
        "equation",
        wrapEnvironment("split", formatRows(lines, true)),
      );
    case "equation-star-split":
      return wrapEnvironment(
        "equation*",
        wrapEnvironment("split", formatRows(lines, true)),
      );
    default:
      return formatLatexLines(lines, DEFAULT_LATEX_CODE_FORMAT);
  }
}

export function formatLatex(latex: string, format: LatexCodeFormat): string {
  return formatLatexLines(filledFormulaLines(latex), format);
}

function extractEnvironmentBodies(source: string, name: string): string[] {
  const escapedName = escapeRegExp(name);
  const pattern = new RegExp(
    `\\\\begin\\{${escapedName}\\}([\\s\\S]*?)\\\\end\\{${escapedName}\\}`,
    "g",
  );
  return [...source.matchAll(pattern)].map((match) => match[1].trim());
}

function splitTopLevelRows(body: string): string[] {
  const rows: string[] = [];
  let current = "";
  let braceDepth = 0;
  const environments: string[] = [];

  for (let index = 0; index < body.length; index += 1) {
    const token = readEnvironmentToken(body, index);
    if (token) {
      current += body.slice(index, token.end);
      updateEnvironmentStack(environments, token);
      index = token.end - 1;
      continue;
    }

    const character = body[index];
    if (character === "%" && !isEscaped(body, index)) {
      const lineEnd = body.indexOf("\n", index);
      if (lineEnd < 0) {
        current += body.slice(index);
        break;
      }
      current += body.slice(index, lineEnd + 1);
      index = lineEnd;
      continue;
    }

    if (character === "{" && !isEscaped(body, index)) braceDepth += 1;
    else if (character === "}" && !isEscaped(body, index)) {
      braceDepth = Math.max(0, braceDepth - 1);
    }

    if (
      character === "\\" &&
      body[index + 1] === "\\" &&
      braceDepth === 0 &&
      environments.length === 0
    ) {
      rows.push(current.trim());
      current = "";
      index += 1;

      let cursor = index + 1;
      while (/\s/.test(body[cursor] ?? "")) cursor += 1;
      if (body[cursor] === "[") {
        const closingBracket = body.indexOf("]", cursor + 1);
        if (closingBracket >= 0) cursor = closingBracket + 1;
      }
      while (/\s/.test(body[cursor] ?? "")) cursor += 1;
      index = cursor - 1;
      continue;
    }

    current += character;
  }

  if (current.trim() || rows.length === 0) rows.push(current.trim());
  return rows.filter((row) => row.length > 0);
}

function parseWrappedBlocks(source: string, pattern: RegExp): string[] {
  return [...source.matchAll(pattern)]
    .map((match) => match[1].trim())
    .filter(Boolean);
}

function parseInlineDollarLines(source: string): string[] {
  return source
    .split("\n")
    .map((line) => line.trim())
    .filter((line) => line.startsWith("$") && !line.startsWith("$$"))
    .map((line) =>
      line.endsWith("$") && !line.endsWith("$$")
        ? line.slice(1, -1).trim()
        : line.slice(1).trim(),
    )
    .filter(Boolean);
}

function parseMultilineEnvironment(source: string, name: string): string[] {
  const body = extractEnvironmentBodies(source, name)[0];
  if (body === undefined) return [];
  return splitTopLevelRows(body).map(encodeTopLevelAlignmentMarkers);
}

function parseByFormat(source: string, format: LatexCodeFormat): string[] {
  switch (format) {
    case "raw": {
      const normalized = source.trim();
      if (isSingleCompleteLatexEnvironment(normalized)) return [normalized];
      return normalized
        .split("\n")
        .map((line) => line.trim())
        .filter(Boolean);
    }
    case "mixed-inline-display":
      return parseMixedLatexRows(source)?.map((row) => row.value) ?? [];
    case "inline-dollar":
      return parseInlineDollarLines(source);
    case "inline-text-double-dollar":
      return parseInlineTextDollarLines(source);
    case "inline-paren":
      return parseWrappedBlocks(source, /\\\(([\s\S]*?)\\\)/g);
    case "display-dollar":
      return parseWrappedBlocks(source, /\$\$([\s\S]*?)\$\$/g);
    case "display-bracket":
      return parseWrappedBlocks(source, /\\\[([\s\S]*?)\\\]/g);
    case "equation":
      return extractEnvironmentBodies(source, "equation");
    case "equation-star":
      return extractEnvironmentBodies(source, "equation*");
    case "align":
      return parseMultilineEnvironment(source, "align");
    case "align-star":
      return parseMultilineEnvironment(source, "align*");
    case "aligned":
      return parseMultilineEnvironment(source, "aligned");
    case "gather":
      return parseMultilineEnvironment(source, "gather");
    case "gather-star":
      return parseMultilineEnvironment(source, "gather*");
    case "multline":
      return parseMultilineEnvironment(source, "multline");
    case "multline-star":
      return parseMultilineEnvironment(source, "multline*");
    case "equation-split":
    case "equation-star-split":
      return parseMultilineEnvironment(source, "split");
    default:
      return [];
  }
}

function parseCoveredBlocksStrict(
  source: string,
  pattern: RegExp,
): string[] | null {
  pattern.lastIndex = 0;
  const values: string[] = [];
  let cursor = 0;
  for (const match of source.matchAll(pattern)) {
    const index = match.index ?? 0;
    if (source.slice(cursor, index).trim()) return null;
    const value = match[1]?.trim() ?? "";
    // A complete wrapper may be empty while the source is being edited. Reject
    // missing delimiters/uncovered text, not deletion of the last formula atom.
    values.push(value);
    cursor = index + match[0].length;
  }
  if (source.slice(cursor).trim()) return null;
  return values.length ? values : null;
}

function parseEnvironmentBlocksStrict(
  source: string,
  name: string,
): string[] | null {
  const escapedName = escapeRegExp(name);
  return parseCoveredBlocksStrict(
    source,
    new RegExp(
      `\\\\begin\\{${escapedName}\\}([\\s\\S]*?)\\\\end\\{${escapedName}\\}`,
      "g",
    ),
  );
}

function parseSingleMultilineEnvironmentStrict(
  source: string,
  name: string,
): string[] | null {
  const bodies = parseEnvironmentBlocksStrict(source, name);
  if (!bodies || bodies.length !== 1) return null;
  if (!bodies[0].trim()) return [""];
  const rows = splitTopLevelRows(bodies[0]).map(encodeTopLevelAlignmentMarkers);
  return rows.length ? rows : null;
}

function parseInlineDollarLinesStrict(source: string): string[] | null {
  const values: string[] = [];
  for (const rawLine of source.split("\n")) {
    const line = rawLine.trim();
    if (!line) continue;
    if (line === "$$") {
      values.push("");
      continue;
    }
    if (
      line.length < 2 ||
      !line.startsWith("$") ||
      line.startsWith("$$") ||
      !line.endsWith("$") ||
      line.endsWith("$$")
    ) {
      return null;
    }
    const value = line.slice(1, -1).trim();
    values.push(value);
  }
  return values.length ? values : null;
}

function parseInlineParenLinesStrict(source: string): string[] | null {
  const values: string[] = [];
  for (const rawLine of source.split("\n")) {
    const line = rawLine.trim();
    if (!line) continue;
    if (!line.startsWith("\\(") || !line.endsWith("\\)")) return null;
    const value = line.slice(2, -2).trim();
    values.push(value);
  }
  return values.length ? values : null;
}

function parseInlineTextDollarLinesStrict(source: string): string[] | null {
  const values: string[] = [];
  for (const line of source.split("\n")) {
    if (!line.trim()) continue;
    const value = parseInlineTextDollarLine(line);
    if (value === null) return null;
    values.push(value);
  }
  return values.length ? values : null;
}

function parseByFormatStrict(
  source: string,
  format: LatexCodeFormat,
): string[] | null {
  switch (format) {
    case "raw": {
      const normalized = source.trim();
      if (isSingleCompleteLatexEnvironment(normalized)) return [normalized];
      const values = normalized
        .split("\n")
        .map((line) => line.trim())
        .filter(Boolean);
      return values.length ? values : null;
    }
    case "mixed-inline-display":
      return parseMixedLatexRows(source)?.map((row) => row.value) ?? null;
    case "inline-dollar":
      return parseInlineDollarLinesStrict(source);
    case "inline-text-double-dollar":
      return parseInlineTextDollarLinesStrict(source);
    case "inline-paren":
      return parseInlineParenLinesStrict(source);
    case "display-dollar":
      return parseCoveredBlocksStrict(source, /\$\$([\s\S]*?)\$\$/g);
    case "display-bracket":
      return parseCoveredBlocksStrict(source, /\\\[([\s\S]*?)\\\]/g);
    case "equation":
      return parseEnvironmentBlocksStrict(source, "equation");
    case "equation-star":
      return parseEnvironmentBlocksStrict(source, "equation*");
    case "align":
      return parseSingleMultilineEnvironmentStrict(source, "align");
    case "align-star":
      return parseSingleMultilineEnvironmentStrict(source, "align*");
    case "gather":
      return parseSingleMultilineEnvironmentStrict(source, "gather");
    case "gather-star":
      return parseSingleMultilineEnvironmentStrict(source, "gather*");
    case "multline":
      return parseSingleMultilineEnvironmentStrict(source, "multline");
    case "multline-star":
      return parseSingleMultilineEnvironmentStrict(source, "multline*");
    case "aligned": {
      // Internally VisualTeX renders `aligned` as a bare math-mode environment,
      // while the canonical clipboard/source format wraps it in \[...\]. Both
      // spellings describe the same structured formula document. Requiring only
      // the outer display wrapper here made a directly imported genuine aligned
      // environment fall through to raw text, which later became
      // \text{\begin{aligned}...} and failed MathJax in text mode.
      const direct = parseSingleMultilineEnvironmentStrict(source, "aligned");
      if (direct?.length) return direct;
      const outer = parseCoveredBlocksStrict(source, /\\\[([\s\S]*?)\\\]/g);
      if (!outer || outer.length !== 1) return null;
      return parseSingleMultilineEnvironmentStrict(outer[0], "aligned");
    }
    case "equation-split":
    case "equation-star-split": {
      const outerName = format === "equation-split" ? "equation" : "equation*";
      const outer = parseEnvironmentBlocksStrict(source, outerName);
      if (!outer || outer.length !== 1) return null;
      return parseSingleMultilineEnvironmentStrict(outer[0], "split");
    }
    default:
      return null;
  }
}

const requiredCommandArgumentCount = new Map<string, number>([
  ...compatibilityRequiredArgumentCounts,
  ...VISUALTEX_PHYSICS_KERNEL_MACROS.filter((macro) => macro.args > 0).map(
    (macro) => [macro.name, macro.args] as const,
  ),
  ["frac", 2],
  ["dfrac", 2],
  ["tfrac", 2],
  ["cfrac", 2],
  ["binom", 2],
  ["overset", 2],
  ["underset", 2],
  ["stackrel", 2],
  ["stackbin", 2],
  ["sqrt", 1],
  ["text", 1],
  ["textrm", 1],
  ["mathrm", 1],
  ["mathbf", 1],
  ["mathit", 1],
  ["mathsf", 1],
  ["mathtt", 1],
  ["mathbb", 1],
  ["mathcal", 1],
  ["mathfrak", 1],
  ["operatorname", 1],
  ["overline", 1],
  ["underline", 1],
  ["hat", 1],
  ["widehat", 1],
  ["tilde", 1],
  ["widetilde", 1],
  ["vec", 1],
  ["dot", 1],
  ["ddot", 1],
  ["dddot", 1],
  ["ddddot", 1],
  ["check", 1],
  ["breve", 1],
  ["acute", 1],
  ["grave", 1],
  ["mathring", 1],
  ["overbrace", 1],
  ["underbrace", 1],
  ["overarc", 1],
  ["underarc", 1],
  ["overparen", 1],
  ["underparen", 1],
  ["overgroup", 1],
  ["undergroup", 1],
  ["overrightarrow", 1],
  ["overleftarrow", 1],
  ["overleftrightarrow", 1],
  ["underleftarrow", 1],
  ["underrightarrow", 1],
  ["underleftrightarrow", 1],
]);

function skipLatexWhitespace(source: string, start: number): number {
  let index = start;
  while (/\s/.test(source[index] ?? "")) index += 1;
  return index;
}

function readLatexCommandEnd(source: string, start: number): number {
  if (source[start] !== "\\") return start;
  let index = start + 1;
  if (/[A-Za-z]/.test(source[index] ?? "")) {
    while (/[A-Za-z]/.test(source[index] ?? "")) index += 1;
    return index;
  }
  return Math.min(source.length, index + 1);
}

function readLatexArgumentEnd(source: string, start: number): number | null {
  const index = skipLatexWhitespace(source, start);
  if (index >= source.length || source[index] === "}") return null;
  if (source[index] === "{") return readBalancedGroupEnd(source, index);
  if (source[index] === "\\") return readLatexCommandEnd(source, index);
  return index + 1;
}

function readCompleteMathAtomEnd(source: string, start: number, depth = 0): number | null {
  const index = skipLatexWhitespace(source, start);
  if (depth > 100 || index >= source.length || source[index] === "}") return null;
  if (source[index] === "{") return readBalancedGroupEnd(source, index);
  if (source[index] !== "\\") return index + 1;
  let cursor = readLatexCommandEnd(source, index);
  const command = source.slice(index + 1, cursor);
  const count = requiredCommandArgumentCount.get(command) ?? 0;
  if (!count) return cursor;
  cursor = skipLatexWhitespace(source, cursor);
  if (command === "operatorname" && source[cursor] === "*") cursor += 1;
  cursor = skipLatexWhitespace(source, cursor);
  if (command === "sqrt" && source[cursor] === "[") {
    const end = readBalancedGroupEnd(source, cursor, "[", "]");
    if (end === null) return null;
    cursor = end;
  }
  for (let argument = 0; argument < count; argument += 1) {
    const end = readCompleteMathAtomEnd(source, cursor, depth + 1);
    if (end === null) return null;
    cursor = end;
  }
  return cursor;
}

function hasBalancedLatexGroups(source: string): boolean {
  let braceDepth = 0;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (character === "%" && !isEscaped(source, index)) {
      const lineEnd = source.indexOf("\n", index);
      if (lineEnd < 0) break;
      index = lineEnd;
      continue;
    }
    if (isEscaped(source, index)) continue;
    if (character === "{") braceDepth += 1;
    else if (character === "}") {
      if (braceDepth === 0) return false;
      braceDepth -= 1;
    }
  }
  return braceDepth === 0;
}

function hasBalancedEnvironmentPairs(source: string): boolean {
  const stack: string[] = [];
  for (let index = 0; index < source.length; index += 1) {
    if (source[index] === "%" && !isEscaped(source, index)) {
      const lineEnd = source.indexOf("\n", index);
      if (lineEnd < 0) break;
      index = lineEnd;
      continue;
    }
    const token = readEnvironmentToken(source, index);
    if (!token) continue;
    if (token.kind === "begin") stack.push(token.name);
    else {
      if (stack.at(-1) !== token.name) return false;
      stack.pop();
    }
    index = token.end - 1;
  }
  return stack.length === 0;
}

function hasCompleteLeftRightPairs(source: string): boolean {
  let depth = 0;
  const pattern = /\\(left|right)\b/g;
  for (let match = pattern.exec(source); match; match = pattern.exec(source)) {
    if (isEscaped(source, match.index)) continue;
    if (match[1] === "left") depth += 1;
    else {
      if (depth === 0) return false;
      depth -= 1;
    }
  }
  return depth === 0;
}

function hasCompleteRequiredCommandArguments(source: string): boolean {
  for (let index = 0; index < source.length; index += 1) {
    if (source[index] === "%" && !isEscaped(source, index)) {
      const lineEnd = source.indexOf("\n", index);
      if (lineEnd < 0) break;
      index = lineEnd;
      continue;
    }
    if (source[index] !== "\\" || isEscaped(source, index)) continue;
    const commandEnd = readLatexCommandEnd(source, index);
    const command = source.slice(index + 1, commandEnd);
    const requiredArguments = requiredCommandArgumentCount.get(command);
    if (!requiredArguments) {
      index = commandEnd - 1;
      continue;
    }

    let cursor = skipLatexWhitespace(source, commandEnd);
    if (source[cursor] === "*") cursor = skipLatexWhitespace(source, cursor + 1);
    if (command === "sqrt" && source[cursor] === "[") {
      const optionalEnd = readBalancedGroupEnd(source, cursor, "[", "]");
      if (optionalEnd === null) return false;
      cursor = optionalEnd;
    }
    for (let argument = 0; argument < requiredArguments; argument += 1) {
      const argumentEnd = readLatexArgumentEnd(source, cursor);
      if (argumentEnd === null) return false;
      cursor = argumentEnd;
    }
    index = commandEnd - 1;
  }
  return true;
}

const draftKnownCommandNames = (() => {
  const names = new Set<string>([
    "begin", "end", "left", "right", "middle", "text", "operatorname", "mathop",
    "color", "textcolor", "boxed", "placeholder", "limits", "nolimits", "substack",
  ]);
  const collect = (value: string) => {
    for (const match of value.matchAll(/\\([A-Za-z@]+)/g)) names.add(match[1]);
  };
  for (const command of commandRegistry) {
    collect(command.command);
    collect(command.insertTemplate);
    collect(command.previewLatex);
  }
  for (const name of requiredCommandArgumentCount.keys()) names.add(name);
  for (const name of compatibilityCommandNames) names.add(name.replace(/^\\/, ""));
  for (const macro of VISUALTEX_PHYSICS_KERNEL_MACROS) names.add(macro.name);
  return names;
})();

function firstUnknownDraftCommand(latex: string): string | null {
  for (let index = 0; index < latex.length; index += 1) {
    if (latex[index] === "%" && !isEscaped(latex, index)) {
      const lineEnd = latex.indexOf("\n", index);
      if (lineEnd < 0) break;
      index = lineEnd;
      continue;
    }
    if (latex[index] !== "\\" || isEscaped(latex, index)) continue;
    const commandEnd = readLatexCommandEnd(latex, index);
    if (commandEnd <= index + 1) continue;
    const command = latex.slice(index + 1, commandEnd);
    if (!/^[A-Za-z@]+$/u.test(command)) continue;
    if (
      draftKnownCommandNames.has(command) ||
      findCustomSymbolByCommand(command)
    ) {
      index = commandEnd - 1;
      continue;
    }
    // The toolbar registry is a subset of MathLive's vocabulary (even \pm
    // and delimiter aliases can be absent). Ask the renderer about the command
    // token, leaving incomplete groups/arguments to the draft checks above.
    if (!validateLatex(`\\${command}`).some((error) => error.code === "unknown-command")) {
      draftKnownCommandNames.add(command);
      index = commandEnd - 1;
      continue;
    }
    return command;
  }
  return null;
}

const physicsMatrixDraftCommands = new Set(
  VISUALTEX_PHYSICS_KERNEL_MACROS
    .filter((macro) => macro.args === 1 && macro.def.includes("\\begin{"))
    .map((macro) => macro.name),
);

function normalizePhysicsMatrixDraftForValidation(latex: string): string {
  let normalized = "";
  for (let index = 0; index < latex.length;) {
    if (latex[index] !== "\\" || isEscaped(latex, index)) {
      normalized += latex[index];
      index += 1;
      continue;
    }
    const commandEnd = readLatexCommandEnd(latex, index);
    const command = latex.slice(index + 1, commandEnd);
    const argumentStart = skipLatexWhitespace(latex, commandEnd);
    const argumentEnd = physicsMatrixDraftCommands.has(command)
      ? readBalancedGroupEnd(latex, argumentStart)
      : null;
    if (argumentEnd !== null) {
      // The installed MathLive kernel parses these as real arrays. The stock
      // SSR validator does not know the new command names, so it incorrectly
      // treats their row separator (\\) as an unknown command. Validate the
      // same matrix contents inside an equivalent standard environment.
      const environment = VISUALTEX_PHYSICS_KERNEL_MACROS.find(
        (macro) => macro.name === command,
      )?.def.includes("\\begin{smallmatrix}") ? "smallmatrix" : "matrix";
      const contents = normalizePhysicsMatrixDraftForValidation(
        latex.slice(argumentStart + 1, argumentEnd - 1),
      );
      normalized += `\\begin{${environment}}${contents}\\end{${environment}}`;
      index = argumentEnd;
    } else {
      normalized += latex.slice(index, commandEnd);
      index = commandEnd;
    }
  }
  return normalized;
}

function validateFormulaDraft(latex: string, requireExport = true): string | null {
  if (!latex.trim()) return null;
  const trimmed = latex.trimEnd();
  if (
    (trimmed.endsWith("\\") && !isEscaped(trimmed, trimmed.length - 1)) ||
    /\\begin\s*$/.test(trimmed) ||
    /\\begin\s*\{\s*\}\s*$/.test(trimmed)
  ) {
    return "incomplete-environment-command";
  }
  if (!hasBalancedLatexGroups(latex)) return "unbalanced-group";
  if (!hasBalancedEnvironmentPairs(latex)) return "incomplete-environment";
  if (!hasCompleteLeftRightPairs(latex)) return "incomplete-delimiter";
  if (/(^|[^\\])[_^]\s*$/.test(latex)) return "incomplete-script";
  if (!hasCompleteRequiredCommandArguments(latex)) {
    return "incomplete-command-arguments";
  }
  if (firstUnknownDraftCommand(latex)) return "unknown-command";
  const errors = validateLatex(normalizePhysicsMatrixDraftForValidation(latex)).filter(
    (error) =>
      !(
        error.code === "unknown-command" &&
        typeof error.arg === "string" &&
        (
          findCustomSymbolByCommand(error.arg) ||
          compatibilityCommandNames.has(error.arg.replace(/^\\/, "")) ||
          VISUALTEX_PHYSICS_KERNEL_MACROS.some(
            (macro) => macro.name === error.arg?.replace(/^\\/, ""),
          )
        )
      ),
  );
  if (errors.length) return errors[0]?.code ?? "invalid-latex";
  if (!requireExport) return null;

  // The source editor is an authoring surface, not an export gate. At this
  // point the draft is structurally complete, uses known commands, and passes
  // MathLive's own validator. Do not reject otherwise editable source merely
  // because the separate MathJax/Word export pipeline has a narrower grammar
  // (for example nested text-style commands that MathLive edits correctly).
  //
  // Export paths perform their own conversion validation when the user
  // actually exports/inserts the formula. Keeping that validation out of the
  // live source loop also means adding/removing formula rows cannot leave the
  // editor stuck in a false "source validation failed" state.
  return null;
}

interface DraftPreviewEnvironment {
  name: string;
  end: number;
}

function completeArrayEnvironmentArgumentsForPreview(source: string) {
  const beginToken = "\\begin{array}";
  let preview = source;
  let cursor = 0;

  while (cursor < preview.length) {
    const beginIndex = preview.indexOf(beginToken, cursor);
    if (beginIndex < 0) break;
    const tokenEnd = beginIndex + beginToken.length;
    const argumentStart = skipLatexWhitespace(preview, tokenEnd);
    if (preview[argumentStart] !== "{") {
      preview = preview.slice(0, tokenEnd) + "{c}" + preview.slice(tokenEnd);
      cursor = tokenEnd + 3;
      continue;
    }

    const argumentEnd = readBalancedGroupEnd(preview, argumentStart);
    if (argumentEnd !== null) {
      cursor = argumentEnd;
      continue;
    }

    const partial = preview.slice(argumentStart + 1);
    const safePrefix = partial.match(/^[lcr]+/)?.[0] ?? "c";
    const partialLength = partial.match(/^[lcr]+/)?.[0].length ?? 0;
    const partialEnd = argumentStart + 1 + partialLength;
    preview =
      preview.slice(0, argumentStart) +
      `{${safePrefix}}` +
      preview.slice(partialEnd);
    cursor = argumentStart + safePrefix.length + 2;
  }

  return preview.replace(
    /(\\begin\{array\}\s*\{[^{}]*\})(\s*)(\\end\{array\})/g,
    "$1$2\\placeholder{}$3",
  );
}

function completeUnclosedCurlyGroupsForPreview(source: string) {
  const stack: Array<{ hasContent: boolean }> = [];
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (character === "%" && !isEscaped(source, index)) {
      const lineEnd = source.indexOf("\n", index);
      if (lineEnd < 0) break;
      index = lineEnd;
      continue;
    }
    if (isEscaped(source, index)) continue;
    if (character === "{") {
      if (stack.length) stack[stack.length - 1].hasContent = true;
      stack.push({ hasContent: false });
      continue;
    }
    if (character === "}") {
      if (!stack.length) return source;
      stack.pop();
      continue;
    }
    if (stack.length && !/\s/.test(character)) {
      stack[stack.length - 1].hasContent = true;
    }
  }
  if (!stack.length) return source;

  let suffix = "";
  for (let index = stack.length - 1; index >= 0; index -= 1) {
    if (!stack[index].hasContent) suffix += "\\placeholder{}";
    suffix += "}";
  }
  return source + suffix;
}

function completeRequiredCommandArgumentsForPreview(source: string) {
  let preview = source;
  for (let index = 0; index < preview.length; index += 1) {
    if (preview[index] === "%" && !isEscaped(preview, index)) {
      const lineEnd = preview.indexOf("\n", index);
      if (lineEnd < 0) break;
      index = lineEnd;
      continue;
    }
    if (preview[index] !== "\\" || isEscaped(preview, index)) continue;
    const commandEnd = readLatexCommandEnd(preview, index);
    const command = preview.slice(index + 1, commandEnd);
    const requiredArguments = requiredCommandArgumentCount.get(command);
    if (!requiredArguments) {
      index = commandEnd - 1;
      continue;
    }

    let cursor = skipLatexWhitespace(preview, commandEnd);
    if (preview[cursor] === "*") cursor = skipLatexWhitespace(preview, cursor + 1);
    if (command === "sqrt" && preview[cursor] === "[") {
      const optionalEnd = readBalancedGroupEnd(preview, cursor, "[", "]");
      if (optionalEnd === null) {
        preview += "]";
        cursor = preview.length;
      } else {
        cursor = optionalEnd;
      }
    }

    for (let argument = 0; argument < requiredArguments; argument += 1) {
      const argumentEnd = readLatexArgumentEnd(preview, cursor);
      if (argumentEnd !== null) {
        cursor = argumentEnd;
        continue;
      }
      const insertionPoint = skipLatexWhitespace(preview, cursor);
      const missing = requiredArguments - argument;
      const placeholders = "{\\placeholder{}}".repeat(missing);
      preview =
        preview.slice(0, insertionPoint) +
        placeholders +
        preview.slice(insertionPoint);
      cursor = insertionPoint + placeholders.length;
      break;
    }
    index = commandEnd - 1;
  }
  return preview;
}

function completeTrailingScriptForPreview(source: string) {
  const match = source.match(/(^|[^\\])([_^])\s*$/);
  if (!match || match.index === undefined) return source;
  const scriptIndex = match.index + match[1].length;
  return (
    source.slice(0, scriptIndex + 1) +
    "{\\placeholder{}}" +
    source.slice(scriptIndex + 1)
  );
}

function completeLeftRightPairsForPreview(source: string) {
  let preview = source;
  if (/\\(?:left|right)\s*$/.test(preview)) preview += ".";

  let unmatchedLeft = 0;
  const pattern = /\\(left|right)\b/g;
  for (let match = pattern.exec(preview); match; match = pattern.exec(preview)) {
    if (isEscaped(preview, match.index)) continue;
    if (match[1] === "left") unmatchedLeft += 1;
    else if (unmatchedLeft > 0) unmatchedLeft -= 1;
  }
  if (unmatchedLeft > 0) preview += "\\right.".repeat(unmatchedLeft);
  return preview;
}

function collectUnclosedEnvironmentsForPreview(source: string) {
  const stack: DraftPreviewEnvironment[] = [];
  for (let index = 0; index < source.length; index += 1) {
    if (source[index] === "%" && !isEscaped(source, index)) {
      const lineEnd = source.indexOf("\n", index);
      if (lineEnd < 0) break;
      index = lineEnd;
      continue;
    }
    const token = readEnvironmentToken(source, index);
    if (!token) continue;
    if (token.kind === "begin") {
      stack.push({ name: token.name, end: token.end });
    } else if (stack.at(-1)?.name === token.name) {
      stack.pop();
    } else {
      return [];
    }
    index = token.end - 1;
  }
  return stack;
}

function completeUnclosedEnvironmentsForPreview(source: string) {
  const stack = collectUnclosedEnvironmentsForPreview(source);
  if (!stack.length) return source;
  let preview = source + "\\placeholder{}";
  for (let index = stack.length - 1; index >= 0; index -= 1) {
    preview += `\\end{${stack[index].name}}`;
  }
  return preview;
}

function buildFormulaDraftPreview(latex: string): string | null {
  let preview = completeArrayEnvironmentArgumentsForPreview(latex);
  preview = completeUnclosedCurlyGroupsForPreview(preview);
  preview = completeRequiredCommandArgumentsForPreview(preview);
  preview = completeTrailingScriptForPreview(preview);
  preview = completeLeftRightPairsForPreview(preview);
  preview = completeUnclosedEnvironmentsForPreview(preview);
  return validateFormulaDraft(preview, false) === null ? preview : null;
}

function buildFallbackDraftPreviewValues(source: string): string[] | undefined {
  const rawValues = parseByFormat(source, "raw");
  if (!rawValues.length) return undefined;
  const candidates = rawValues.map((value) =>
    validateFormulaDraft(value) === null ? value : buildFormulaDraftPreview(value),
  );
  return candidates.every((value): value is string => value !== null)
    ? candidates
    : undefined;
}

export interface LatexSourceDraftResult {
  valid: boolean;
  values: string[];
  previewValues?: string[];
  modes?: FormulaLineMode[];
  displayStyles?: FormulaDisplayStyle[];
  error?: string;
}

interface UniversalParsedRow {
  value: string;
  mode: FormulaLineMode;
  displayStyle: FormulaDisplayStyle;
}

function parseInlineTextParenLine(line: string): string | null {
  let result = "";
  let cursor = 0;
  while (cursor < line.length) {
    const opening = line.indexOf("\\(", cursor);
    if (opening < 0) {
      const text = line.slice(cursor);
      if (text) result += `\\text{${escapeOutsideTextForMath(text)}}`;
      break;
    }
    const text = line.slice(cursor, opening);
    if (text) result += `\\text{${escapeOutsideTextForMath(text)}}`;
    const closing = line.indexOf("\\)", opening + 2);
    if (closing < 0) return null;
    result += line.slice(opening + 2, closing).trim();
    cursor = closing + 2;
  }
  return result || "";
}

function parseUniversalInlineLine(
  line: string,
  profile: LatexFormatProfile,
): string | null {
  if (profile.inlineTextPolicy === "outside-math") {
    return profile.inlineWrapper === "paren"
      ? parseInlineTextParenLine(line)
      : parseInlineTextDollarLine(line);
  }

  const trimmed = line.trim();
  if (profile.inlineWrapper === "paren") {
    return trimmed.startsWith("\\(") && trimmed.endsWith("\\)")
      ? trimmed.slice(2, -2).trim()
      : null;
  }
  return (
    trimmed.length >= 2 &&
    trimmed.startsWith("$") &&
    !trimmed.startsWith("$$") &&
    trimmed.endsWith("$") &&
    !trimmed.endsWith("$$")
  )
    ? trimmed.slice(1, -1).trim()
    : null;
}

function universalMultilineInternalLatex(
  body: string,
  environment: "align" | "align*" | "gather" | "gather*",
) {
  const isAlign = environment.startsWith("align");
  const rows = splitTopLevelRows(body);
  const encoded = rows.map((row) =>
    isAlign ? encodeTopLevelAlignmentMarkers(row) : stripVisualTexAlignmentMarkers(row),
  );
  const internalEnvironment = isAlign ? "aligned" : "gathered";
  const content = encoded
    .map((row, index) => (index < encoded.length - 1 ? `${row} \\\\` : row))
    .join("\n");
  return wrapEnvironment(internalEnvironment, content);
}

function parseUniversalSourceRows(
  source: string,
  profile: LatexFormatProfile,
): UniversalParsedRow[] | null {
  const physical = source.replace(/\r\n?/g, "\n").split("\n");
  const rows: UniversalParsedRow[] = [];

  const collectUntil = (
    start: number,
    closing: (trimmed: string) => boolean,
  ) => {
    for (let index = start; index < physical.length; index += 1) {
      if (closing(physical[index].trim())) return index;
    }
    return -1;
  };

  for (let index = 0; index < physical.length; index += 1) {
    const raw = physical[index];
    const trimmed = raw.trim();
    if (!trimmed) continue;

    if (
      trimmed.startsWith("$$") &&
      trimmed.endsWith("$$") &&
      trimmed.length > 4
    ) {
      rows.push({
        value: trimmed.slice(2, -2).trim(),
        mode: "display",
        displayStyle: "double-dollar",
      });
      continue;
    }

    if (trimmed === "$$") {
      const end = collectUntil(index + 1, (value) => value === "$$");
      if (end < 0) return null;
      rows.push({
        value: physical.slice(index + 1, end).join("\n").trim(),
        mode: "display",
        displayStyle: "double-dollar",
      });
      index = end;
      continue;
    }

    if (
      trimmed.startsWith("\\[") &&
      trimmed.endsWith("\\]") &&
      trimmed.length > 4
    ) {
      rows.push({
        value: trimmed.slice(2, -2).trim(),
        mode: "display",
        displayStyle: "bracket",
      });
      continue;
    }

    if (trimmed === "\\[") {
      const end = collectUntil(index + 1, (value) => value === "\\]");
      if (end < 0) return null;
      rows.push({
        value: physical.slice(index + 1, end).join("\n").trim(),
        mode: "display",
        displayStyle: "bracket",
      });
      index = end;
      continue;
    }

    const environmentMatch = trimmed.match(
      /^\\begin\{(equation\*?|align\*?|gather\*?)\}/,
    );
    if (environmentMatch) {
      const environment = environmentMatch[1] as
        | "equation"
        | "equation*"
        | "align"
        | "align*"
        | "gather"
        | "gather*";
      const endToken = `\\end{${environment}}`;
      const end = collectUntil(index, (value) => value.endsWith(endToken));
      if (end < 0) return null;
      const block = physical.slice(index, end + 1).join("\n");
      const bodies = extractEnvironmentBodies(block, environment);
      if (bodies.length !== 1) return null;
      if (environment === "equation" || environment === "equation*") {
        rows.push({
          value: bodies[0],
          mode: "display",
          displayStyle: "equation",
        });
      } else {
        rows.push({
          value: universalMultilineInternalLatex(
            bodies[0],
            environment as "align" | "align*" | "gather" | "gather*",
          ),
          mode: "display",
          displayStyle: "default",
        });
      }
      index = end;
      continue;
    }

    const inline = parseUniversalInlineLine(raw, profile);
    if (inline === null) return null;
    rows.push({
      value: inline,
      mode: "inline",
      displayStyle: "default",
    });
  }

  // The panel writes every display row that follows the profile with the profile's own wrapper, so a block written
  // that way follows the profile again ("default"); only a different wrapper is the row's own choice. Otherwise an
  // edit anywhere in the source would pin every display row to the wrapper it happened to be shown with.
  const profileDisplayStyle = resolveFormulaDisplayStyle(undefined, profile);
  // The panel never writes aligned/gathered rows inside a wrapper by itself: there the wrapper is always the user's.
  for (const row of rows) {
    if (
      row.mode === "display" &&
      resolveFormulaDisplayStyle(row.displayStyle, profile) === profileDisplayStyle &&
      !rootInternalMultiline(row.value)
    ) {
      row.displayStyle = "default";
    }
  }

  return rows.length ? rows : null;
}

export function parseUniversalLatexSourceDraft(
  source: string,
  profile: LatexFormatProfile,
): LatexSourceDraftResult {
  const normalized = source.replace(/\r\n?/g, "\n");
  if (!normalized.trim()) {
    return {
      valid: true,
      values: [""],
      modes: ["display"],
      displayStyles: ["default"],
    };
  }

  const rows = parseUniversalSourceRows(normalized, profile);
  if (!rows?.length) {
    return {
      valid: false,
      values: [],
      previewValues: buildFallbackDraftPreviewValues(normalized.trim()),
      error: "incomplete-format-wrapper",
    };
  }

  const values = rows.map((row) => row.value);
  const modes = rows.map((row) => row.mode);
  const displayStyles = rows.map((row) => row.displayStyle);
  let firstError: string | null = null;
  for (const value of values) firstError ??= validateFormulaDraft(value);
  if (!firstError) return { valid: true, values, modes, displayStyles };

  const previewCandidates = values.map((value) =>
    validateFormulaDraft(value) === null ? value : buildFormulaDraftPreview(value),
  );
  const previewValues = previewCandidates.every(
    (value): value is string => value !== null,
  )
    ? previewCandidates
    : undefined;
  return {
    valid: false,
    values,
    previewValues,
    modes,
    displayStyles,
    error: firstError,
  };
}

export function parseLatexSourceDraft(
  source: string,
  format: LatexCodeFormat = DEFAULT_LATEX_CODE_FORMAT,
): LatexSourceDraftResult {
  const normalized = source.replace(/\r\n?/g, "\n");
  if (!normalized.trim()) return { valid: true, values: [""] };
  const mixedRows =
    format === "mixed-inline-display"
      ? parseMixedLatexRows(normalized.trim())
      : null;
  const values =
    mixedRows?.map((row) => row.value) ??
    parseByFormatStrict(normalized.trim(), format);
  if (!values?.length) {
    return {
      valid: false,
      values: [],
      previewValues: buildFallbackDraftPreviewValues(normalized.trim()),
      error: "incomplete-format-wrapper",
    };
  }
  const modes = mixedRows?.map((row) => row.mode);
  let firstError: string | null = null;
  for (const value of values) {
    firstError ??= validateFormulaDraft(value);
  }
  if (firstError) {
    const previewCandidates = values.map((value) =>
      validateFormulaDraft(value) === null ? value : buildFormulaDraftPreview(value),
    );
    const previewValues = previewCandidates.every(
      (value): value is string => value !== null,
    )
      ? previewCandidates
      : undefined;
    return modes
      ? { valid: false, values, previewValues, modes, error: firstError }
      : { valid: false, values, previewValues, error: firstError };
  }
  return modes ? { valid: true, values, modes } : { valid: true, values };
}

export function parseLatexSource(
  source: string,
  preferredFormat: LatexCodeFormat = DEFAULT_LATEX_CODE_FORMAT,
): string[] {
  const normalized = source.replace(/\r\n?/g, "\n").trim();
  if (!normalized) return [""];

  const preferred = parseByFormatStrict(normalized, preferredFormat);
  if (preferred?.length) return preferred;

  const fallbackOrder: LatexCodeFormat[] = [
    "equation-split",
    "equation-star-split",
    "align",
    "align-star",
    "aligned",
    "gather",
    "gather-star",
    "multline",
    "multline-star",
    "equation",
    "equation-star",
    "display-dollar",
    "display-bracket",
    "inline-paren",
    "inline-text-double-dollar",
    "inline-dollar",
    "raw",
  ];

  for (const format of fallbackOrder) {
    if (format === preferredFormat) continue;
    const parsed = parseByFormatStrict(normalized, format);
    if (parsed?.length) return parsed;
  }

  return [normalized];
}

export async function copyLatex(
  latex: string,
  format: LatexCodeFormat = DEFAULT_LATEX_CODE_FORMAT,
) {
  const source = formatLatex(latex, format);
  assertCompleteExportSource(source, format);
  await navigator.clipboard.writeText(source);
}

export async function copyFormulaLines(
  lines: readonly FormulaLine[],
  format: LatexCodeFormat = DEFAULT_LATEX_CODE_FORMAT,
) {
  const source = formatFormulaLines(lines, format);
  assertCompleteExportSource(source, format);
  await navigator.clipboard.writeText(source);
}

function assertCompleteExportSource(source: string, format: LatexCodeFormat) {
  const result = parseLatexSourceDraft(source, format);
  if (!result.valid) {
    throw new Error(`公式源码尚未通过校验：${result.error ?? "invalid-latex"}`);
  }
}

export async function copyFormulaLinesUniversal(
  lines: readonly FormulaLine[],
  profile: LatexFormatProfile,
) {
  await navigator.clipboard.writeText(
    storedLatexToUser(toPortableBoldLatex(formatFormulaLinesUniversal(lines, profile))),
  );
}
