import {
  EXTENDED_INTEGRAL_MATHML_MACROS,
  EXTENDED_INTEGRAL_SVG_MACROS,
} from "./extendedIntegralCompatibility.ts";
import { VISUALTEX_PACKAGE_COMPATIBILITY_MACROS } from "./packageMacroCompatibility.ts";
import { KERNEL_PARITY_MACROS } from "./kernelParityMacros.generated.ts";

export type VisualTexCompatibilityMacro = string | readonly [replacement: string, argumentCount: number];
export type VisualTexMathJaxMacro = VisualTexCompatibilityMacro;

/**
 * Rendering-only compatibility aliases shared by every VisualTeX export path.
 * The saved LaTeX is intentionally left untouched. In particular, \bm must
 * retain the mathematical bold-italic semantics of amsmath/bm rather than be
 * degraded to upright \mathbf text.
 */
const STANDARD_COMPATIBILITY_MACROS = {
  // Import the shared package-compatibility layer first, then let Windows'
  // broader physics/siunitx aliases below override any overlapping names.
  ...VISUALTEX_PACKAGE_COMPATIBILITY_MACROS,
  bm: ["\\boldsymbol{#1}", 1] as const,
  mathbbm: ["\\mathbb{#1}", 1] as const,
  symup: ["\\mathrm{#1}", 1] as const,
  symit: ["\\mathit{#1}", 1] as const,
  symbf: ["\\mathbf{#1}", 1] as const,
  symbfup: ["\\mathbf{#1}", 1] as const,
  symbfit: ["\\boldsymbol{#1}", 1] as const,
  symbb: ["\\mathbb{#1}", 1] as const,
  symcal: ["\\mathcal{#1}", 1] as const,
  symbfcal: ["\\boldsymbol{\\mathcal{#1}}", 1] as const,
  symscr: ["\\mathscr{#1}", 1] as const,
  symbfscr: ["\\boldsymbol{\\mathscr{#1}}", 1] as const,
  symfrak: ["\\mathfrak{#1}", 1] as const,
  symbffrak: ["\\boldsymbol{\\mathfrak{#1}}", 1] as const,
  symsfup: ["\\mathsf{#1}", 1] as const,
  symsfit: ["\\mathsf{\\mathit{#1}}", 1] as const,
  symbfsfup: ["\\boldsymbol{\\mathsf{#1}}", 1] as const,
  symbfsfit: ["\\boldsymbol{\\mathsf{\\mathit{#1}}}", 1] as const,
  symtt: ["\\mathtt{#1}", 1] as const,
  // VisualTeX: amsmath's capital accents (the kernel's own accents too), which MathJax lacks
  Acute: ["\\acute{#1}", 1] as const,
  Grave: ["\\grave{#1}", 1] as const,
  Dot: ["\\dot{#1}", 1] as const,
  Ddot: ["\\ddot{#1}", 1] as const,
  Tilde: ["\\tilde{#1}", 1] as const,
  Bar: ["\\bar{#1}", 1] as const,
  Breve: ["\\breve{#1}", 1] as const,
  Check: ["\\check{#1}", 1] as const,
  Hat: ["\\hat{#1}", 1] as const,
  Vec: ["\\vec{#1}", 1] as const,
  // VisualTeX: LaTeX's \nobreak and stmaryrd's brackets, which MathJax lacks
  nobreak: "",
  llparenthesis: "\\mathopen{\\unicode{x2987}}",
  rrparenthesis: "\\mathclose{\\unicode{x2988}}",
  llbracket: "\\mathopen{\\unicode{x27E6}}",
  rrbracket: "\\mathclose{\\unicode{x27E7}}",

  // Common physics-package aliases. These are rendering-only expansions; the
  // original commands remain in formula metadata and are restored on reopen.
  ip: ["\\left\\langle #1, #2 \\right\\rangle", 2] as const,
  innerproduct: ["\\left\\langle #1, #2 \\right\\rangle", 2] as const,
  dv: ["\\frac{\\mathrm{d} #1}{\\mathrm{d} #2}", 2] as const,
  pdv: ["\\frac{\\partial #1}{\\partial #2}", 2] as const,
  fdv: ["\\frac{\\delta #1}{\\delta #2}", 2] as const,
  abs: ["\\left|#1\\right|", 1] as const,
  norm: ["\\left\\lVert #1\\right\\rVert", 1] as const,
  eval: ["\\left.#1\\right|", 1] as const,
  comm: ["\\left[#1,#2\\right]", 2] as const,
  acomm: ["\\left\\{#1,#2\\right\\}", 2] as const,
  poissonbracket: ["\\left\\{#1,#2\\right\\}", 2] as const,
  expval: ["\\left\\langle #1 \\right\\rangle", 1] as const,
  mel: ["\\left\\langle #1 \\middle| #2 \\middle| #3 \\right\\rangle", 3] as const,
  dd: ["\\mathrm{d}#1", 1] as const,
  vb: ["\\boldsymbol{#1}", 1] as const,
  va: ["\\vec{#1}", 1] as const,
  vu: ["\\hat{#1}", 1] as const,
  pb: ["\\left\\{#1,#2\\right\\}", 2] as const,
  order: ["\\mathcal{O}\\left(#1\\right)", 1] as const,
  tr: "\\operatorname{tr}",
  Tr: "\\operatorname{Tr}",
  rank: "\\operatorname{rank}",
  Res: "\\operatorname{Res}",
  mqty: ["\\begin{matrix}#1\\end{matrix}", 1] as const,
  pmqty: ["\\begin{pmatrix}#1\\end{pmatrix}", 1] as const,
  bqty: ["\\begin{bmatrix}#1\\end{bmatrix}", 1] as const,
  Bqty: ["\\begin{Bmatrix}#1\\end{Bmatrix}", 1] as const,
  vmqty: ["\\begin{vmatrix}#1\\end{vmatrix}", 1] as const,
  Vmqty: ["\\begin{Vmatrix}#1\\end{Vmatrix}", 1] as const,

  // Practical siunitx compatibility. Unit atoms expand to upright symbols so
  // \SI, \si and \unit can pass through the same MathJax/OMML pipeline.
  SI: ["#1\\,#2", 2] as const,
  si: ["#1", 1] as const,
  unit: ["#1", 1] as const,
  num: ["#1", 1] as const,
  numrange: ["#1\\text{--}#2", 2] as const,
  qtyrange: ["#1\\text{--}#2\\,#3", 3] as const,
  numlist: ["#1", 1] as const,
  ang: ["#1^{\\circ}", 1] as const,
  per: "\\,/\\,",
  squared: "^{2}",
  cubed: "^{3}",
  cubic: "^{3}",
  meter: "\\mathrm{m}",
  metre: "\\mathrm{m}",
  second: "\\mathrm{s}",
  gram: "\\mathrm{g}",
  kilogram: "\\mathrm{kg}",
  ampere: "\\mathrm{A}",
  kelvin: "\\mathrm{K}",
  mole: "\\mathrm{mol}",
  candela: "\\mathrm{cd}",
  hertz: "\\mathrm{Hz}",
  newton: "\\mathrm{N}",
  pascal: "\\mathrm{Pa}",
  joule: "\\mathrm{J}",
  watt: "\\mathrm{W}",
  coulomb: "\\mathrm{C}",
  volt: "\\mathrm{V}",
  farad: "\\mathrm{F}",
  siemens: "\\mathrm{S}",
  weber: "\\mathrm{Wb}",
  tesla: "\\mathrm{T}",
  henry: "\\mathrm{H}",
  lumen: "\\mathrm{lm}",
  lux: "\\mathrm{lx}",
  becquerel: "\\mathrm{Bq}",
  gray: "\\mathrm{Gy}",
  sievert: "\\mathrm{Sv}",
  katal: "\\mathrm{kat}",
  radian: "\\mathrm{rad}",
  steradian: "\\mathrm{sr}",
  minute: "\\mathrm{min}",
  hour: "\\mathrm{h}",
  day: "\\mathrm{d}",
  litre: "\\mathrm{L}",
  liter: "\\mathrm{L}",
  tonne: "\\mathrm{t}",
  electronvolt: "\\mathrm{eV}",
  dalton: "\\mathrm{Da}",
  astronomicalunit: "\\mathrm{au}",
  parsec: "\\mathrm{pc}",
  barn: "\\mathrm{b}",
  knot: "\\mathrm{kn}",
  hectare: "\\mathrm{ha}",
  decibel: "\\mathrm{dB}",
  arcminute: "{}^{\\prime}",
  arcsecond: "{}^{\\prime\\prime}",
  degreeCelsius: "{}^{\\circ}\\mathrm{C}",
  percent: "\\%",
  deci: "\\mathrm{d}",
  deca: "\\mathrm{da}",
  hecto: "\\mathrm{h}",
  kilo: "\\mathrm{k}",
  mega: "\\mathrm{M}",
  giga: "\\mathrm{G}",
  tera: "\\mathrm{T}",
  peta: "\\mathrm{P}",
  exa: "\\mathrm{E}",
  centi: "\\mathrm{c}",
  milli: "\\mathrm{m}",
  nano: "\\mathrm{n}",
  pico: "\\mathrm{p}",
  femto: "\\mathrm{f}",
  atto: "\\mathrm{a}",

  // Editor commands with their own layout that MathJax lacks. Symbols, named
  // functions and macro aliases come from KERNEL_PARITY_MACROS instead.
  overarc: ["\\overparen{#1}", 1] as const,
  wideparen: ["\\overparen{#1}", 1] as const,
  overgroup: ["\\overparen{#1}", 1] as const,
  underarc: ["\\underparen{#1}", 1] as const,
  undergroup: ["\\underparen{#1}", 1] as const,
  widecheck: ["\\check{#1}", 1] as const,
  utilde: ["\\underset{\\sim}{#1}", 1] as const,
  overleftharpoon: ["\\overset{\\leftharpoonup}{#1}", 1] as const,
  overrightharpoon: ["\\overset{\\rightharpoonup}{#1}", 1] as const,
  overlinesegment: ["\\overline{#1}", 1] as const,
  underlinesegment: ["\\underline{#1}", 1] as const,
  Overrightarrow: ["\\overset{\\Rightarrow}{#1}", 1] as const,
  xleftrightarrows: ["\\overset{#1}{\\leftrightarrows}", 1] as const,
  pdiff: ["\\frac{\\partial #1}{\\partial #2}", 2] as const,
  textsc: ["\\text{#1}", 1] as const,
  textsl: ["\\textit{#1}", 1] as const,
  textmd: ["\\text{#1}", 1] as const,
  emph: ["\\textit{#1}", 1] as const,
  bold: ["\\mathbf{#1}", 1] as const,
  enskip: "\\enspace",
  ensuremath: ["#1", 1] as const,
} satisfies Record<string, VisualTexCompatibilityMacro>;

/** The handwritten aliases; scripts/generate_mathjax_kernel_parity.mts adds the rest. */
export const VISUALTEX_HANDWRITTEN_MATHML_MACROS = {
  ...EXTENDED_INTEGRAL_MATHML_MACROS,
  ...STANDARD_COMPATIBILITY_MACROS,
} satisfies Record<string, VisualTexCompatibilityMacro>;

export const VISUALTEX_MATHML_MACROS = {
  ...KERNEL_PARITY_MACROS,
  ...VISUALTEX_HANDWRITTEN_MATHML_MACROS,
} satisfies Record<string, VisualTexCompatibilityMacro>;

export const VISUALTEX_SVG_MACROS = {
  ...KERNEL_PARITY_MACROS,
  ...EXTENDED_INTEGRAL_SVG_MACROS,
  ...STANDARD_COMPATIBILITY_MACROS,
} satisfies Record<string, VisualTexCompatibilityMacro>;

type BalancedArgument = {
  content: string;
  end: number;
};

function skipLatexWhitespace(source: string, index: number) {
  while (index < source.length && /\s/.test(source[index])) index += 1;
  return index;
}
function readBalancedArgument(
  source: string,
  start: number,
  open: string,
  close: string,
): BalancedArgument | null {
  if (source[start] !== open) return null;
  if (open === close) {
    for (let index = start + 1; index < source.length; index += 1) {
      if (source[index] === "\\") {
        index += 1;
        continue;
      }
      if (source[index] === close) {
        return { content: source.slice(start + 1, index), end: index + 1 };
      }
    }
    return null;
  }

  let depth = 0;
  for (let index = start; index < source.length; index += 1) {
    if (source[index] === "\\") {
      index += 1;
      continue;
    }
    if (source[index] === open) depth += 1;
    else if (source[index] === close) {
      depth -= 1;
      if (depth === 0) {
        return { content: source.slice(start + 1, index), end: index + 1 };
      }
    }
  }
  return null;
}

function readPackageMacroArgument(source: string, start: number) {
  const position = skipLatexWhitespace(source, start);
  if (source[position] === "{") {
    return readBalancedArgument(source, position, "{", "}");
  }
  if (source[position] === "\\") {
    const command = source.slice(position).match(/^\\(?:[A-Za-z@]+|.)/);
    return command
      ? { content: command[0], end: position + command[0].length }
      : null;
  }
  return position < source.length
    ? { content: source[position], end: position + 1 }
    : null;
}

function preserveExpandedControlWordBoundary(
  replacement: string,
  followingCharacter: string | undefined,
) {
  if (!followingCharacter || !/[A-Za-z@]/.test(followingCharacter)) return replacement;
  // TeX control words consume following ASCII letters. Compatibility macro
  // expansion is a lexical substitution, so an expansion ending in e.g. \\quad
  // must not turn the next source variable `y` into the unrelated command
  // `\\quady`. An empty group is a zero-width, semantics-preserving boundary.
  return /\\[A-Za-z@]+$/.test(replacement)
    ? `${replacement}{}`
    : replacement;
}

function expandFixedCompatibilityMacros(source: string) {
  let current = source;
  for (let pass = 0; pass < 12; pass += 1) {
    let output = "";
    let cursor = 0;
    let changed = false;
    while (cursor < current.length) {
      const slash = current.indexOf("\\", cursor);
      if (slash < 0) {
        output += current.slice(cursor);
        break;
      }
      output += current.slice(cursor, slash);
      const match = current.slice(slash).match(/^\\([A-Za-z@]+)/);
      if (!match) {
        output += current[slash];
        cursor = slash + 1;
        continue;
      }
      const command = match[1];
      const definition = STANDARD_COMPATIBILITY_MACROS[command as keyof typeof STANDARD_COMPATIBILITY_MACROS];
      const commandEnd = slash + match[0].length;
      if (definition === undefined) {
        output += match[0];
        cursor = commandEnd;
        continue;
      }
      if (typeof definition === "string") {
        output += preserveExpandedControlWordBoundary(
          definition,
          current[commandEnd],
        );
        cursor = commandEnd;
        changed = true;
        continue;
      }
      const [replacement, argumentCount] = definition;
      const argumentsFound: string[] = [];
      let position = commandEnd;
      if (command === "mqty") {
        const matrixQuantityStart = skipLatexWhitespace(current, commandEnd);
        if (current[matrixQuantityStart] === "("
            || current[matrixQuantityStart] === "["
            || current[matrixQuantityStart] === "|") {
          // A complete delimiter form is consumed by normalizeMatrixQuantityCommands().
          // If one remains here it is incomplete; do not misread the opening
          // delimiter as the fixed macro's single argument and strand matrix '&'
          // tokens outside an environment.
          output += match[0];
          cursor = commandEnd;
          continue;
        }
      }
      let complete = true;
      for (let argument = 0; argument < argumentCount; argument += 1) {
        const value = readPackageMacroArgument(current, position);
        if (!value) {
          complete = false;
          break;
        }
        argumentsFound.push(value.content);
        position = value.end;
      }
      if (!complete) {
        output += match[0];
        cursor = commandEnd;
        continue;
      }
      const expanded = replacement.replace(/#([1-9])/g, (_token, rawIndex: string) => {
        const index = Number(rawIndex) - 1;
        return argumentsFound[index] ?? "";
      });
      output += preserveExpandedControlWordBoundary(
        expanded,
        current[position],
      );
      cursor = position;
      changed = true;
    }
    if (!changed || output === current) return output;
    current = output;
  }
  return current;
}

export function normalizeFlexiblePackageLatexCommands(
  source: string,
  excludedCommands: ReadonlySet<string> = new Set(),
) {
  if (excludedCommands.has("braket")) return source;
  const commandPattern = /\\braket(?![A-Za-z@])/g;
  let output = "";
  let cursor = 0;
  while (cursor < source.length) {
    commandPattern.lastIndex = cursor;
    const match = commandPattern.exec(source);
    if (!match) {
      output += source.slice(cursor);
      break;
    }
    output += source.slice(cursor, match.index);
    const first = readPackageMacroArgument(source, commandPattern.lastIndex);
    if (!first) {
      output += match[0];
      cursor = commandPattern.lastIndex;
      continue;
    }

    const secondStart = skipLatexWhitespace(source, first.end);
    const second = source[secondStart] === "{"
      ? readBalancedArgument(source, secondStart, "{", "}")
      : null;
    if (second) {
      const bra = normalizeFlexiblePackageLatexCommands(first.content);
      const ket = normalizeFlexiblePackageLatexCommands(second.content);
      output += `\\left\\langle ${bra}\\middle\\vert ${ket}\\right\\rangle${/^[A-Za-z]/.test(source[second.end] ?? "") ? " " : ""}`;
      cursor = second.end;
      continue;
    }

    // braket.sty's one argument with | separators of its own (physics'
    // second argument is only a brace group, never the next token): the
    // separators stay as written. Without one, physics' \\braket{a} = <a|a>.
    const content = normalizeFlexiblePackageLatexCommands(first.content);
    output += hasTopLevelBar(first.content)
      ? `\\mathinner{\\langle{${content}}\\rangle}`
      : `\\left\\langle ${content}\\middle\\vert ${content}\\right\\rangle${/^[A-Za-z]/.test(source[first.end] ?? "") ? " " : ""}`;
    cursor = first.end;
  }
  return output;
}

/** Whether braket.sty's argument has a | of its own (not inside braces). */
function hasTopLevelBar(text: string) {
  let depth = 0;
  for (let index = 0; index < text.length; index += 1) {
    if (text[index] === "\\") {
      index += 1;
      continue;
    }
    if (text[index] === "{") depth += 1;
    else if (text[index] === "}") depth -= 1;
    else if (text[index] === "|" && depth === 0) return true;
  }
  return false;
}

function readDoubleBarArgument(source: string, start: number): BalancedArgument | null {
  if (source.slice(start, start + 2) !== "||") return null;
  for (let index = start + 2; index + 1 < source.length; index += 1) {
    if (source[index] === "\\") {
      index += 1;
      continue;
    }
    if (source.slice(index, index + 2) === "||") {
      return { content: source.slice(start + 2, index), end: index + 2 };
    }
  }
  return null;
}

function normalizeMatrixQuantityCommands(source: string) {
  const commandPattern = /\\(mqty|pmqty|bqty|Bqty|vmqty|Vmqty)(?![A-Za-z@])/g;
  const environments: Record<string, string> = {
    mqty: "matrix",
    pmqty: "pmatrix",
    bqty: "bmatrix",
    Bqty: "Bmatrix",
    vmqty: "vmatrix",
    Vmqty: "Vmatrix",
  };
  let output = "";
  let cursor = 0;
  while (cursor < source.length) {
    commandPattern.lastIndex = cursor;
    const match = commandPattern.exec(source);
    if (!match) {
      output += source.slice(cursor);
      break;
    }
    output += source.slice(cursor, match.index);
    let position = skipLatexWhitespace(source, commandPattern.lastIndex);
    if (source[position] === "*") {
      position = skipLatexWhitespace(source, position + 1);
    }
    let environment = environments[match[1]];
    let body: BalancedArgument | null = null;
    if (source[position] === "{") {
      body = readBalancedArgument(source, position, "{", "}");
    } else if (match[1] === "mqty" && source[position] === "(") {
      environment = "pmatrix";
      body = readBalancedArgument(source, position, "(", ")");
    } else if (match[1] === "mqty" && source[position] === "[") {
      environment = "bmatrix";
      body = readBalancedArgument(source, position, "[", "]");
    } else if (match[1] === "mqty" && source.slice(position, position + 2) === "||") {
      environment = "Vmatrix";
      body = readDoubleBarArgument(source, position);
    } else if (match[1] === "mqty" && source[position] === "|") {
      environment = "vmatrix";
      body = readBalancedArgument(source, position, "|", "|");
    }
    if (!body) {
      output += match[0];
      cursor = commandPattern.lastIndex;
      continue;
    }
    output += `\\begin{${environment}}${body.content}\\end{${environment}}`;
    cursor = body.end;
  }
  return output;
}

function normalizeDerivativeCommands(source: string) {
  const commandPattern = /\\(dv|pdv|fdv)(?![A-Za-z@])/g;
  let output = "";
  let cursor = 0;
  while (cursor < source.length) {
    commandPattern.lastIndex = cursor;
    const match = commandPattern.exec(source);
    if (!match) {
      output += source.slice(cursor);
      break;
    }
    output += source.slice(cursor, match.index);
    let position = commandPattern.lastIndex;
    if (source[position] === "*") position += 1;
    position = skipLatexWhitespace(source, position);
    let order = "";
    if (source[position] === "[") {
      const orderGroup = readBalancedArgument(source, position, "[", "]");
      if (!orderGroup) {
        output += match[0];
        cursor = commandPattern.lastIndex;
        continue;
      }
      order = orderGroup.content.trim();
      position = orderGroup.end;
    }

    const first = readPackageMacroArgument(source, position);
    if (!first) {
      output += match[0];
      cursor = commandPattern.lastIndex;
      continue;
    }
    const second = readPackageMacroArgument(source, first.end);
    const differential = match[1] === "dv"
      ? "\\mathrm{d}"
      : match[1] === "pdv"
        ? "\\partial"
        : "\\delta";
    const numerator = second ? first.content : "";
    const variable = second?.content ?? first.content;
    const power = order ? `^{${order}}` : "";
    output += `\\frac{${differential}${power}${numerator ? ` ${numerator}` : ""}}{${differential} ${variable}${power}}`;
    cursor = second?.end ?? first.end;
  }
  return output;
}

function stripSiunitxOptions(source: string) {
  return source.replace(
    /\\(SI|si|unit|num|numrange|qtyrange|numlist|ang)\s*\[[^\]]*\]/g,
    "\\$1",
  );
}

function normalizeQtyCommands(source: string) {
  let output = "";
  let cursor = 0;
  while (cursor < source.length) {
    const command = source.indexOf("\\qty", cursor);
    if (command < 0) {
      output += source.slice(cursor);
      break;
    }
    output += source.slice(cursor, command);
    const commandEnd = command + "\\qty".length;
    if (/[A-Za-z@]/.test(source[commandEnd] ?? "")) {
      output += "\\qty";
      cursor = commandEnd;
      continue;
    }

    let argumentStart = skipLatexWhitespace(source, commandEnd);
    if (source[argumentStart] === "*") {
      argumentStart = skipLatexWhitespace(source, argumentStart + 1);
    }
    const delimiter = source[argumentStart];
    if (delimiter === "{") {
      const first = readBalancedArgument(source, argumentStart, "{", "}");
      if (!first) {
        output += "\\qty";
        cursor = commandEnd;
        continue;
      }
      const secondStart = skipLatexWhitespace(source, first.end);
      const second = source[secondStart] === "{"
        ? readBalancedArgument(source, secondStart, "{", "}")
        : null;
      if (second) {
        // siunitx v3: \qty{number}{unit}
        output += `\\SI{${first.content}}{${second.content}}`;
        cursor = second.end;
      } else {
        // physics: \qty{expression}
        output += `\\left\\{${first.content}\\right\\}`;
        cursor = first.end;
      }
      continue;
    }

    if (delimiter === "[") {
      const options = readBalancedArgument(source, argumentStart, "[", "]");
      const firstStart = options ? skipLatexWhitespace(source, options.end) : argumentStart;
      const first = options && source[firstStart] === "{"
        ? readBalancedArgument(source, firstStart, "{", "}")
        : null;
      const secondStart = first ? skipLatexWhitespace(source, first.end) : firstStart;
      const second = first && source[secondStart] === "{"
        ? readBalancedArgument(source, secondStart, "{", "}")
        : null;
      if (first && second) {
        // siunitx v3 with options: \qty[...]{number}{unit}
        output += `\\SI{${first.content}}{${second.content}}`;
        cursor = second.end;
        continue;
      }
    }

    const pair = delimiter === "(" ? ["(", ")"] as const
      : delimiter === "[" ? ["[", "]"] as const
        : delimiter === "|" ? ["|", "|"] as const
          : null;
    if (!pair) {
      output += "\\qty";
      cursor = commandEnd;
      continue;
    }
    const argument = readBalancedArgument(source, argumentStart, pair[0], pair[1]);
    if (!argument) {
      output += "\\qty";
      cursor = commandEnd;
      continue;
    }
    const left = pair[0] === "|" ? "\\left|" : `\\left${pair[0]}`;
    const right = pair[1] === "|" ? "\\right|" : `\\right${pair[1]}`;
    output += `${left}${argument.content}${right}`;
    cursor = argument.end;
  }
  return output;
}

function normalizeSiunitxConflictingUnitCommands(source: string) {
  const rewriteUnit = (unit: string) => unit
    // Never register these names as global MathJax macros: \\bar is a native
    // accent and \\square is a native relation symbol.  They only have unit
    // semantics while they are inside a siunitx unit argument.
    .replace(/\\bar(?![A-Za-z@])/g, "\\mathrm{bar}")
    .replace(/\\square(?![A-Za-z@])/g, "^{2}");

  const commandPattern = /\\(SI|si|unit)(?![A-Za-z@])/g;
  let output = "";
  let cursor = 0;
  while (cursor < source.length) {
    commandPattern.lastIndex = cursor;
    const match = commandPattern.exec(source);
    if (!match) {
      output += source.slice(cursor);
      break;
    }
    output += source.slice(cursor, match.index);
    const command = match[1];
    let position = skipLatexWhitespace(source, commandPattern.lastIndex);
    const first = source[position] === "{"
      ? readBalancedArgument(source, position, "{", "}")
      : null;
    if (!first) {
      output += match[0];
      cursor = commandPattern.lastIndex;
      continue;
    }

    if (command === "SI") {
      position = skipLatexWhitespace(source, first.end);
      const second = source[position] === "{"
        ? readBalancedArgument(source, position, "{", "}")
        : null;
      if (!second) {
        output += source.slice(match.index, first.end);
        cursor = first.end;
        continue;
      }
      output += `${match[0]}{${first.content}}{${rewriteUnit(second.content)}}`;
      cursor = second.end;
      continue;
    }

    output += `${match[0]}{${rewriteUnit(first.content)}}`;
    cursor = first.end;
  }
  return output;
}

// MathJax has no extensible form of the semantic brackets ⟦ ⟧ that the editor
// accepts after \left, \right and \big...: keep them, unscaled, and keep each
// \left/\right paired with an empty delimiter.
function normalizeUnscalableDelimiters(source: string) {
  return source
    .replace(/\\left\s*\\(llbracket|rrbracket)(?![A-Za-z])/g, (_m, name: string) =>
      `\\left.\\math${name === "llbracket" ? "open" : "close"}{${name === "llbracket" ? "⟦" : "⟧"}}`)
    .replace(/\\right\s*\\(llbracket|rrbracket)(?![A-Za-z])/g, (_m, name: string) =>
      `\\math${name === "llbracket" ? "open" : "close"}{${name === "llbracket" ? "⟦" : "⟧"}}\\right.`)
    .replace(/\\[Bb]igg?[lrm]?\s*\\(llbracket|rrbracket)(?![A-Za-z])/g, (_m, name: string) =>
      `\\math${name === "llbracket" ? "open" : "close"}{${name === "llbracket" ? "⟦" : "⟧"}}`);
}

/** Normalize supported package syntax into standard LaTeX primitives. */
export function normalizePackageLatexCommands(source: string) {
  return expandFixedCompatibilityMacros(
    normalizeDerivativeCommands(
      normalizeMatrixQuantityCommands(
        normalizeSiunitxConflictingUnitCommands(
          normalizeQtyCommands(
            normalizeFlexiblePackageLatexCommands(
              normalizeUnscalableDelimiters(stripSiunitxOptions(source)),
            ),
          ),
        ),
      ),
    ),
  );
}

const unresolvedCommand = /\\[A-Za-z@]+/;
const structuralPlaceholder = /\\placeholder\s*\{\s*\}/;
const trailingCommand = /\\[A-Za-z@]+$/;
const environmentToken = /\\(begin|end)\s*\{([^{}]+)\}/g;

function stripXmlMarkup(value: string) {
  return value.replace(/<[^>]*>/g, "").replace(/&#x5c;|&#92;|&bsol;/gi, "\\");
}

function hasUnbalancedLatexGroups(source: string) {
  let depth = 0;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (character === "%") {
      while (index + 1 < source.length && source[index + 1] !== "\n") index += 1;
      continue;
    }
    if (character === "\\") {
      if (source[index + 1] === "{" || source[index + 1] === "}") index += 1;
      continue;
    }
    if (character === "{") depth += 1;
    else if (character === "}") depth -= 1;
    if (depth < 0) return true;
  }
  return depth !== 0;
}

function hasUnclosedLatexEnvironment(source: string) {
  environmentToken.lastIndex = 0;
  const stack: string[] = [];
  let match: RegExpExecArray | null;
  while ((match = environmentToken.exec(source))) {
    const [, kind, name] = match;
    if (kind === "begin") stack.push(name);
    else if (stack.pop() !== name) return true;
  }
  return stack.length > 0;
}

/**
 * Office drafts are saved on every keystroke. Structural placeholders and the
 * tail of a command/environment are valid editing states, not user-facing
 * export failures. Explicit Insert/Update still uses strict VisualTeX core validation.
 */
export function isIncompleteLatexDraft(source: string, error?: unknown) {
  const normalized = source.replace(/\r\n?/g, "\n").trim();
  if (!normalized) return false;
  if (structuralPlaceholder.test(normalized)) return true;
  if (hasUnbalancedLatexGroups(normalized)) return true;
  if (hasUnclosedLatexEnvironment(normalized)) return true;
  if (
    (normalized.match(/\\left\b/g)?.length ?? 0) !==
    (normalized.match(/\\right\b/g)?.length ?? 0)
  ) {
    return true;
  }

  if (error !== undefined) {
    const trailing = normalized.match(trailingCommand)?.[0];
    const message = error instanceof Error ? error.message : String(error ?? "");
    if (
      trailing &&
      /unresolved|unknown|undefined|did not resolve|missing argument/i.test(message) &&
      message.includes(trailing)
    ) {
      return true;
    }
  }
  return false;
}

/** Lets the main window say "empty box" in the user's language. */
export class UnfilledPlaceholderError extends Error {
  constructor() {
    super(
      "The formula still contains empty VisualTeX placeholders. Fill or remove them before inserting.",
    );
    this.name = "UnfilledPlaceholderError";
  }
}

export function assertNoUnfilledStructuralPlaceholders(source: string) {
  if (structuralPlaceholder.test(source)) {
    throw new UnfilledPlaceholderError();
  }
}

export function formulaExportErrorMessage(cause: unknown, isEn: boolean) {
  if (cause instanceof UnfilledPlaceholderError) {
    return isEn
      ? "The formula still has empty boxes. Fill or delete them first."
      : "公式里还有空白占位框，请先填写或删除。";
  }
  return cause instanceof Error ? cause.message : String(cause);
}

/** Parser errors are structural; literal text and color are not error signals. */
export function assertResolvedPresentationMathMl(mathMl: string) {
  // runtime.ts disables noerrors/noundefined for both export producers. This
  // guard covers serialized error nodes without reinterpreting mtext as TeX.
  const error = mathMl.match(/<(?:[A-Za-z_][\w.-]*:)?merror(?=[\s/>])[^>]*>([\s\S]*?)<\/(?:[A-Za-z_][\w.-]*:)?merror>/i);
  if (error || /<(?:[A-Za-z_][\w.-]*:)?merror(?=[\s/>])/i.test(mathMl)) {
    // say what MathJax could not parse (its error node holds the TeX message)
    const text = stripXmlMarkup(error?.[1] ?? "")
      .replace(/&lt;/gi, "<")
      .replace(/&gt;/gi, ">")
      .replace(/&amp;/gi, "&")
      .replace(/\s+/g, " ")
      .trim();
    throw new Error(
      text
        ? `MathJax produced an error node: ${text}`
        : "MathJax produced an error node instead of semantic MathML.",
    );
  }
}

/** The document-import preview uses SVG directly, so guard that branch too. */
export function assertResolvedMathJaxSvg(svg: string) {
  if (/data-mml-node=["']merror["']/i.test(svg)) {
    const text = stripXmlMarkup(svg)
      .replace(/&lt;/gi, "<")
      .replace(/&gt;/gi, ">")
      .replace(/&amp;/gi, "&");
    const command = text.match(unresolvedCommand)?.[0];
    throw new Error(
      command
        ? `MathJax did not resolve LaTeX command ${command}.`
        : "MathJax left an unresolved LaTeX command in the rendered formula.",
    );
  }
}
