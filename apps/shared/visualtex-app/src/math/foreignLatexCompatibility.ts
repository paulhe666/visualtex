// LaTeX written by other tools that MathJax refuses although it reads as the
// writer meant, rewritten for the MathJax export paths (MathML, SVG, Word OMML).
// The saved LaTeX is left untouched.
//
// - A combining mark for symbols (U+20D0-U+20FF, e.g. the vector arrow U+20D7)
//   after its base (a + U+20D7) or as the top of \overset (\overset{U+20D7}{a}),
//   as converters of Word equations write accents: MathJax 3 throws on these
//   characters in math ("Cannot read properties of null"), so they become the
//   accent commands. Marks inside text (\text{...}) are drawn as written.
// - \text, \mbox or \hbox inside text (\text{\text{X}}): TeX allows it, the
//   MathJax text mode does not ("\text is only supported in math mode"), so the
//   inner one becomes a plain group.

const TEXT_COMMANDS = new Set([
  "text", "textnormal", "textup", "textrm", "textit", "textbf", "textsf", "texttt", "textmd", "textsl", "textsc",
  "emph", "mbox", "hbox",
]);
/** Text commands that MathJax's text mode does not know: a plain group there. */
const MATH_ONLY_TEXT_COMMANDS = new Set(["text", "mbox", "hbox"]);
const TEXT_COMMAND = /\\(?:text(?:normal|up|rm|it|bf|sf|tt|md|sl|sc)?|emph|mbox|hbox)(?![A-Za-z@])/g;

const MARK = /[\u20D0-\u20FF]/;
const INVISIBLE = /[\s\u200B-\u200D\u2060\uFEFF]/;

/** The command drawing a combining mark over (or under) its base; wide = a base of more than one item. */
function overCommand(mark: string, wide: boolean): string | undefined {
  switch (mark) {
    case "\u20D0": return "\\overleftharpoon";
    case "\u20D1": return "\\overrightharpoon";
    case "\u20D6": return "\\overleftarrow";
    case "\u20D7": return wide ? "\\overrightarrow" : "\\vec";
    case "\u20DB": return "\\dddot";
    case "\u20DC": return "\\ddddot";
    case "\u20E1": return "\\overleftrightarrow";
    case "\u20EE": return "\\underleftarrow";
    case "\u20EF": return "\\underrightarrow";
  }
  return undefined;
}

/** The command drawing a mark as the bottom of \underset. */
function underCommand(mark: string): string | undefined {
  switch (mark) {
    case "\u20D6": case "\u20EE": return "\\underleftarrow";
    case "\u20D7": case "\u20EF": return "\\underrightarrow";
    case "\u20E1": return "\\underleftrightarrow";
  }
  return undefined;
}

function unsupportedMark(mark: string): Error {
  return new Error(`Unsupported LaTeX: U+${mark.codePointAt(0)!.toString(16).toUpperCase()}`);
}

/** The end (exclusive) of the brace group opened at `start`, or -1. */
function groupEnd(source: string, start: number): number {
  let depth = 0;
  for (let i = start; i < source.length; i++) {
    const ch = source[i];
    if (ch === "\\") {
      i++;
      continue;
    }
    if (ch === "{") depth++;
    else if (ch === "}" && --depth === 0) return i + 1;
  }
  return -1;
}

function skipSpaces(source: string, i: number): number {
  while (i < source.length && /\s/.test(source[i])) i++;
  return i;
}

/** The argument at `i` (a group, a command or one character): its text and end, or null. */
function readArgument(source: string, i: number): { text: string; end: number } | null {
  i = skipSpaces(source, i);
  if (i >= source.length || source[i] === "}") return null;
  if (source[i] === "{") {
    const end = groupEnd(source, i);
    return end < 0 ? null : { text: source.slice(i + 1, end - 1), end };
  }
  const command = /^\\(?:[A-Za-z@]+|.)/.exec(source.slice(i));
  if (command) return { text: command[0], end: i + command[0].length };
  const ch = String.fromCodePoint(source.codePointAt(i)!);
  return { text: ch, end: i + ch.length };
}

/** Whether a base is one item (a character, a command, or a command on one character), for the narrow \vec. */
function isSingleItem(base: string): boolean {
  return /^(?:\\[A-Za-z@]+\s*\{.\}|\\(?:[A-Za-z@]+|.)|.)$/u.test(base.trim());
}

/** The base a mark sits on: the last item of the converted text (a group with the command it belongs to), split off. */
function splitBase(out: string): { before: string; base: string } | null {
  let end = out.length;
  while (end > 0 && INVISIBLE.test(out[end - 1])) end--;
  if (end === 0) return null;
  const last = out[end - 1];
  if (last === "}" && out[end - 2] !== "\\") {
    let depth = 0;
    for (let i = end - 1; i >= 0; i--) {
      if (out[i] === "}" && out[i - 1] !== "\\") depth++;
      else if (out[i] === "{" && out[i - 1] !== "\\" && --depth === 0) {
        const command = /\\[A-Za-z@]+\s*$/.exec(out.slice(0, i));
        if (command) return { before: out.slice(0, command.index), base: out.slice(command.index, end) };
        return { before: out.slice(0, i), base: out.slice(i + 1, end - 1) };
      }
    }
    return null;
  }
  const command = /\\[A-Za-z@]+$/.exec(out.slice(0, end));
  if (command) return { before: out.slice(0, command.index), base: command[0] };
  if (/[{^_&\\]/.test(last)) return null;
  const start = end >= 2 && /[\uDC00-\uDFFF]/.test(last) ? end - 2 : end - 1;
  return { before: out.slice(0, start), base: out.slice(start, end) };
}

/** The single mark of an \overset/\underset top that holds nothing else, or undefined. */
function loneMark(group: string): string | undefined {
  const visible = Array.from(group).filter((ch) => !INVISIBLE.test(ch));
  return visible.length === 1 && MARK.test(visible[0]) ? visible[0] : undefined;
}

/** The text command at `i` with its argument group: name, argument and end, or null. */
function readTextCommand(source: string, i: number): { name: string; argument: string; end: number } | null {
  const command = /^\\([A-Za-z@]+)/.exec(source.slice(i));
  if (!command || !TEXT_COMMANDS.has(command[1])) return null;
  const open = skipSpaces(source, i + command[0].length);
  const end = source[open] === "{" ? groupEnd(source, open) : -1;
  return end < 0 ? null : { name: command[1], argument: source.slice(open + 1, end - 1), end };
}

/** One escape at `i`: a control word or a backslash with the character after it. */
function escapeAt(source: string, i: number): string {
  return /^\\(?:[A-Za-z@]+|.)?/su.exec(source.slice(i))![0];
}

function rewriteText(source: string): string {
  let out = "";
  for (let i = 0; i < source.length; ) {
    const ch = source[i];
    if (ch === "$") {
      const close = source.indexOf("$", i + 1);
      if (close > i) {
        out += `$${rewriteMath(source.slice(i + 1, close))}$`;
        i = close + 1;
        continue;
      }
    }
    if (ch === "\\") {
      const text = readTextCommand(source, i);
      if (text) {
        const inner = rewriteText(text.argument);
        out += MATH_ONLY_TEXT_COMMANDS.has(text.name) ? `{${inner}}` : `\\${text.name}{${inner}}`;
        i = text.end;
        continue;
      }
      const escape = escapeAt(source, i);
      out += escape;
      i += escape.length;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

function rewriteMath(source: string): string {
  let out = "";
  for (let i = 0; i < source.length; ) {
    const ch = source[i];
    if (ch === "\\") {
      const text = readTextCommand(source, i);
      if (text) {
        out += `\\${text.name}{${rewriteText(text.argument)}}`;
        i = text.end;
        continue;
      }
      const escape = escapeAt(source, i);
      if (/^\\(?:overset|stackrel|underset)$/.test(escape)) {
        const top = readArgument(source, i + escape.length);
        const mark = top ? loneMark(top.text) : undefined;
        const body = mark && top ? readArgument(source, top.end) : null;
        if (mark && body) {
          const accent = escape === "\\underset" ? underCommand(mark) : overCommand(mark, !isSingleItem(body.text));
          if (!accent) throw unsupportedMark(mark);
          out += `${accent}{${rewriteMath(body.text)}}`;
          i = body.end;
          continue;
        }
      }
      out += escape;
      i += escape.length;
      continue;
    }
    if (MARK.test(ch)) {
      const split = splitBase(out);
      const accent = split ? overCommand(ch, !isSingleItem(split.base)) : undefined;
      if (!split || !accent) throw unsupportedMark(ch);
      out = `${split.before}${accent}{${split.base}}`;
      i++;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

/** The formula with the foreign LaTeX above in the forms MathJax reads. */
export function normalizeForeignLatex(source: string): string {
  // most formulas have neither: leave them as they are
  if (!MARK.test(source) && (source.match(TEXT_COMMAND)?.length ?? 0) < 2) return source;
  return rewriteMath(source);
}
