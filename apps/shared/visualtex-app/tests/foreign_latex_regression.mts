// LaTeX that other tools write and MathJax refuses (math/foreignLatexCompatibility.ts, issue #45): combining marks for
// symbols (U+20D0-U+20FF) crashed MathJax with "Cannot read properties of null", \text inside \text failed with
// "\text is only supported in math mode". The export paths now read both as the writer meant.
import assert from "node:assert/strict";
import { latexToMathMl } from "../src/export/runtime.ts";
import { normalizeForeignLatex } from "../src/math/foreignLatexCompatibility.ts";

const rewritten: [string, string][] = [
  // a mark after its base: one item takes \vec, more items the wide arrow
  ["a\u20D7", "\\vec{a}"],
  ["\\alpha\u20D7+b", "\\vec{\\alpha}+b"],
  ["\\mathbf{a}\u20D7", "\\vec{\\mathbf{a}}"],
  ["{AB}\u20D7", "\\overrightarrow{AB}"],
  ["x\u20E1=y\u20D6", "\\overleftrightarrow{x}=\\overleftarrow{y}"],
  ["v\u20D1", "\\overrightharpoon{v}"],
  ["q\u20DB", "\\dddot{q}"],
  // a mark as the top of \overset (zero-width characters around it are dropped), or the bottom of \underset
  ["\\overset{\u20D7}{a}", "\\vec{a}"],
  ["\\overset{\u200B\u20D7}{AB}", "\\overrightarrow{AB}"],
  ["\\stackrel{\u20D7}{F}=m\\overset{\u20D7}{a}", "\\vec{F}=m\\vec{a}"],
  ["\\underset{\u20D7}{ab}", "\\underrightarrow{ab}"],
  // nested text commands that MathJax's text mode does not know become groups; the ones it knows stay
  ["\\text{\\text{X}}", "\\text{{X}}"],
  ["\\text{a \\mbox{b} \\textbf{c}}", "\\text{a {b} \\textbf{c}}"],
  ["\\textbf{\\text{x}}+\\mbox{\\hbox{y}}", "\\textbf{{x}}+\\mbox{{y}}"],
];

const unchanged = [
  "\\frac{a}{b}+\\text{x}",
  // marks in text are drawn as written; math inside text keeps its \text
  "\\text{a\u20D7}",
  "\\text{if $\\text{x}$}+\\text{y}",
  "\\vec{a}\\cdot\\overrightarrow{AB}",
];

for (const [source, expected] of rewritten) {
  assert.equal(normalizeForeignLatex(source), expected, source);
  // and MathJax reads it
  assert.match(latexToMathMl(source, true), /<math/, source);
}
for (const source of unchanged) {
  assert.equal(normalizeForeignLatex(source), source, source);
  assert.match(latexToMathMl(source, true), /<math/, source);
}

// the arrow of a\u20D7 is drawn over the a
assert.match(latexToMathMl("a\u20D7", true).replace(/\s*\n\s*/g, ""), /<mover><mi>a<\/mi><mo[^>]*>&#x2192;<\/mo><\/mover>/);

// a mark with no command for it, or with no base, is named instead of crashing MathJax
for (const source of ["a\u20DD", "\u20D7x", "\\overset{\u20DD}{a}"]) {
  assert.throws(() => latexToMathMl(source, true), /^Error: Unsupported LaTeX: U\+20D[D7]$/, source);
}

console.log(`foreign LaTeX: ${rewritten.length + unchanged.length + 4} checks passed`);
