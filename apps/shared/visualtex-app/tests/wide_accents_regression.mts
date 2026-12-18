// The accents over and under a formula that no TeX font of the profile has (issue #54: \overarc{AB} showed a bare AB in
// the toolbar and in the formula): the layout engine draws each of them, with its mark above or below the formula.
//
// \wideparen (and \overparen, \overarc) is yhmath's math accent: its box is the one pdflatex makes with
// \usepackage[minimal]{yhmath} (\setbox0\hbox{$\wideparen{AB}$}: width, height + depth). The others are built from
// TeX constructions (see tex-layout latex-adapter.ts): their box must be taller than the bare formula's, else the
// engine drew the formula alone.
import assert from "node:assert/strict";
import { convertLatexToMarkup } from "mathlive";

/** The formula's box in pt: width and total height (height + depth) of the markup's outer span. */
function box(latex: string): { width: number; total: number } {
  const markup = convertLatexToMarkup(latex);
  const size = /width:([\d.]+)em;height:([\d.]+)em/.exec(markup);
  assert.ok(size, `${latex}: no box in the markup`);
  return { width: Number(size[1]) * 10, total: Number(size[2]) * 10 };
}

const close = (actual: number, expected: number, label: string) =>
  assert.ok(Math.abs(actual - expected) < 0.002, `${label}: ${actual.toFixed(4)}pt, LaTeX ${expected}pt`);

// pdflatex, yhmath v1.6
const LATEX_WIDEPAREN: [string, number, number][] = [
  ["AB", 15.58682, 10.34444],
  ["ABCDEF", 47.78403, 11.6111],
  ["x", 5.71527, 7.5],
];
for (const command of ["\\wideparen", "\\overparen", "\\overarc"]) {
  for (const [body, width, total] of LATEX_WIDEPAREN) {
    const b = box(`${command}{${body}}`);
    close(b.width, width, `${command}{${body}} width`);
    close(b.total, total, `${command}{${body}} height`);
  }
}
// in a subscript: the script-size arc (4.30554pt + 3.9075pt)
close(box("x_{\\wideparen{AB}}").total, 8.21304, "x_{\\wideparen{AB}} height");

const bare = box("AB");
const MARKED = [
  "\\overarc", "\\overparen", "\\wideparen", "\\overgroup", "\\overleftharpoon", "\\overrightharpoon",
  "\\Overrightarrow", "\\overlinesegment", "\\widecheck",
  "\\underarc", "\\underparen", "\\undergroup", "\\underlinesegment", "\\utilde",
];
for (const command of MARKED) {
  const b = box(`${command}{AB}`);
  assert.ok(b.total > bare.total + 1, `${command}{AB} is drawn as AB alone (${b.total.toFixed(3)}pt high, AB ${bare.total.toFixed(3)}pt)`);
}
// the arcs under a formula are the arcs over it turned over: as wide
assert.equal(box("\\underarc{AB}").width, box("\\underparen{AB}").width);

console.log(`wide accents: ${MARKED.length} commands drawn, \\wideparen as yhmath sets it`);
