// Commands the layout engine drew as their argument alone, as their name in text, or not at all (found with issue #54's
// accents): each is now set as the LaTeX package that defines it sets it (see tex-layout latex-adapter.ts).
//
// - \textsc, \textsl and the other Computer Modern text fonts of LaTeX's OT1 shapes (cmcsc10, cmsl10, cmbxti10, ...)
//   threw "missing font metrics": the formula showed an error box;
// - \mathchoice (TeX's choice node), \stackbin (stackrel.sty), \emph (its argument was dropped by the kernel);
// - mhchem's paired arrows \xtofrom / \xleftrightarrows, \xRightleftharpoons, \xLeftrightharpoons (2em at least);
// - \raisebox, \raise, \lower (their shift);
// - \enclose{actuarial} (\angl, actuarialangle.sty), \enclose{phasorangle} (\phase, steinmetz.sty), \enclose{circle}
//   (MathJax's ellipse).
import assert from "node:assert/strict";
import { convertLatexToMarkup } from "mathlive";

/** The formula's box in pt: width and total height (height + depth). */
function box(latex: string): { width: number; total: number; markup: string } {
  const markup = convertLatexToMarkup(latex);
  const size = /width:([\d.]+)em;height:([\d.]+)em/.exec(markup);
  assert.ok(size, `${latex}: no box in the markup`);
  return { width: Number(size[1]) * 10, total: Number(size[2]) * 10, markup };
}

// the text fonts: drawn in their own faces
const FACES: [string, string][] = [
  ["\\textsc{Ab}", "VTX Roman Caps 10"],
  ["\\textsl{ab}", "VTX Roman Slanted 10"],
  ["x_{\\textsl{ab}}", "VTX Roman Slanted 8"],
  ["\\textbf{\\textit{ab}}", "VTX Roman Bold Italic 10"],
  ["\\textbf{\\textsl{ab}}", "VTX Roman Bold Slanted 10"],
  ["\\textsf{\\textbf{ab}}", "VTX Sans Bold 10"],
  ["\\textsf{\\textit{ab}}", "VTX Sans Italic 10"],
  ["\\texttt{\\textit{ab}}", "VTX Typewriter Italic 10"],
  ["\\texttt{\\textsc{ab}}", "VTX Typewriter Caps 10"],
  ["\\texttt{\\textsl{ab}}", "VTX Typewriter Slanted 10"],
];
for (const [latex, family] of FACES) assert.ok(box(latex).markup.includes(family), `${latex}: not set in ${family}`);

// \mathchoice keeps the list for its style
assert.equal(box("\\mathchoice{D}{T}{S}{SS}").width, box("D").width, "\\mathchoice in display style: D");
assert.equal(box("x_{\\mathchoice{D}{T}{S}{SS}}").width, box("x_{S}").width, "\\mathchoice in a subscript: S");
// \stackbin stacks; \emph keeps its argument
assert.ok(box("\\stackbin{a}{b}").total > box("b").total + 3, "\\stackbin{a}{b} is drawn as b alone");
assert.equal(box("\\emph{ABC}").width, box("ABC").width, "\\emph{ABC} lost its argument");

// mhchem's arrow pairs: two arrows of 2em at least, not their names
const ab = box("AB").width;
for (const command of ["\\xtofrom", "\\xleftrightarrows", "\\xRightleftharpoons", "\\xLeftrightharpoons"]) {
  const width = box(`A${command}{}B`).width - ab;
  assert.ok(width > 20 && width < 30, `A${command}{}B: ${width.toFixed(2)}pt between A and B`);
}

// shifts
assert.ok(box("\\raisebox{1em}{x}").total > box("x").total + 9, "\\raisebox is not raised");
assert.ok(box("\\raise{1em}{x}").total > box("x").total + 9, "\\raise is not raised");
// lowered by 1em: no height, 1em deep
assert.ok(Math.abs(box("\\lower{1em}{x}").total - 10) < 0.01, "\\lower is not lowered");

// enclosures
assert.ok(box("\\enclose{actuarial}{n}").total > box("n").total + 1, "\\enclose{actuarial}: no bar over it");
assert.ok(box("\\enclose{phasorangle}{z}").width > box("z").width + 2, "\\enclose{phasorangle}: no angle before it");
const circled = box("\\enclose{circle}{x}");
// MathJax: .2em padding and .067em line on each side
assert.ok(Math.abs(circled.width - (box("x").width + 2 * 2.67)) < 0.05, `\\enclose{circle}{x}: ${circled.width.toFixed(2)}pt wide`);

console.log("engine commands: text fonts, \\mathchoice, \\stackbin, \\emph, mhchem arrows, shifts and enclosures drawn");
