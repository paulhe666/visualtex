import assert from "node:assert/strict";
import {
  latexToMathMl,
  latexToSvg,
  svgToBase64,
} from "../src/export/runtime.ts";
import { normalizeChineseLatex } from "../src/editor/normalizeChineseLatex.ts";
import { EXTENDED_INTEGRAL_SYMBOLS } from "../src/math/extendedIntegralCompatibility.ts";
import { isIncompleteLatexDraft } from "../src/math/latexCompatibility.ts";

const matrixRows = Array.from({ length: 10 }, (_, row) =>
  Array.from({ length: 10 }, (_, column) => `a_{${row + 1}${column + 1}}`).join("&"),
).join("\\\\");

const cases = [
  ["fraction", String.raw`\frac{a+b}{c+d}`],
  ["root", String.raw`\sqrt[n]{x^2+y^2}`],
  ["integral", String.raw`\int_{-\infty}^{\infty} e^{-x^2}\,\mathrm{d}x`],
  ["sum", String.raw`\sum_{i=1}^{n} i^2`],
  ["matrix", String.raw`\begin{pmatrix}${matrixRows}\end{pmatrix}`],
  ["chinese", String.raw`\text{测试}+\alpha`],
  ["multiline", "a=b+c\nd=e-f\ng=h"],
  ["long", Array.from({ length: 25 }, (_, index) => `x_{${index + 1}}`).join("+")],
  ["tagged-equation", String.raw`L^\dagger=p_2(x)\frac{d^2}{dx^2}+\bigl[2p_2(x)-p_1(x)\bigr]\frac{d}{dx}\tag{9.27}`],
  ["bm-single-token", String.raw`A\bm v=\lambda\bm v`],
  ["bm-group", String.raw`\nabla\cdot\bm{F}+\boldsymbol{\alpha}`],
  ["math-fonts", String.raw`\mathbf{x}+\mathrm{d}+\operatorname{rank}(A)+\mathbb{R}+\mathcal{L}+\mathfrak{g}`],
  ["accents", String.raw`\vec{x}+\hat{x}+\bar{x}+\dot{x}+\ddot{x}`],
  ["over-under", String.raw`\overset{a}{=}+\underset{b}{=}`],
  ["substack", String.raw`\sum_{\substack{i=1\\j=2}}^n a_{ij}`],
  ["cases", String.raw`f(x)=\begin{cases}x^2,&x>0\\0,&x\le 0\end{cases}`],
  ["matrix-family", String.raw`\begin{matrix}a&b\\c&d\end{matrix}+\begin{pmatrix}a&b\\c&d\end{pmatrix}+\begin{bmatrix}a&b\\c&d\end{bmatrix}+\begin{vmatrix}a&b\\c&d\end{vmatrix}+\begin{Vmatrix}a&b\\c&d\end{Vmatrix}`],
  ["scalable-delimiters", String.raw`\left(\frac{a}{b}\right)+\left\lVert\bm v\right\rVert`],
  ["vector-calculus", String.raw`\partial_x+\nabla f+\nabla\cdot\bm F+\nabla\times\bm F+\nabla^2 f`],
  ["physics-package", String.raw`\qty(\frac{a}{b})+\dv{f}{x}+\pdv{g}{y}+\abs{x}+\norm{\bm v}`],
  ["siunitx-package", String.raw`\SI{3}{\meter\per\second}+\si{\kilogram}+\unit{\joule}+\qty{5}{\tesla}`],
  ["bbm-package", String.raw`\mathbbm{1}_{A}`],
  // the arcs, groups and segments over and under a formula (#54), the enclosures, the text shapes of their own fonts
  ["wide-accents", String.raw`\overarc{AB}+\underparen{AB}+\overgroup{AB}+\overlinesegment{AB}+\widecheck{AB}`],
  ["enclosures", String.raw`\enclose{circle}{x}+\enclose{phasorangle}{z}+\enclose{actuarial}{n}`],
  ["text-shapes", String.raw`\textsc{Ab}+\textsl{ab}+\textbf{\textit{ab}}`],
  ["physics-derivative-orders", String.raw`\dv{x}+\dv[2]{f}{x}+\pdv[3]{g}{y}+\fdv{S}{\phi}`],
  ["physics-vectors-operators", String.raw`\vb{v}+\va{a}+\vu{n}+\pb{f}{g}+\order{x^2}+\Tr A+\rank A`],
  ["physics-matrix-quantities", String.raw`\mqty{a&b\\c&d}+\pmqty{1&0\\0&1}+\vmqty{x&y\\z&w}`],
  ["siunitx-options-ranges", String.raw`\SI[round-mode=places]{3.14}{\kilo\meter\per\second}+\qty[round-mode=figures]{5}{\tesla}+\qtyrange{1}{10}{\milli\second}+\ang{30}`],
];

function assertNoUnknownMathCommand(mathMl, context) {
  assert.doesNotMatch(
    mathMl,
    /<mtext\b[^>]*mathcolor="red"[^>]*>\s*\\/i,
    `${context} contains a MathJax unknown-command error`,
  );
}

function assertSelfContainedSvg(result, name, label = name) {
  assert.match(result.svg, /^<svg\b/);
  const rootOpening = result.svg.match(/^<svg\b[^>]*>/)?.[0] ?? "";
  assert.match(rootOpening, /\bviewBox=/, `${label} root viewBox`);
  assert.ok(result.width > 0, `${label} width`);
  assert.ok(result.height > 0, `${label} height`);
  assert.ok((result.baseline ?? -1) >= 0, `${label} baseline`);
  assert.ok(!/<foreignObject\b/i.test(result.svg), `${label} foreignObject`);
  assert.ok(!/<link\b|@import\b/i.test(result.svg), `${label} external CSS`);
  assert.ok(
    !/\b(?:href|xlink:href)=["'](?!#|data:)[^"']+/i.test(result.svg),
    `${label} external href`,
  );
  assert.ok(!/url\(\s*["']?https?:/i.test(result.svg), `${label} remote CSS URL`);
  if (name !== "root") {
    assert.match(
      result.svg,
      /<rect\b[^>]*fill-opacity="0\.001"/,
      `${label} transparent PowerPoint hit target`,
    );
  }
  if (name === "tagged-equation") {
    assert.ok(result.width > 250, `${label} keeps its full intrinsic width`);
  }
  assert.equal(result.base64, svgToBase64(result.svg));
  const decoded = new TextDecoder().decode(
    Uint8Array.from(atob(result.base64), (character) => character.charCodeAt(0)),
  );
  assert.equal(decoded, result.svg, `${label} UTF-8 base64 round trip`);
}

const svgOptions = (name) => ({
  displayMode: true,
  fontSizePt: 14,
  paddingPx: 10,
  background: name === "root" ? "white" : "transparent",
});

for (const [name, latex] of cases) {
  // the image the editor's layout engine draws (the default)
  const engine = await latexToSvg(latex, svgOptions(name));
  assertSelfContainedSvg(engine, name);
  if (name === "bbm-package") {
    // bbm's double-struck 1 comes from the outline alphabet (msbm10 has no digits)
    assert.match(engine.svg, /<path transform="[^"]*" d="M/, "\\mathbbm{1} is drawn as an outline");
  }
  if (name === "wide-accents" || name === "enclosures") {
    // yhmath's arcs, the circle and the angle's slope are outlines of their own
    assert.match(engine.svg, /<path transform="[^"]*" d="M/, `${name}: drawn with outlines`);
  }

  // MathJax's drawing (MathType OLE objects read their alignment from its table structure)
  const mathJax = await latexToSvg(latex, { ...svgOptions(name), renderer: "mathjax" });
  assertSelfContainedSvg(mathJax, name, `${name} (MathJax)`);
  if (name === "tagged-equation") {
    // MathJax's SVG nests the tag's table and label in viewports of their own
    const nestedViewports = [...mathJax.svg.matchAll(
      /<svg\b[^>]*\bdata-(?:table|labels)=["'][^"']+["'][^>]*>/g,
    )].map((match) => match[0]);
    assert.equal(nestedViewports.length, 2, "tagged equation table and label viewports");
    for (const viewport of nestedViewports) {
      assert.match(viewport, /\bviewBox=["'][^"']+["']/);
      assert.match(viewport, /\bwidth=["'][-+\d.eE]+["']/);
      assert.match(viewport, /\bheight=["'][-+\d.eE]+["']/);
      assert.match(viewport, /\boverflow=["']visible["']/);
    }
  }

  const mathMl = latexToMathMl(latex, true);
  assert.match(mathMl, /^<math\b/);
  assert.match(mathMl, /xmlns="http:\/\/www\.w3\.org\/1998\/Math\/MathML"/);
  assertNoUnknownMathCommand(mathMl, name);
  if (name === "fraction") assert.match(mathMl, /<mfrac>/);
  if (name === "root") assert.match(mathMl, /<mroot>/);
  if (name === "matrix" || name === "matrix-family" || name === "cases" || name === "substack") {
    assert.match(mathMl, /<mtable(?:\s|>)/);
  }
  if (name.startsWith("bm-")) {
    assert.match(mathMl, /mathvariant="bold-italic"/);
    assert.doesNotMatch(mathMl, /\\bm(?:<|\s)/);
  }
}

// MathJax drawing: function names in Times keep MathJax's per-glyph placement
const timesFunctionRuns = [
  ["lim", String.raw`\lim_{x\to0}`],
  ["sin", String.raw`\sin x`],
  ["cos", String.raw`\cos x`],
  ["log", String.raw`\log x`],
  ["max", String.raw`\max_{i} a_i`],
  ["min", String.raw`\min_{i} a_i`],
  ["operatorname-rank", String.raw`\operatorname{rank}(A)`],
];
for (const displayMode of [false, true]) {
  for (const [name, latex] of timesFunctionRuns) {
    const { svg } = await latexToSvg(latex, {
      displayMode,
      fontSizePt: 12,
      paddingPx: 0,
      background: "transparent",
      formulaLetterFont: "times",
      renderer: "mathjax",
    });
    const groups = svg.match(/<g\b[^>]*data-mml-node=["'](?:mi|mo)["'][^>]*>[\s\S]*?<\/g>/gi) ?? [];
    const functionGroup = groups.find((group) => {
      const characters = [...group.matchAll(/<text\b[^>]*>([^<]*)<\/text>/gi)]
        .map((match) => match[1])
        .join("");
      return name === "operatorname-rank" ? characters === "rank" : characters === name;
    });
    assert.ok(functionGroup, `${name} Times function run is present (${displayMode ? "display" : "inline"})`);
    const glyphTransforms = [...functionGroup.matchAll(/<text\b[^>]*\btransform=["']([^"']+)["'][^>]*>/gi)]
      .map((match) => match[1]);
    const expectedLength = name === "operatorname-rank" ? 4 : name.length;
    assert.equal(glyphTransforms.length, expectedLength, `${name} Times function glyph count`);
    for (let index = 1; index < glyphTransforms.length; index += 1) {
      assert.match(
        glyphTransforms[index],
        /translate\s*\(/i,
        `${name} Times function glyph ${index + 1} preserves MathJax horizontal placement`,
      );
    }
  }
}

const accentCommands = [
  ["bar", String.raw`\bar{a}`],
  ["overline", String.raw`\overline{abc}`],
  ["hat", String.raw`\hat{a}`],
  ["widehat", String.raw`\widehat{abc}`],
  ["vec", String.raw`\vec{a}`],
  ["overleftrightarrow", String.raw`\overleftrightarrow{AB}`],
  ["dot", String.raw`\dot{a}`],
  ["ddot", String.raw`\ddot{a}`],
  ["tilde", String.raw`\tilde{a}`],
  ["widetilde", String.raw`\widetilde{abc}`],
  // amsmath's capital accents (OCR writes \Vec as well as \vec)
  ...["Acute", "Grave", "Dot", "Ddot", "Tilde", "Bar", "Breve", "Check", "Hat", "Vec"].map((name) => [name, `\\${name}{u}`]),
];

for (const [name, latex] of accentCommands) {
  const mathMl = latexToMathMl(latex, false);
  assert.match(mathMl, /<mover(?:\s|>)/, `${name} remains a MathML over-accent`);
  assertNoUnknownMathCommand(mathMl, `${name} accent`);
  const { svg } = await latexToSvg(latex, {
    displayMode: false,
    fontSizePt: 14,
    paddingPx: 8,
    background: "transparent",
    renderer: "mathjax",
  });
  assert.match(svg, /data-mml-node="mover"/, `${name} remains an SVG over-accent`);
}
assert.doesNotMatch(
  latexToMathMl(String.raw`\bar{a}`, false),
  />bar</i,
  "native \\bar must never be rewritten to the siunitx unit text 'bar'",
);
assert.match(
  latexToMathMl(String.raw`\square`, false),
  /&#x25FB;/i,
  "native \\square must remain the white-square relation symbol",
);
const nativeUnitCommands = latexToMathMl(String.raw`\ohm+\degree+\micro`, false);
assert.match(nativeUnitCommands, /&#x2126;/i, "native \\ohm unit symbol");
assert.match(nativeUnitCommands, /&#xB0;/i, "native \\degree unit symbol");
assert.match(nativeUnitCommands, /&#xB5;/i, "native \\micro unit symbol");
const siunitxBar = latexToMathMl(String.raw`\SI{3}{\bar}`, false);
assert.match(siunitxBar, />bar</i, "siunitx \\bar still means the bar pressure unit");
assertNoUnknownMathCommand(siunitxBar, "siunitx bar unit");
const siunitxSquare = latexToMathMl(
  String.raw`\SI{3}{\meter\per\second\square}`,
  false,
);
assert.match(siunitxSquare, /<msup>/, "siunitx \\square still means a squared unit");
assertNoUnknownMathCommand(siunitxSquare, "siunitx square unit");

const extendedIntegralCases = Object.entries(EXTENDED_INTEGRAL_SYMBOLS);

function assertExtendedIntegralMathMl(mathMl, command, replacement) {
  if (replacement.startsWith("\\")) {
    assert.ok(
      (mathMl.match(/&#x222B;/gi) ?? []).length >= 2,
      `${command} composite MathML keeps both integral operators`,
    );
    assert.match(mathMl, /&#x22EF;/i, `${command} composite MathML keeps its dots`);
    assert.doesNotMatch(
      mathMl,
      /&#x5C;/i,
      `${command} semantic fallback must not leak a literal backslash`,
    );
    return;
  }

  const expectedCounts = new Map();
  for (const character of Array.from(replacement)) {
    const codePoint = character.codePointAt(0).toString(16).toUpperCase();
    expectedCounts.set(codePoint, (expectedCounts.get(codePoint) ?? 0) + 1);
  }
  for (const [codePoint, count] of expectedCounts) {
    const actual = (mathMl.match(new RegExp(`&#x${codePoint};`, "gi")) ?? []).length;
    assert.ok(actual >= count, `${command} MathML symbol U+${codePoint}`);
  }
}

// the editor engine draws the operator from esint10/cmex10, or as a STIX Two
// Math outline (rare integrals), never as text
const ENGINE_INTEGRAL_GLYPH = /<path transform="[^"]*" d="|id="vtx-(?:esint10|cmex10)-\d+"/;
// MathJax's drawing gets VisualTeX's own vector operator
const MATHJAX_INTEGRAL_GLYPH = /data-visualtex-integral="[A-Za-z]+"/;
const integralOptions = {
  displayMode: true,
  fontSizePt: 14,
  paddingPx: 0,
  background: "transparent",
};

for (const [command, replacement] of extendedIntegralCases) {
  const latex = `\\${command}_{\\Sigma} a\\,\\mathrm{d}S`;
  const mathMl = latexToMathMl(latex, true);
  assertExtendedIntegralMathMl(mathMl, command, replacement);
  assert.match(mathMl, /<msub>/, `${command} keeps its lower limit`);
  assertNoUnknownMathCommand(mathMl, command);
  assert.doesNotMatch(mathMl, new RegExp(`\\\\${command}(?:<|$)`), `${command} is not literal text`);

  for (const [renderer, glyph] of [["engine", ENGINE_INTEGRAL_GLYPH], ["mathjax", MATHJAX_INTEGRAL_GLYPH]]) {
    const svgResult = await latexToSvg(latex, { ...integralOptions, renderer });
    const svg = svgResult.svg;
    const context = `${command} (${renderer})`;
    assert.doesNotMatch(svg, /mathcolor|fill="red"|#FF0000/i, `${context} SVG has no error glyph`);
    assert.doesNotMatch(svg, new RegExp(`\\\\${command}`), `${context} SVG has no literal command`);
    assert.match(svg, glyph, `${context} SVG draws the operator as a vector glyph`);
    if (!replacement.startsWith("\\")) {
      assert.doesNotMatch(
        svg,
        new RegExp(`<text[^>]*>${replacement}</text>`),
        `${context} SVG must not fall back to a small system-font character`,
      );
    }
    assert.ok(svgResult.height > 30, `${context} display operator keeps large-integral height`);
  }

  if (!replacement.startsWith("\\")) {
    const normalizedUnicode = normalizeChineseLatex(`${replacement}_{S}F`);
    assert.match(
      normalizedUnicode,
      /^(?:\\[A-Za-z]+\s*)+_\{S\}F$/,
      `${command} Unicode serialization is restored to canonical LaTeX`,
    );
    for (const [renderer, glyph] of [["engine", ENGINE_INTEGRAL_GLYPH], ["mathjax", MATHJAX_INTEGRAL_GLYPH]]) {
      const reopened = await latexToSvg(normalizedUnicode, { ...integralOptions, renderer });
      assert.match(
        reopened.svg,
        glyph,
        `${command} (${renderer}) remains resolved after Unicode save/reopen normalization`,
      );
    }
  }
}

assert.equal(
  isIncompleteLatexDraft(String.raw`x+\placeholder{}`),
  true,
  "structural placeholder is an incomplete editor draft",
);
assert.equal(
  isIncompleteLatexDraft(
    String.raw`x+\alp`,
    new Error("MathJax did not resolve LaTeX command \\alp."),
  ),
  true,
  "a trailing partial command is an incomplete editor draft",
);
assert.equal(
  isIncompleteLatexDraft(String.raw`\frac{a}{`),
  true,
  "an unclosed group is an incomplete editor draft",
);
assert.equal(
  isIncompleteLatexDraft(String.raw`\begin{matrix}a&b`),
  true,
  "an unclosed environment is an incomplete editor draft",
);
assert.equal(
  isIncompleteLatexDraft(String.raw`x+\alpha`),
  false,
  "a complete command is not an incomplete draft",
);
assert.equal(
  isIncompleteLatexDraft(
    String.raw`x+\definitelyUnknownVisualTeXCommand+y`,
    new Error(
      "MathJax did not resolve LaTeX command \\definitelyUnknownVisualTeXCommand.",
    ),
  ),
  false,
  "a complete unknown command in the formula remains a real error",
);
assert.equal(
  isIncompleteLatexDraft(
    String.raw`x+\definitelyUnknownVisualTeXCommand+\alpha`,
    new Error(
      "MathJax did not resolve LaTeX command \\definitelyUnknownVisualTeXCommand.",
    ),
  ),
  false,
  "a valid trailing command must not hide an earlier unknown command",
);

await assert.rejects(
  async () => latexToSvg(String.raw`x+\placeholder{}`),
  /empty VisualTeX placeholders/,
);
assert.throws(
  () =>
    assertNoUnknownMathCommand(
      latexToMathMl(String.raw`\definitelyUnknownVisualTeXCommand`, true),
      "unknown-command guard",
    ),
  /did not resolve LaTeX command/,
);

await assert.rejects(
  async () =>
    latexToSvg("", {
      displayMode: true,
      fontSizePt: 12,
      paddingPx: 8,
      background: "transparent",
    }),
  /Cannot export an empty formula/,
);

console.log(
  `SVG export smoke test passed (${cases.length} formula classes, ${extendedIntegralCases.length} extended integral operators)`,
);
