// npx tsx apps/shared/custom-symbol-designer/tests/references.test.mts
// The reference characters without a browser: the LaTeX the engine draws each with (and the shapes TeX lacks),
// the Mathematical Italic characters a math font's italic takes, what may be typed, and the outlines asked of the
// application's font service for a font the web view lacks (no web view here, so every installed font is one).
import assert from "node:assert/strict";
import { createReferenceAsset, referenceCharacterFromInput, referenceDrawable, referenceFontAvailable, referenceFontById, referenceLatex } from "../src/references.ts";
import { mathItalicCharacter, systemFontPresetById, systemGlyphCharacter } from "../src/systemGlyphs.ts";
import type { NativeSystemMathGlyphAsset } from "../src/systemGlyphs.ts";

// the engine: upright and italic where TeX has them
assert.equal(referenceLatex("x", true), "x");
assert.equal(referenceLatex("x", false), "\\mathrm{x}");
assert.equal(referenceLatex("1", true), "\\mathit{1}");
assert.equal(referenceLatex("α", true), "\\alpha");
assert.equal(referenceLatex("α", false), "\\upalpha");
assert.equal(referenceLatex("ε", true), "\\varepsilon");
assert.equal(referenceLatex("ϵ", true), "\\epsilon");
assert.equal(referenceLatex("Γ", false), "\\Gamma");
assert.equal(referenceLatex("Γ", true), "\\mathit{\\Gamma}");
assert.equal(referenceLatex("Α", false), "\\mathrm{A}");
assert.equal(referenceLatex("∂", true), "\\partial");
assert.equal(referenceLatex("∂", false), null, "TeX has no upright partial");
assert.equal(referenceLatex("∇", true), null, "nor an italic nabla");
assert.equal(referenceLatex("ϰ", false), null, "nor an upright \\varkappa");
assert.equal(referenceLatex("ı", false), null);
assert.equal(referenceLatex("Ж", true), null, "nor Cyrillic");
assert.equal(referenceLatex("∫", true), "\\displaystyle\\int");
assert.equal(referenceLatex("⩽", false), "\\leqslant");

// a math font's italic letters
const codePoint = (value: string | null) => value?.codePointAt(0)?.toString(16);
assert.equal(codePoint(mathItalicCharacter("A")), "1d434");
assert.equal(codePoint(mathItalicCharacter("x")), "1d465");
assert.equal(codePoint(mathItalicCharacter("h")), "210e", "italic h is the Planck constant's");
assert.equal(codePoint(mathItalicCharacter("Ω")), "1d6fa");
assert.equal(codePoint(mathItalicCharacter("Σ")), "1d6f4", "after the gap where U+03A2 would be");
assert.equal(codePoint(mathItalicCharacter("α")), "1d6fc");
assert.equal(codePoint(mathItalicCharacter("ς")), "1d70d");
assert.equal(codePoint(mathItalicCharacter("∂")), "1d715");
assert.equal(codePoint(mathItalicCharacter("∇")), "1d6fb");
assert.equal(codePoint(mathItalicCharacter("ϕ")), "1d719");
assert.equal(codePoint(mathItalicCharacter("ȷ")), "1d6a5");
assert.equal(mathItalicCharacter("Ж"), null);
assert.equal(mathItalicCharacter("="), null);
// the materials take them too, from a math font only
assert.equal(codePoint(systemGlyphCharacter("∂", systemFontPresetById("cambria-math"), true)), "1d715");
assert.equal(systemGlyphCharacter("∂", systemFontPresetById("cambria-math"), false), "∂");
assert.equal(systemGlyphCharacter("x", systemFontPresetById("system-serif"), true), "x");

// what may be typed
assert.equal(referenceCharacterFromInput("Ж"), "Ж");
assert.equal(referenceCharacterFromInput(" U+1D715 "), "\u{1d715}");
assert.equal(referenceCharacterFromInput("u+2202"), "∂");
assert.equal(referenceCharacterFromInput("ab"), null);
assert.equal(referenceCharacterFromInput(""), null);

// a font the web view lacks, from the font service: its Mathematical Italic, a slant where it has none, nothing
// where the service fell back to another font
const termes = referenceFontById("termes-math")!;
const asked: string[] = [];
const native = {
  installed: new Set(["VisualTeX TeX Gyre Termes Math"]),
  async extract(character: string, families: readonly string[]): Promise<NativeSystemMathGlyphAsset | null> {
    asked.push(`${character}@${families.join(",")}`);
    return {
      asset: { sourceLatex: character, metrics: { widthEm: 0.5, ascentEm: 0.7, descentEm: 0.01 }, shapes: [{ kind: "path", d: "M0 0L10 10Z", fill: true }] },
      requestedFamily: families[0],
      resolvedFamily: character === "Ж" ? "STIX Two Math" : families[0],
      fallbackUsed: character === "Ж",
      glyphId: 1,
    };
  },
};
const draw = async () => {
  throw new Error("the engine draws no installed font");
};
assert.ok(!referenceFontAvailable(termes), "not available without the font service");
assert.ok(referenceFontAvailable(termes, native.installed), "available from it");
assert.ok(referenceDrawable("x", termes, true, native.installed));
const italicX = await createReferenceAsset({ character: "x", font: "termes-math", italic: true }, draw, native);
assert.equal(asked.pop(), "\u{1d465}@VisualTeX TeX Gyre Termes Math", "italic x is the font's U+1D465");
assert.equal(italicX?.shapes[0].transform?.skewXDeg, undefined, "drawn as it is");
const italicOne = await createReferenceAsset({ character: "1", font: "termes-math", italic: true }, draw, native);
assert.equal(asked.pop(), "1@VisualTeX TeX Gyre Termes Math");
assert.equal(italicOne?.shapes[0].transform?.skewXDeg, -12, "a digit has no math italic: slanted");
const missing = await createReferenceAsset({ character: "Ж", font: "termes-math", italic: false }, draw, native);
assert.equal(missing, null, "another font's glyph is no reference of this one");
assert.equal(await createReferenceAsset({ character: "x", font: "latin-modern-math", italic: true }, draw, native), null, "not installed");

console.log("custom symbol references: ok");
