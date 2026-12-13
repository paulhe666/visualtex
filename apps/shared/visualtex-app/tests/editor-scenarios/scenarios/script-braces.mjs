// LaTeX's own spelling of scripts: "{" in an empty script holds the caret there until "}", and a minus sign that
// starts a script waits for what follows it. Scripts leave after one character (the default setting) otherwise.

import assert from "node:assert/strict";

export const names = ["script-braces"];

const PUNCTUATION = {
  "^": ["Digit6", 54, 8], "_": ["Minus", 189, 8], "-": ["Minus", 189, 0], "+": ["Equal", 187, 8], "{": ["BracketLeft", 219, 8],
  "}": ["BracketRight", 221, 8], ",": ["Comma", 188, 0], "(": ["Digit9", 57, 8], ")": ["Digit0", 48, 8],
};

const CASES = [
  // braces hold the caret in the script and are not typed as signs
  ["x_{ij}+1", "x_{ij}+1"],
  ["x^{n+1}y", "x^{n+1}y"],
  ["x^{a_{ij}b}+1", "x^{a_{ij}b}+1"],
  ["(x_{ij}+1)y", String.raw`\left(x_{ij}+1\right)y`],
  // also when the formula is rewritten meanwhile (an upright e, a function name)
  ["e^{-x}+1", String.raw`\mathrm{e}^{-x}+1`],
  ["x^{sin x}+1", String.raw`x^{\sin x}+1`],
  ["x^{max}+1", String.raw`x^{\max}+1`],
  // a second "{" is the sign, and braces outside scripts stay signs
  ["x^{{a,b}}+1", String.raw`x^{\left\lbrace a,b\right\rbrace}+1`],
  ["{a,b}", String.raw`\left\lbrace a,b\right\rbrace`],
  ["{x^{ab}}+1", String.raw`\left\lbrace x^{ab}\right\rbrace+1`],
  ["{x^2}+1", String.raw`\left\lbrace x^2\right\rbrace+1`],
  // a leading minus waits for the next symbol
  ["10^-3+1", "10^{-3}+1"],
  ["x_-1y", "x_{-1}y"],
  // any other single character still leaves
  ["x^2+1", "x^2+1"],
  ["x_ij", "x_{i}j"],
  ["R^+x", "R^{+}x"],
];

export async function run({ canonicalLatex, clearField, evaluate, key, sleep }) {
  const results = [];
  for (const [typed, expected] of CASES) {
    await clearField();
    for (const character of typed) {
      const [code, virtualKeyCode, modifiers] =
        PUNCTUATION[character] ??
        (character === " " ? ["Space", 32, 0] : /\d/.test(character) ? [`Digit${character}`, character.charCodeAt(0), 0] : [`Key${character.toUpperCase()}`, character.toUpperCase().charCodeAt(0), /[A-Z]/.test(character) ? 8 : 0]);
      await key(character, code, virtualKeyCode, modifiers);
    }
    await sleep(150);
    const actual = await evaluate(`document.querySelector("math-field").value`);
    results.push({ typed, actual, expected, ok: canonicalLatex(actual) === canonicalLatex(expected) });
  }
  assert.deepEqual(results.filter((result) => !result.ok), []);
  console.log(`Script braces: ${results.length} cases passed`);
}
