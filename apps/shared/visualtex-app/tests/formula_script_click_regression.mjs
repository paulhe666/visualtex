// A click on a superscript or a subscript puts the caret there: on a glyph's left part before it, on its right part
// after it — also on the first letter of a script, also where formulas are drawn small (a document page at 75%, a
// Retina screen). (2026-11-29, the user: in a formula with many scripts the caret only went a little left or right of
// the script clicked, however often. A base's rectangle reached a pixel over where its scripts start and was tried
// first: on a 3 px wide script letter that was its left half, and the caret went after the base, outside the scripts.
// And in a document the hit test read the formula's scale from its box taken as the editor's, caret room included, but
// a document's formula is drawn without that room: clicks landed off by up to a glyph's width or more. The glyphs are
// measured where they are drawn.)
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const FORMULAS = [
  "A_{ij}^{(k)}=\\sqrt[3]{x_{1}^{2}+y_{2}^{2}}",
  "\\sum_{i=1}^{n}x_{i}^{2}+e^{-t^{2}}=\\frac{a_{1}^{3}}{b_{k}}+y_{m}^{2}+z_{n}^{3}+w_{k}^{4}",
  // (the user's notes: tiny scripts in a denominator, the subscript's margin over the superscript)
  "g(\\omega)\\mathrm{d}\\omega=3\\times\\frac{V}{2\\pi^{2}c_{s}^{3}}\\omega^{2}\\mathrm{d}\\omega",
];

await withAppBrowser(async ({ baseUrl, client }) => {
  const evaluate = async (expression) => {
    const result = await client.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  for (let tries = 0; tries < 300 && !String(await evaluate("location.href")).startsWith(baseUrl); tries += 1) await sleep(50);
  await client.send("Emulation.setDeviceMetricsOverride", { width: 1100, height: 800, deviceScaleFactor: 2, mobile: false });
  await evaluate(`(() => {
    for (const k of ["visualtex.onboarding.v3.completed", "visualtex.office.macos.first-run.v1.completed", "visualtex.onboarding.macos.desktop.v1.2.0.completed", "visualtex.office.macos.native-first-run.v1.2.0.completed"]) localStorage.setItem(k, "true");
    localStorage.setItem("visualtex.document.tutorial-shown.v1", "1");
    localStorage.setItem("visualtex.document.fit-width.v1", "0");
    localStorage.setItem("visualtex.document.zoom.v1", "0.75");
    localStorage.setItem("visualtex.workspace-content.v1", JSON.stringify({ state: { content: "document" }, version: 0 }));
    localStorage.setItem("visualtex.document.autosave.v1", JSON.stringify({ doc: { type: "doc", content: ${JSON.stringify(
      [...FORMULAS.map((latex) => ({ type: "paragraph", content: [{ type: "text", text: "Look at " }, { type: "math_inline", attrs: { latex } }, { type: "text", text: " here." }] })),
        { type: "math_display", attrs: { latex: FORMULAS[1] } }],
    )} } }));
  })()`);
  await client.send("Page.reload", { ignoreCache: true });
  const FIELDS = `document.querySelectorAll(".vtx-sheet .vtx-math-inline math-field, .vtx-sheet .vtx-math-display math-field")`;
  for (let t = 0; t < 200 && !(await evaluate(`${FIELDS}.length === ${FORMULAS.length + 1} && [...${FIELDS}].every((f) => f._mathfield?.visualTexGeometry)`)); t += 1) await sleep(100);
  await sleep(1000);
  await evaluate(`document.querySelector(".office-first-run-dialog footer .secondary-button")?.click()`);

  // the glyphs in scripts where they are drawn (their painted spans: what the user sees and clicks, not the geometry
  // the hit test reads), with the stops before and after each
  const glyphs = (index) => evaluate(`(() => {
    const field = ${FIELDS}[${index}], m = field._mathfield.model;
    const inScript = (a) => { for (let x = a; x && x.parent; x = x.parent) if (/script/.test(x.parentBranch)) return true; return false; };
    return m.atoms.filter((a) => a.type !== "first" && !a.hasChildren && a.id && inScript(a)).map((a) => {
      const el = field.shadowRoot.querySelector('[data-atom-id="' + a.id + '"]');
      const r = el?.getBoundingClientRect();
      return r && r.width > 0 && { v: a.value, before: m.offsetOf(a.leftSibling), after: m.offsetOf(a), l: r.left, r: r.right, t: r.top, b: r.bottom };
    }).filter(Boolean);
  })()`);
  const click = async (x, y) => {
    await client.send("Input.dispatchMouseEvent", { type: "mouseMoved", x, y });
    await client.send("Input.dispatchMouseEvent", { type: "mousePressed", x, y, button: "left", buttons: 1, clickCount: 1 });
    await client.send("Input.dispatchMouseEvent", { type: "mouseReleased", x, y, button: "left", buttons: 0, clickCount: 1 });
    await sleep(600); // apart, so that two clicks are not a double click
  };
  const misses = [];
  let clicks = 0;
  const SHOWN = [...FORMULAS, FORMULAS[1]];
  for (let index = 0; index < SHOWN.length; index += 1) {
    for (const glyph of await glyphs(index)) {
      for (const [part, want] of [[0.25, glyph.before], [0.75, glyph.after]]) {
        await click(glyph.l + (glyph.r - glyph.l) * part, (glyph.t + glyph.b) / 2);
        const got = await evaluate(`(() => { const m = ${FIELDS}[${index}]._mathfield.model; return [m.position, m.anchor]; })()`);
        clicks += 1;
        if (got[0] !== want || got[1] !== want) misses.push(`${SHOWN[index]}${index === FORMULAS.length ? " (display)" : ""}: ${part < 0.5 ? "left" : "right"} of ${glyph.v} -> ${got[0]} (want ${want})`);
      }
    }
  }
  console.log(`${clicks} clicks on script glyphs, ${misses.length} missed`);
  assert.ok(clicks >= 80, "the scripts were clicked");
  assert.deepEqual(misses, [], "every click on a script glyph puts the caret on the side of it clicked");
  console.log("clicks on scripts land in the scripts: passed");
}, { windowSize: "1100,800" });
