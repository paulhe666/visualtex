// The gather/align choice in the format menu is what a new multi-line formula starts as. The environment written in
// the source stays: the source used to be rewritten with the menu's choice as soon as it lost the focus, without the
// '&', and the next edit there then made the formula gather (user report 2026-12-24).

export const names = ["multiline-source-environment"];

const PROFILE = {
  inlineWrapper: "dollar", inlineTextPolicy: "outside-math", displayWrapper: "double-dollar", numbered: false,
  multilineEnvironment: "gather",
};

export const storage = () => ({
  editorLayout: "classic", sourceOpen: true, classicDockHeight: 280, latexFormatProfile: PROFILE,
});
export const localStorageItems = () => ({
  "visualtex-desktop-editor-toolbar-open": "true",
  "visualtex-desktop-editor-source-open": "true",
});

export async function run({ clearField, client, clickSelectorWithPointer, evaluate, focusField, key, typeText, waitForEvaluation }) {
  const compact = (text) => text.replace(/\s+/g, "");
  const state = (test, description) => waitForEvaluation(`(() => {
    const source = [...document.querySelectorAll(".cm-content .cm-line")].map((line) => line.textContent).join("\\n");
    const value = document.querySelector("math-field")?.value ?? "";
    const flat = (text) => text.replace(/\\s+/g, "");
    return { ready: (${test})(flat(source), flat(value)), source, value };
  })()`, description);
  // the whole source replaced by hand, then the caret back in the formula
  const writeSource = async (source, environment, kept = source) => {
    await clickSelectorWithPointer(".cm-content");
    await key("a", "KeyA", 65, process.platform === "darwin" ? 4 : 2);
    await client.send("Input.insertText", { text: source });
    await state(`(source, value) => value.includes("begin{${environment}}")`, `${source} read as ${environment}`);
    // a real click: focusField() alone does not take the focus from the source
    await clickSelectorWithPointer("math-field");
    await waitForEvaluation(`(() => ({ ready: !document.querySelector(".is-source-editor-focused") }))()`, "the source left");
    await evaluate(`new Promise((resolve) => setTimeout(resolve, 300))`);
    return state(
      `(source, value) => source === ${JSON.stringify(compact(kept))} && value.includes("begin{${environment}}")`,
      `the source keeps ${kept}`,
    );
  };
  const chooseInMenu = async (environment) => {
    await clickSelectorWithPointer(".code-format-primary");
    await clickSelectorWithPointer(`[data-latex-multiline="${environment}"]`);
    await waitForEvaluation(`(() => ({ ready: JSON.parse(localStorage.getItem("visualtex-editor") || "{}")
      .state?.latexFormatProfile?.multilineEnvironment === "${environment}" }))()`, `${environment} chosen`);
    await key("Escape", "Escape", 27);
  };

  // with gather chosen: align written by hand stays align, with its '&', and so does a second edit
  await writeSource("\\begin{align*}\na &= b \\\\\nc+d &= e\n\\end{align*}", "aligned");
  // the star follows the Number switch (off here), whatever was typed
  await writeSource("\\begin{align}\na &= b \\\\\nc+d &= f\n\\end{align}", "aligned",
    "\\begin{align*}\na &= b \\\\\nc+d &= f\n\\end{align*}");

  // with align chosen: a gather formula stays gather, also for a further row
  const gather = "\\begin{gather*}\na = b \\\\\nc+d = e\n\\end{gather*}";
  await writeSource(gather, "gathered");
  await chooseInMenu("align");
  await state(`(source, value) => source === ${JSON.stringify(compact(gather))} && value.includes("begin{gathered}")`,
    "the menu leaves the formula that is there");
  await focusField();
  await key("Enter", "Enter", 13, 8);
  await typeText("x");
  await state(`(source, value) => source.startsWith("\\\\begin{gather*}") && source.includes("e\\\\\\\\x") && value.includes("begin{gathered}")`,
    "a further row of a gather formula");

  // a new multi-line formula takes the menu's choice
  await clearField();
  await typeText("a");
  await key("Enter", "Enter", 13, 8);
  await typeText("b");
  await state(`(source, value) => source.startsWith("\\\\begin{align*}") && value.includes("begin{aligned}")`,
    "a new multi-line formula follows the menu");

  console.log("Multi-line source environment regression passed");
}
