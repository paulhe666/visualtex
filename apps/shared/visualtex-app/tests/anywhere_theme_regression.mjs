// VisualTeX Anywhere's colours: the candidate list has the app's colour theme (Settings > Appearance), also a theme picked
// while the panel is open, while the pasting card keeps the light or dark look of the field it writes into, and the
// formula in it is drawn in the card's text colour. (The panel used to take light or dark from the field for everything,
// so the candidate list never had the app's theme.)
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

// the page's Tauri side: events in, commands recorded (as in anywhere_candidates_regression.mjs)
const STAND_IN = `
(() => {
  const handlers = new Map();
  let next = 1;
  window.__calls = [];
  window.__listeners = [];
  window.__TAURI_INTERNALS__ = {
    metadata: { currentWindow: { label: "visualtex-anywhere" }, currentWebview: { label: "visualtex-anywhere", windowLabel: "visualtex-anywhere" } },
    transformCallback(callback) { const id = next++; handlers.set(id, callback); return id; },
    unregisterCallback(id) { handlers.delete(id); },
    convertFileSrc: (path) => path,
    async invoke(command, args) {
      window.__calls.push([command, args]);
      if (command === "plugin:event|listen") { window.__listeners.push([args.event, args.handler]); return args.handler; }
      return null;
    },
  };
  window.__TAURI_EVENT_PLUGIN_INTERNALS__ = { unregisterListener() {} };
  window.__emit = (event, payload) => { for (const [name, id] of window.__listeners) if (name === event) handlers.get(id)?.({ event, id, payload }); };
})();
`;

const KEYS = { "\\": ["Backslash", 220], f: ["KeyF", 70], r: ["KeyR", 82] };

// the candidate band colour of each theme (app.css; a palette theme's comes inline with its palette)
const CANDIDATE_HEAD = { purple: "#2e2639", beige: "#60442b", green: "#1e2f24" };
const LIGHT_CARD = "rgba(255, 255, 255, 0.98)";
const DARK_CARD = "rgba(46, 46, 48, 0.98)";

await withAppBrowser(
  async ({ baseUrl, client, evaluate }) => {
    await client.send("Page.addScriptToEvaluateOnNewDocument", { source: STAND_IN });
    await client.send("Emulation.setDeviceMetricsOverride", { width: 900, height: 600, deviceScaleFactor: 1, mobile: false });
    const type = async (text) => {
      for (const ch of text) {
        const [code, vk] = KEYS[ch];
        const common = { key: ch, code, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk };
        await client.send("Input.dispatchKeyEvent", { type: "keyDown", ...common, text: ch, unmodifiedText: ch });
        await client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
        await sleep(80);
      }
    };

    // the panel's colours as they are now: the page's theme, the card's look, the candidate list's band, the formula's caret
    const seen = () => evaluate(`(() => {
      const popover = document.getElementById("mathlive-suggestion-popover");
      const strip = document.querySelector(".anywhere-strip");
      const field = strip && strip.querySelector("math-field");
      return {
        theme: document.documentElement.dataset.theme,
        fieldLook: document.documentElement.dataset.fieldLook,
        card: strip ? getComputedStyle(strip).backgroundColor : null,
        listShowing: Boolean(popover && popover.classList.contains("is-visible")),
        candidateHead: popover ? getComputedStyle(popover).getPropertyValue("--cand-head").trim().toLowerCase() : null,
        rootCandidateHead: getComputedStyle(document.documentElement).getPropertyValue("--cand-head").trim().toLowerCase(),
        caret: field ? getComputedStyle(field).getPropertyValue("--caret-color").trim().toLowerCase() : null,
      };
    })()`);

    // One pasting session: the app's theme `theme` (as the main window's Settings publish it), the field's background
    // `background`, \\fr typed so that the candidate list shows.
    const session = async (theme, background) => {
      await client.send("Page.navigate", { url: `${baseUrl}/anywhere.html?transport=tauri` });
      await sleep(1500);
      await evaluate(`localStorage.setItem("visualtex.active-theme", ${JSON.stringify(theme)})`);
      await client.send("Page.reload", { ignoreCache: true });
      await sleep(2500);
      await evaluate(`window.__emit("visualtex-anywhere-frame", { x: 150, y: 200, width: 400, height: 300, visibleLeft: 0, visibleTop: 33, visibleRight: 1600, visibleBottom: 906 })`);
      await evaluate(`window.__emit("visualtex-anywhere-activate", { generation: 1, caretHeight: 22, anchorSource: "caret", appName: "Test", accessibilityTrusted: true, resume: false, inputMethod: false, fontSize: 16, lineHeight: 22, lineDescent: 5, backgroundColor: ${JSON.stringify(background)} })`);
      await sleep(1200);
      await type("\\fr");
      await sleep(800);
      return seen();
    };

    // a dark app theme over a light field: a light card, the candidate list in the theme's colours
    let state = await session("purple", "#ffffffff");
    assert(state.theme === "purple", `the page has the theme ${state.theme}, not the app's (purple)`);
    assert(state.fieldLook === "light" && state.card === LIGHT_CARD, `a light field gave the card ${state.fieldLook} (${state.card})`);
    assert(state.listShowing, "purple: the candidate list is not showing");
    assert(state.candidateHead === CANDIDATE_HEAD.purple, `purple: the candidate list's band is ${state.candidateHead}, not ${CANDIDATE_HEAD.purple}`);
    // the formula on the light card is not drawn in the dark theme's colours
    assert(state.caret === "currentcolor", `the card's caret is ${state.caret}, not the card's text colour`);

    // a light app theme over a dark field (QQ in its dark theme): a dark card, the list still in the app's theme
    state = await session("beige", "#1e1e1eff");
    assert(state.theme === "beige", `the page has the theme ${state.theme}, not the app's (beige)`);
    assert(state.fieldLook === "dark" && state.card === DARK_CARD, `a dark field gave the card ${state.fieldLook} (${state.card})`);
    assert(state.candidateHead === CANDIDATE_HEAD.beige, `beige: the candidate list's band is ${state.candidateHead}, not ${CANDIDATE_HEAD.beige}`);

    // a theme picked in the main window's Settings while the panel is open reaches the list at once; the card stays
    await evaluate(`(() => { const channel = new BroadcastChannel("visualtex-theme"); channel.postMessage("green"); channel.close(); })()`);
    await sleep(500);
    state = await seen();
    assert(state.theme === "green", `a theme picked while the panel is open did not arrive (the page has ${state.theme})`);
    assert(state.candidateHead === CANDIDATE_HEAD.green, `green: the candidate list's band is ${state.candidateHead}, not ${CANDIDATE_HEAD.green}`);
    assert(state.card === DARK_CARD, `the theme change changed the card (${state.card})`);

    // a palette theme: its candidate colours come inline with the palette
    state = await session("codex", "#ffffffff");
    assert(state.theme === "codex", `the page has the theme ${state.theme}, not the app's (codex)`);
    assert(state.rootCandidateHead && state.candidateHead === state.rootCandidateHead && state.candidateHead !== CANDIDATE_HEAD.purple,
      `codex: the candidate list's band is ${state.candidateHead} (the palette's: ${state.rootCandidateHead})`);

    console.log("Anywhere's colours (the candidate list in the app's theme, also one picked while it is open; the card in the field's light or dark look, its formula in the card's text colour): passed");
  },
  { path: "about:blank", windowSize: "900,600" },
);
