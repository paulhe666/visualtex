// Clicking a switch far down a settings page leaves the dialog as it is: header on top, footer at the bottom, the page
// scrolling inside. The switches' checkboxes are hidden in their rows; placed by the dialog instead, they lay outside
// the page's scrolling, below the dialog, and focusing one scrolled the dialog's frame: header gone, footer in the
// middle, the lower half empty (user 2026-11-30, Formula editor > "字体命令输入后跳出").
import assert from "node:assert/strict";
import { withAppBrowser } from "../testing/browser_test_runtime.mjs";

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

// the page's Tauri side, enough for the shortcuts page to show the formula input method's English switch
const STAND_IN = `
(() => {
  let next = 1;
  window.isTauri = true;
  window.__TAURI_INTERNALS__ = {
    metadata: { currentWindow: { label: "main" }, currentWebview: { label: "main", windowLabel: "main" } },
    transformCallback() { return next++; },
    unregisterCallback() {},
    convertFileSrc: (path) => path,
    async invoke(command, args) {
      if (command === "plugin:event|listen") return args.handler;
      if (command === "anywhere_english_input") return true;
      if (command === "anywhere_set_english_input") return null;
      if (command === "anywhere_configure_hotkey") return args.chord ? "set" : "";
      return null;
    },
  };
  window.__TAURI_EVENT_PLUGIN_INTERNALS__ = { unregisterListener() {} };
})();
`;

await withAppBrowser(async ({ baseUrl, client }) => {
  const evaluate = async (expression) => {
    const result = await client.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  await client.send("Page.addScriptToEvaluateOnNewDocument", { source: STAND_IN });
  for (let tries = 0; tries < 300 && !String(await evaluate("location.href")).startsWith(baseUrl); tries += 1) await sleep(50);
  await evaluate(`(() => {
    for (const k of ["visualtex.onboarding.v3.completed", "visualtex.office.macos.first-run.v1.completed", "visualtex.onboarding.macos.desktop.v1.2.0.completed", "visualtex.office.macos.native-first-run.v1.2.0.completed"]) localStorage.setItem(k, "true");
    localStorage.setItem("visualtex.document.tutorial-shown.v1", "1");
  })()`);
  await client.send("Page.reload", { ignoreCache: true });
  for (let t = 0; t < 200 && !(await evaluate(`Boolean(document.querySelector(".settings-toggle"))`)); t += 1) await sleep(50);
  await sleep(500);
  await evaluate(`document.querySelector(".office-first-run-dialog footer .secondary-button")?.click()`);
  await sleep(300);
  await evaluate(`document.querySelector(".settings-toggle").click()`);
  await sleep(500);

  const frame = () => evaluate(`(() => {
    const dialog = document.querySelector(".settings-dialog");
    const box = dialog.getBoundingClientRect();
    return { scrollTop: dialog.scrollTop, headerGap: dialog.querySelector(".dialog-header").getBoundingClientRect().top - box.top,
      footerGap: box.bottom - dialog.querySelector(".dialog-footer").getBoundingClientRect().bottom };
  })()`);

  // a switch row: brought to the page's bottom edge by the page's own scrolling, then clicked where its switch is drawn
  const clickSwitch = async (rowSelector) => {
    const at = await evaluate(`(() => {
      const page = document.querySelector(".settings-page");
      const rows = [...page.querySelectorAll(${JSON.stringify(rowSelector)})];
      const row = rows[rows.length - 1];
      if (!row) return null;
      page.scrollTop += row.getBoundingClientRect().bottom - page.getBoundingClientRect().bottom;
      const input = row.querySelector("input");
      const control = row.querySelector(".switch-control").getBoundingClientRect();
      return { x: control.left + control.width / 2, y: control.top + control.height / 2, checked: input.checked,
        label: row.textContent.trim().slice(0, 30) };
    })()`);
    assert.ok(at, `a row ${rowSelector} on the page`);
    for (const type of ["mousePressed", "mouseReleased"]) await client.send("Input.dispatchMouseEvent", { type, x: at.x, y: at.y, button: "left", clickCount: 1 });
    await sleep(300);
    const after = await evaluate(`(() => { const rows = [...document.querySelectorAll(".settings-page ${rowSelector}")]; return rows[rows.length - 1].querySelector("input").checked; })()`);
    return { ...at, after };
  };

  await client.send("Emulation.setDeviceMetricsOverride", { width: 880, height: 700, deviceScaleFactor: 1, mobile: false });
  await sleep(300);
  for (const [page, tab, row] of [["editor", null, ".switch-row"], ["general", null, ".switch-row"], ["shortcuts", "global", ".anywhere-english-input-row"]]) {
    await evaluate(`document.querySelector('[data-settings-page="${page}"]').click()`);
    await sleep(300);
    if (tab) {
      await evaluate(`document.querySelector('[data-shortcut-tab="${tab}"]')?.click()`);
      await sleep(300);
    }
    const before = await frame();
    assert.deepEqual(before.scrollTop, 0, `${page}: the dialog starts unscrolled`);
    const clicked = await clickSwitch(row);
    const after = await frame();
    console.log(`${page}: "${clicked.label}" ${clicked.checked} -> ${clicked.after}`, JSON.stringify(after));
    assert.notEqual(clicked.after, clicked.checked, `${page}: the click switched "${clicked.label}"`);
    assert.equal(after.scrollTop, 0, `${page}: the dialog's frame did not scroll`);
    assert.ok(Math.abs(after.headerGap) < 2, `${page}: the header stays at the top (${after.headerGap})`);
    assert.ok(Math.abs(after.footerGap) < 2, `${page}: the footer stays at the bottom (${after.footerGap})`);
    await clickSwitch(row); // back as it was
  }
  console.log("settings switches keep the dialog in place: passed");
}, { windowSize: "880,700" });
