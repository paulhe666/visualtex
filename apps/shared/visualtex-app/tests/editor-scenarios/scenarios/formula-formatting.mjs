// The formula formatting buttons (2026-11-27: eight became four): bold and italic on the selection, Ctrl+click
// (Command+click on macOS) for bold / italic mode (what is typed next); the format brush (a click paints the next
// mouse selection once, Ctrl+click keeps painting until Escape); the font color (on the selection when there is one,
// else on what is typed next; "Automatic" removes it).

export const names = ["formula-formatting"];

// the app's primary modifier (Command in the macOS app, run from apps/macos; Ctrl in the Windows app)
const PRIMARY = /[\\/]macos$/.test(process.cwd()) ? 4 : 2;

export async function run({ clearField, client, clickSelectorWithPointer, evaluate, key, sleep, typeText, waitForEvaluation }) {
  await waitForEvaluation(`(() => ({
        ready: [
          '[data-formula-bold]',
          '[data-formula-italic]',
          '[data-formula-format-brush]',
          '[data-formula-font-color]',
        ].every((selector) => {
          const button = document.querySelector(selector);
          if (!(button instanceof HTMLElement)) return false;
          const rect = button.getBoundingClientRect();
          return rect.width > 0 && rect.height > 0;
        }),
      }))()`, "desktop formula formatting controls");

  const dispatchFormattingToggle = async (selector) => {
    await evaluate(`(() => {
          const field = document.querySelector('math-field');
          if (!field) return false;
          field.focus();
          field.selection = {
            ranges: [[0, field.lastOffset]],
            direction: 'forward',
          };
          return true;
        })()`);
    await clickSelectorWithPointer(selector);
    await sleep(100);
  };

  const setFormattingValue = async (latex) => {
    const encodedLatex = JSON.stringify(latex);
    await evaluate(`(() => {
          const field = document.querySelector('math-field');
          if (!field) return false;
          field.setValue(${encodedLatex}, {
            mode: 'math',
            format: 'latex',
            insertionMode: 'replaceAll',
            selectionMode: 'after',
            silenceNotifications: true,
          });
          field.focus();
          return true;
        })()`);
    await sleep(60);
  };

  const readFormattingValue = () => evaluate(`(() => {
        const field = document.querySelector('math-field');
        return field?.value?.replace(/\\s+/g, '') ?? '';
      })()`);

  const selectAll = () => evaluate(`(() => {
        const field = document.querySelector('math-field');
        field.focus();
        field.selection = { ranges: [[0, field.lastOffset]], direction: 'forward' };
        return true;
      })()`);
  const focusEnd = async () => {
    await evaluate(`(() => {
          const field = document.querySelector('math-field');
          field.focus();
          field.position = field.lastOffset;
          field.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus({ preventScroll: true });
          return true;
        })()`);
    await sleep(60);
  };
  const clickWithModifier = async (selector, modifiers) => {
    const at = await evaluate(`(() => { const r = document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; })()`);
    for (const type of ["mousePressed", "mouseReleased"]) {
      await client.send("Input.dispatchMouseEvent", { type, x: at.x, y: at.y, button: "left", buttons: type === "mousePressed" ? 1 : 0, clickCount: 1, modifiers });
    }
    await sleep(120);
  };
  // a mouse selection over one glyph of the formula
  const dragOverGlyph = async (latex) => {
    const box = await evaluate(`(() => {
          const field = document.querySelector('math-field');
          for (let i = 1; i <= field.lastOffset; i += 1) {
            const info = field.getElementInfo(i);
            if (info?.latex === ${JSON.stringify(latex)} && info.bounds) {
              const b = info.bounds;
              return { left: b.left + 1, right: b.right - 1, y: (b.top + b.bottom) / 2 };
            }
          }
          return null;
        })()`);
    if (!box) throw new Error('no glyph ' + latex);
    await sleep(600);
    await client.send("Input.dispatchMouseEvent", { type: "mousePressed", x: box.left, y: box.y, button: "left", buttons: 1, clickCount: 1 });
    await client.send("Input.dispatchMouseEvent", { type: "mouseMoved", x: box.right, y: box.y, button: "left", buttons: 1 });
    await client.send("Input.dispatchMouseEvent", { type: "mouseReleased", x: box.right, y: box.y, button: "left", buttons: 0, clickCount: 1 });
    await sleep(120);
  };

  await setFormattingValue('abc');
  await dispatchFormattingToggle('[data-formula-bold]');
  const boldApplied = await readFormattingValue();
  // bold keeps the letters' own (default italic) slant: symbol-wide \bm (editing core, 2026-11-01)
  if (boldApplied !== String.raw`\bm{abc}`) {
    throw new Error(`Bold toggle must keep default math italic as \\bm; received ${boldApplied}`);
  }
  await dispatchFormattingToggle('[data-formula-bold]');
  const boldRemoved = await readFormattingValue();
  if (boldRemoved !== 'abc') {
    throw new Error(`Second bold toggle must restore ordinary math; received ${boldRemoved}`);
  }

  await setFormattingValue('xyz');
  await dispatchFormattingToggle('[data-formula-italic]');
  const uprightApplied = await readFormattingValue();
  if (uprightApplied !== String.raw`\mathrm{xyz}`) {
    throw new Error(`Italic toggle must switch default math italic to \\mathrm; received ${uprightApplied}`);
  }
  await dispatchFormattingToggle('[data-formula-italic]');
  const italicRestored = await readFormattingValue();
  if (italicRestored !== 'xyz') {
    throw new Error(`Second italic toggle must restore default math italic; received ${italicRestored}`);
  }

  await setFormattingValue(String.raw`\mathbf{q}`);
  await dispatchFormattingToggle('[data-formula-italic]');
  const boldItalicApplied = await readFormattingValue();
  // bold italic on a letter whose own slant is italic is the symbol-wide \bm
  if (boldItalicApplied !== String.raw`\bm{q}`) {
    throw new Error(`Italic toggle must keep bold, written \\bm; received ${boldItalicApplied}`);
  }
  await dispatchFormattingToggle('[data-formula-italic]');
  const boldUprightRestored = await readFormattingValue();
  if (boldUprightRestored !== String.raw`\mathbf{q}`) {
    throw new Error(`Second italic toggle must restore \\mathbf; received ${boldUprightRestored}`);
  }

  const selectionBold = {
    applied: boldApplied,
    removed: boldRemoved,
  };
  const selectionItalic = {
    upright: uprightApplied,
    restored: italicRestored,
    boldItalic: boldItalicApplied,
    boldRestored: boldUprightRestored,
  };

  await setFormattingValue(String.raw`\Delta`);
  await dispatchFormattingToggle('[data-formula-bold]');
  const uppercaseGreekBold = await readFormattingValue();
  // \bm keeps the symbol's own upright shape
  if (uppercaseGreekBold !== String.raw`\bm{\Delta}`) {
    throw new Error(`Uppercase Greek bold must stay upright: ${uppercaseGreekBold}`);
  }
  await dispatchFormattingToggle('[data-formula-bold]');
  const uppercaseGreekBoldRestored = await readFormattingValue();
  if (uppercaseGreekBoldRestored !== String.raw`\Delta`) {
    throw new Error(`Uppercase Greek bold toggle did not restore default upright form: ${uppercaseGreekBoldRestored}`);
  }
  await dispatchFormattingToggle('[data-formula-italic]');
  const uppercaseGreekItalic = await readFormattingValue();
  if (uppercaseGreekItalic !== String.raw`\mathit{\Delta}`) {
    throw new Error(`Uppercase Greek italic toggle must visibly italicize: ${uppercaseGreekItalic}`);
  }
  await dispatchFormattingToggle('[data-formula-italic]');
  const uppercaseGreekItalicRestored = await readFormattingValue();
  if (uppercaseGreekItalicRestored !== String.raw`\Delta`) {
    throw new Error(`Uppercase Greek italic toggle did not restore default upright form: ${uppercaseGreekItalicRestored}`);
  }
  const uppercaseGreekFormatting = {
    bold: uppercaseGreekBold,
    boldRestored: uppercaseGreekBoldRestored,
    italic: uppercaseGreekItalic,
    italicRestored: uppercaseGreekItalicRestored,
  };

  // F01: coloring a keyboard-selected superscript must color the script
  // content itself (not the glyph-less ^ attachment), and Escape must
  // never turn the selection into a raw LaTeX group that drops it.
  await setFormattingValue('E=mc^2');
  await key('ArrowLeft', 'ArrowLeft', 37);
  await key('End', 'End', 35);
  // Shift+ArrowLeft from the end selects the superscript (every press
  // changes the selection: the next one would take the base too).
  await key('ArrowLeft', 'ArrowLeft', 37, 8);
  const scriptSelected = await evaluate(`(() => {
        const field = document.querySelector('math-field');
        const [start, end] = field.selection.ranges[0];
        return field.getValue(Math.min(start, end), Math.max(start, end), 'latex');
      })()`);
  if (scriptSelected !== '^2') {
    throw new Error(`Superscript selection setup changed: ${scriptSelected}`);
  }
  await clickSelectorWithPointer('[data-formula-font-color]');
  await clickSelectorWithPointer('[data-formula-color="#111827"]');
  await sleep(100);
  const scriptColored = await readFormattingValue();
  if (scriptColored !== String.raw`E=mc^{\textcolor{#111827}{2}}`) {
    throw new Error(`Superscript color must wrap the script content: ${scriptColored}`);
  }
  await evaluate(`(() => {
        const field = document.querySelector('math-field');
        field.focus();
        field.selection = { ranges: [[4, field.lastOffset]], direction: 'backward' };
        return true;
      })()`);
  await key('Escape', 'Escape', 27);
  await sleep(100);
  const scriptAfterEscape = await readFormattingValue();
  if (scriptAfterEscape !== scriptColored) {
    throw new Error(`Escape on a selection must not change the formula: ${scriptAfterEscape}`);
  }
  await typeText('x');
  const scriptAfterTyping = await readFormattingValue();
  if (scriptAfterTyping !== String.raw`E=mc^{\textcolor{#111827}{2}}x`) {
    throw new Error(`Typing after Escape must stay outside the colored script: ${scriptAfterTyping}`);
  }
  const scriptColor = { colored: scriptColored, afterEscape: scriptAfterEscape, afterTyping: scriptAfterTyping };

  await setFormattingValue('abc');
  await evaluate(`(() => {
        const field = document.querySelector('math-field');
        if (!field) return false;
        field.focus();
        field.selection = { ranges: [[0, field.lastOffset]], direction: 'forward' };
        return true;
      })()`);
  await clickSelectorWithPointer('[data-formula-font-color]');
  const compactColorPopover = await waitForEvaluation(`(() => {
        const popover = document.querySelector('[data-formula-color-popover="color"]');
        const presets = popover?.querySelector('.formula-color-presets');
        const custom = popover?.querySelector('.formula-custom-colors-panel');
        if (!(popover instanceof HTMLElement) || !(presets instanceof HTMLElement) || !(custom instanceof HTMLElement)) {
          return { ready: false };
        }
        const rect = popover.getBoundingClientRect();
        const presetRect = presets.getBoundingClientRect();
        const customRect = custom.getBoundingClientRect();
        return {
          ready: rect.width <= 200 && customRect.top >= presetRect.bottom - 1,
          width: rect.width,
          presetBottom: presetRect.bottom,
          customTop: customRect.top,
        };
      })()`, 'compact formula color popover');
  if (compactColorPopover.width > 200) {
    throw new Error(`Formula color popover is still oversized: ${JSON.stringify(compactColorPopover)}`);
  }
  await clickSelectorWithPointer('[data-formula-color="#111827"]');
  await sleep(100);
  const textColorApplied = await readFormattingValue();
  if (!textColorApplied.includes('111827') || !textColorApplied.includes('abc')) {
    throw new Error(`Formula text color was not applied to the selected content: ${textColorApplied}`);
  }

  // "Automatic" removes the color from the selection
  await setFormattingValue(String.raw`\textcolor{#dc2626}{xyz}`);
  await selectAll();
  await clickSelectorWithPointer('[data-formula-font-color]');
  await clickSelectorWithPointer('[data-formula-color-automatic]');
  await sleep(100);
  const colorRemoved = await readFormattingValue();
  if (colorRemoved !== 'xyz') throw new Error(`Automatic must remove the selection's color: ${colorRemoved}`);

  // with nothing selected the color is the one of what is typed next; Automatic ends it
  await setFormattingValue('a');
  await clickSelectorWithPointer('[data-formula-font-color]');
  await clickSelectorWithPointer('[data-formula-color="#dc2626"]');
  await sleep(100);
  const typingColorOn = await evaluate(`document.querySelector('[data-formula-font-color]').dataset.formulaFontColor`);
  await focusEnd();
  await typeText('b');
  await clickSelectorWithPointer('[data-formula-font-color]');
  await clickSelectorWithPointer('[data-formula-color-automatic]');
  await sleep(100);
  await focusEnd();
  await typeText('c');
  const typingColor = await readFormattingValue();
  if (typingColorOn !== 'typing' || !/^a\\textcolor\{#dc2626\}\{b\}c$/.test(typingColor)) {
    throw new Error(`Font color without a selection must color what is typed next until Automatic: ${typingColorOn} ${typingColor}`);
  }

  const selectionColors = {
    text: textColorApplied,
    removed: colorRemoved,
    typing: typingColor,
    popover: compactColorPopover,
  };

  // bold mode: Ctrl+click (Command+click) on Bold; a plain click with nothing selected ends it
  await setFormattingValue('a');
  await focusEnd();
  await clickWithModifier('[data-formula-bold]', PRIMARY);
  const boldModeOn = await evaluate(`document.querySelector('[data-formula-bold]').getAttribute('aria-pressed')`);
  await focusEnd();
  await typeText('b');
  await clickSelectorWithPointer('[data-formula-bold]');
  const boldModeOff = await evaluate(`document.querySelector('[data-formula-bold]').getAttribute('aria-pressed')`);
  await focusEnd();
  await typeText('c');
  const boldMode = await readFormattingValue();
  if (boldModeOn !== 'true' || boldModeOff !== 'false' || boldMode !== String.raw`a\bm{b}c`) {
    throw new Error(`Bold mode must make only what is typed while it is on bold: ${boldModeOn} ${boldModeOff} ${boldMode}`);
  }

  // the format brush: a click takes the selection's format and paints the next mouse selection once
  await setFormattingValue(String.raw`\textcolor{#dc2626}{\bm{a}}bc`);
  await evaluate(`(() => { const f = document.querySelector('math-field'); f.focus(); f.selection = { ranges: [[0, 1]], direction: 'forward' }; return true; })()`);
  await clickSelectorWithPointer('[data-formula-format-brush]');
  const brushArmed = await evaluate(`document.querySelector('[data-formula-format-brush]').dataset.formulaFormatBrush`);
  await dragOverGlyph('b');
  await sleep(150);
  const brushOnce = await readFormattingValue();
  const brushAfterOnce = await evaluate(`document.querySelector('[data-formula-format-brush]').dataset.formulaFormatBrush`);
  if (brushArmed !== 'once' || brushAfterOnce !== '' || !/\\textcolor\{#dc2626\}\{\\bm\{a\}\}\\textcolor\{#dc2626\}\{\\bm\{b\}\}c|\\textcolor\{#dc2626\}\{\\bm\{ab\}\}c/.test(brushOnce)) {
    throw new Error(`The brush must paint bold and color on the next selection once: ${brushArmed} ${brushAfterOnce} ${brushOnce}`);
  }
  // brush mode keeps painting until Escape
  await evaluate(`(() => { const f = document.querySelector('math-field'); f.focus(); f.selection = { ranges: [[0, 1]], direction: 'forward' }; return true; })()`);
  await clickWithModifier('[data-formula-format-brush]', PRIMARY);
  await dragOverGlyph('c');
  await sleep(150);
  const brushSticky = await evaluate(`document.querySelector('[data-formula-format-brush]').dataset.formulaFormatBrush`);
  await key('Escape', 'Escape', 27);
  await sleep(80);
  const brushDown = await evaluate(`document.querySelector('[data-formula-format-brush]').dataset.formulaFormatBrush`);
  const brushMode = await readFormattingValue();
  if (brushSticky !== 'sticky' || brushDown !== '' || !/\\bm\{[abc]*c\}/.test(brushMode)) {
    throw new Error(`Brush mode must stay on after painting and go down on Escape: ${brushSticky} ${brushDown} ${brushMode}`);
  }
  const formatBrush = { once: brushOnce, mode: brushMode };

  await clearField();
  await typeText("abc");
  await key("Enter", "Enter", 13);
  await waitForEvaluation(`(() => ({
        ready: document.querySelectorAll("math-field").length === 2,
      }))()`, "two formula rows for stale selection isolation");
  await typeText("xyz");
  await evaluate(`(() => {
        const fields = [...document.querySelectorAll("math-field")];
        const first = fields[0];
        const second = fields[1];
        if (!first || !second) return false;
        first.selection = { ranges: [[0, first.lastOffset]], direction: "forward" };
        second.focus();
        second.selection = { ranges: [[0, second.lastOffset]], direction: "forward" };
        second.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus({ preventScroll: true });
        return true;
      })()`);
  await sleep(80);
  await clickSelectorWithPointer('[data-formula-bold]');
  const staleSelectionIsolation = await waitForEvaluation(`(() => {
        const fields = [...document.querySelectorAll("math-field")];
        const values = fields.map((field) => field.value.replace(/\s+/g, ""));
        return {
          ready:
            values.length === 2 &&
            values[0] === "abc" &&
            values[1] === "\\\\bm{xyz}",
          values,
          activeIndex: fields.findIndex((field) => field.hasFocus()),
        };
      })()`, "formatting ignores stale selection in an inactive formula row");
  await clickSelectorWithPointer('button[aria-label="撤销"]');
  const staleSelectionUndo = await waitForEvaluation(`(() => {
        const values = [...document.querySelectorAll("math-field")].map((field) =>
          field.value.replace(/\s+/g, ""),
        );
        return { ready: values.length === 2 && values[0] === "abc" && values[1] === "xyz", values };
      })()`, "undo restores only the actively formatted formula row");
  await clickSelectorWithPointer('button[aria-label="重做"]');
  const staleSelectionRedo = await waitForEvaluation(`(() => {
        const values = [...document.querySelectorAll("math-field")].map((field) =>
          field.value.replace(/\s+/g, ""),
        );
        return { ready: values.length === 2 && values[0] === "abc" && values[1] === "\\\\bm{xyz}", values };
      })()`, "redo reapplies formatting only to the active formula row");

  console.log(JSON.stringify({
    selectionBold,
    selectionItalic,
    uppercaseGreekFormatting,
    scriptColor,
    selectionColors,
    boldMode,
    formatBrush,
    staleSelectionIsolation,
    staleSelectionUndo,
    staleSelectionRedo,
  }, null, 2));
  console.log("Targeted desktop formula formatting regression passed");
  return;
}
