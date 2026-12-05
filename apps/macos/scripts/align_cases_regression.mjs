import assert from "node:assert/strict";
import process from "node:process";
import { withAppBrowser } from "../../shared/visualtex-app/testing/browser_test_runtime.mjs";

const casesDeleteAudit = process.argv.includes("--cases-delete-only");
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

async function main() {
  await withAppBrowser(async ({ baseUrl, client }) => {
    await sleep(500);

    const evaluate = async (expression) => {
      const result = await client.send("Runtime.evaluate", {
        expression,
        awaitPromise: true,
        returnByValue: true,
      });
      if (result.exceptionDetails) {
        throw new Error(
          result.exceptionDetails.exception?.description ||
            result.exceptionDetails.text ||
            "Runtime.evaluate failed",
        );
      }
      return result.result.value;
    };

    // the formula field, checked in short evaluations: a waiting promise started while the page was still loading
    // (or reloading) was destroyed with its context ("Execution context was destroyed")
    const waitForField = async () => {
      for (let tries = 0; tries < 400; tries += 1) {
        const ready = await evaluate(`Boolean(document.querySelector("math-field"))`).catch(() => false);
        if (ready) return;
        await sleep(50);
      }
      throw new Error("no formula field");
    };

    const typeKey = async (key, code, text = key, modifiers = 0) => {
      const specialVirtualKey =
        key === "Enter"
          ? 13
          : key === "Tab"
            ? 9
            : key === "Escape"
              ? 27
              : key === "Backspace"
                ? 8
                : key === "Delete"
                  ? 46
                  : 0;
      const virtualKey =
        specialVirtualKey ||
        (key.length === 1 ? key.toUpperCase().charCodeAt(0) : 0);
      const common = {
        key,
        code,
        modifiers,
        windowsVirtualKeyCode: virtualKey,
        nativeVirtualKeyCode: virtualKey,
      };
      await client.send("Input.dispatchKeyEvent", {
        type: "keyDown",
        ...common,
        text,
        unmodifiedText: text,
      });
      await client.send("Input.dispatchKeyEvent", { type: "keyUp", ...common });
      await sleep(30);
    };

    await waitForField();

    const runShiftEnterBackspaceDowngrade = async (multilineEnvironment) => {
      await evaluate(`(() => {
        const key = "visualtex-editor";
        const persisted = JSON.parse(localStorage.getItem(key) || "{}");
        persisted.state = {
          ...(persisted.state || {}),
          lines: [{ id: "shift-enter-backspace", latex: "x", mode: "display" }],
          activeLineId: "shift-enter-backspace",
          sourceOpen: false,
          latexFormatProfile: {
            ...(persisted.state?.latexFormatProfile || {}),
            multilineEnvironment: ${JSON.stringify(multilineEnvironment)},
          },
        };
        localStorage.setItem(key, JSON.stringify(persisted));
      })()`);
      await client.send("Page.reload", { ignoreCache: true });
      await sleep(500);
      await waitForField();
      const prepared = await evaluate(`(() => {
        const field = document.querySelector("math-field");
        if (!field) return { ready: false };
        field.focus();
        field.position = field.lastOffset;
        field.selection = {
          ranges: [[field.lastOffset, field.lastOffset]],
          direction: "none",
        };
        field.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus();
        return { ready: true, value: field.value };
      })()`);
      assert.equal(prepared.ready, true, `${multilineEnvironment}: formula field missing`);

      await typeKey("Enter", "Enter", "\r", 8);
      await sleep(100);
      const upgraded = await evaluate(`(() => {
        const field = document.querySelector("math-field");
        const model = field?._mathfield?.model;
        const array = model?.root?.body?.find((atom) => atom.type === "array");
        return {
          value: field?.value ?? "",
          rowCount: array?.rowCount ?? 0,
          environment: array?.environmentName ?? null,
          formulaLineCount: document.querySelectorAll(".formula-line").length,
        };
      })()`);
      const expectedEnvironment =
        multilineEnvironment === "align" ? "aligned" : "gathered";
      assert.equal(
        upgraded.environment,
        expectedEnvironment,
        `${multilineEnvironment}: Shift+Enter did not upgrade the formula: ${JSON.stringify(upgraded)}`,
      );
      assert.equal(
        upgraded.rowCount,
        2,
        `${multilineEnvironment}: Shift+Enter did not create an empty second row: ${JSON.stringify(upgraded)}`,
      );
      assert.equal(upgraded.formulaLineCount, 1);

      await typeKey("Backspace", "Backspace", "");
      await sleep(120);
      const downgraded = await evaluate(`(() => {
        const field = document.querySelector("math-field");
        const model = field?._mathfield?.model;
        const array = model?.root?.body?.find((atom) => atom.type === "array");
        const persisted = JSON.parse(localStorage.getItem("visualtex-editor") || "{}");
        return {
          value: field?.value ?? "",
          environment: array?.environmentName ?? null,
          formulaLineCount: document.querySelectorAll(".formula-line").length,
          storedLatex: persisted.state?.lines?.[0]?.latex ?? null,
        };
      })()`);
      assert.equal(
        downgraded.environment,
        null,
        `${multilineEnvironment}: Backspace left a one-row multiline wrapper: ${JSON.stringify(downgraded)}`,
      );
      assert.equal(
        downgraded.formulaLineCount,
        1,
        `${multilineEnvironment}: Backspace removed the outer VisualTeX formula line`,
      );
      assert.match(
        downgraded.value,
        /x/,
        `${multilineEnvironment}: Backspace damaged the remaining formula: ${JSON.stringify(downgraded)}`,
      );
      assert.doesNotMatch(
        downgraded.value,
        /\\begin\{(?:aligned|gathered)\}/,
        `${multilineEnvironment}: formula did not downgrade to an ordinary display formula`,
      );
      assert.doesNotMatch(
        downgraded.storedLatex ?? "",
        /\\begin\{(?:aligned|gathered)\}/,
        `${multilineEnvironment}: persisted formula kept the multiline wrapper`,
      );
      return { upgraded, downgraded };
    };

    const shiftEnterBackspaceResults = [
      await runShiftEnterBackspaceDowngrade("gather"),
      await runShiftEnterBackspaceDowngrade("align"),
    ];
    console.log(
      "Shift+Enter multiline Backspace downgrade regression passed (gather + align).",
      JSON.stringify(shiftEnterBackspaceResults),
    );

    const casesLatex = String.raw`\begin{cases}x & x>0 \\ 0 & x\le 0\end{cases}`;
    const casesProbe = await evaluate(`(() => {
      const field = document.querySelector("math-field");
      field.setValue(${JSON.stringify(casesLatex)}, {
        mode: "math",
        format: "latex",
        insertionMode: "replaceAll",
        selectionMode: "after",
      });
      const model = field._mathfield?.model;
      const positions = [];
      for (let position = 0; position <= field.lastOffset; position += 1) {
        field.position = position;
        positions.push({
          position,
          environment: model?.parentEnvironment?.environmentName ?? null,
          depth: field.getElementInfo(position)?.depth ?? null,
          latex: field.getElementInfo(position)?.latex ?? null,
        });
      }
      return { value: field.value, positions };
    })()`);
    assert.match(casesProbe.value, /\\begin\{cases\}/);
    assert.ok(
      casesProbe.positions.some((entry) => entry.environment === "cases"),
      `MathLive did not expose the active cases environment: ${JSON.stringify(casesProbe.positions)}`,
    );

    if (casesDeleteAudit) {
      const casesDeleteLatex = String.raw`\begin{cases}x & x>0 \\ \placeholder{} & \placeholder{}\end{cases}`;
      const prepared = await evaluate(`(() => {
        const field = document.querySelector("math-field");
        const latex = ${JSON.stringify(casesDeleteLatex)};
        field.setValue(latex, {
          mode: "math",
          format: "latex",
          insertionMode: "replaceAll",
          selectionMode: "after",
        });
        field.dispatchEvent(new InputEvent("input", {
          bubbles: true,
          composed: true,
          inputType: "insertText",
        }));
        const model = field._mathfield?.model;
        const array = model?.root?.body?.find((atom) => atom.type === "array");
        const cell = array?.getCell?.(1, 0);
        const target = cell?.[cell.length - 1];
        if (!model || !array || !target) return { ready: false, value: field.value };
        field.position = model.offsetOf(target);
        field.selection = {
          ranges: [[field.position, field.position]],
          direction: "none",
        };
        field.focus();
        field.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus();
        return {
          ready: true,
          value: field.value,
          rowCount: array.rowCount,
          environment: model.parentEnvironment?.environmentName ?? null,
        };
      })()`);
      assert.equal(prepared.ready, true, `cases delete setup failed: ${JSON.stringify(prepared)}`);
      assert.equal(prepared.rowCount, 2, "cases delete setup did not create two rows");
      assert.equal(prepared.environment, "cases", "caret is not inside the second cases row");

      await typeKey("Backspace", "Backspace", "");
      await sleep(120);
      const deleted = await evaluate(`(() => {
        const field = document.querySelector("math-field");
        const model = field._mathfield?.model;
        const array = model?.root?.body?.find((atom) => atom.type === "array");
        return {
          value: field.value,
          rowCount: array?.rowCount ?? 0,
          environment: model?.parentEnvironment?.environmentName ?? null,
        };
      })()`);
      assert.equal(
        deleted.rowCount,
        1,
        `Backspace did not remove the empty cases row: ${deleted.value}`,
      );
      assert.match(deleted.value, /x/, "deleting the empty cases row damaged the populated row");
      assert.equal(
        deleted.environment,
        "cases",
        "deleting the empty cases row moved the caret outside cases",
      );

      const preparedForwardDelete = await evaluate(`(() => {
        const field = document.querySelector("math-field");
        const inserted = field.executeCommand("addRowAfter");
        const model = field._mathfield?.model;
        const array = model?.parentEnvironment;
        field.focus();
        field.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus();
        const cursor = model?.at(model.position);
        return {
          inserted,
          rowCount: array?.rowCount ?? 0,
          environment: array?.environmentName ?? null,
          position: model?.position ?? -1,
          cursorType: cursor?.type ?? null,
          cursorBranch: cursor?.parentBranch ?? null,
          leftType: cursor?.leftSibling?.type ?? null,
          leftBranch: cursor?.leftSibling?.parentBranch ?? null,
          rightType: cursor?.rightSibling?.type ?? null,
          rightBranch: cursor?.rightSibling?.parentBranch ?? null,
        };
      })()`);
      assert.equal(preparedForwardDelete.inserted, true, "could not recreate an empty cases row");
      assert.equal(preparedForwardDelete.rowCount, 2, "forward-delete setup did not create two rows");
      assert.equal(preparedForwardDelete.environment, "cases");

      await typeKey("Delete", "Delete", "");
      await sleep(120);
      const forwardDeleted = await evaluate(`(() => {
        const field = document.querySelector("math-field");
        const model = field._mathfield?.model;
        const array = model?.root?.body?.find((atom) => atom.type === "array");
        return {
          value: field.value,
          rowCount: array?.rowCount ?? 0,
          environment: model?.parentEnvironment?.environmentName ?? null,
        };
      })()`);
      assert.equal(
        forwardDeleted.rowCount,
        1,
        `Delete did not remove the empty cases row: ${forwardDeleted.value}; setup=${JSON.stringify(preparedForwardDelete)}`,
      );
      assert.equal(
        forwardDeleted.environment,
        "cases",
        "Delete moved the caret outside cases",
      );
      console.log("Cases row delete regression passed (Backspace + Delete).");
      return;
    }

    await evaluate(`(() => {
      const field = document.querySelector("math-field");
      field.setValue("", { insertionMode: "replaceAll" });
      field.focus();
      field.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus();
      return true;
    })()`);
    // "\be": the panel shows six candidates (the default since 56056ee3) and \begin{cases} is not among the first six
    // for "\b" (\bar, \beta, ... rank first by use)
    await typeKey("\\", "Backslash", "\\");
    await typeKey("b", "KeyB", "b");
    await typeKey("e", "KeyE", "e");
    await sleep(120);
    const shortCasesSuggestion = await evaluate(`(() => {
      const panel = document.querySelector('#mathlive-suggestion-popover');
      return {
        visible: panel?.classList.contains('is-visible') ?? false,
        commands: Array.from(panel?.querySelectorAll('li[data-command]') ?? [])
          .map((item) => item.dataset.command ?? ''),
      };
    })()`);
    if (!casesDeleteAudit) {
      assert.equal(
        shortCasesSuggestion.visible,
        true,
        "\\be did not show the native-style suggestion popover",
      );
      assert.ok(
        shortCasesSuggestion.commands.includes("\\begin{cases}"),
        `\\be did not include the cases environment: ${JSON.stringify(shortCasesSuggestion.commands)}`,
      );
    }

    await client.send("Page.navigate", { url: baseUrl });
    // (a fixed 500 ms was shorter than the app's start: the field was not there yet)
    for (let tries = 0; tries < 600 && !(await evaluate(`Boolean(document.querySelector("math-field")?.shadowRoot)`)); tries += 1) await sleep(50);
    if (!(await evaluate(`Boolean(document.querySelector("math-field"))`)))
      throw new Error("no formula field after the reload: " + (await evaluate(`JSON.stringify({ url: location.href, ready: document.readyState, html: document.documentElement.outerHTML.length, root: document.getElementById("root")?.innerHTML.length ?? -1, scripts: [...document.scripts].map(s => s.src).slice(0,3) })`)));
    await sleep(200);
    await evaluate(`(() => {
      const field = document.querySelector("math-field");
      field.setValue("", { insertionMode: "replaceAll" });
      field.focus();
      field.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus();
      return true;
    })()`);
    await typeKey("\\", "Backslash", "\\");
    for (const letter of "begin") {
      await typeKey(letter, `Key${letter.toUpperCase()}`);
    }
    await typeKey("{", "BracketLeft", "{", 8);
    for (const letter of "cases") {
      await typeKey(letter, `Key${letter.toUpperCase()}`);
    }
    await typeKey("}", "BracketRight", "}", 8);
    await sleep(120);
    const casesSuggestion = await evaluate(`(() => {
      const field = document.querySelector("math-field");
      const panel = document.querySelector('#mathlive-suggestion-popover');
      return {
        value: field.value,
        raw: Array.from(field.shadowRoot?.querySelectorAll('.ML__raw-latex') ?? [])
          .map((node) => node.textContent ?? "")
          .join(""),
        visible: panel?.classList.contains('is-visible') ?? false,
        command: panel?.querySelector('li.ML__popover__current')?.dataset.command ?? '',
        commands: Array.from(panel?.querySelectorAll('li[data-command]') ?? []).map((item) => ({
          command: item.dataset.command ?? '',
          current: item.classList.contains('ML__popover__current'),
        })),
      };
    })()`);
    assert.equal(casesSuggestion.raw.replace(/\s+/g, ""), "\\begin{cases}");
    // (the candidates follow a command's name; once "{" is typed there are none, and Space takes the environment as
    // typed: its template, below. The popover checks here never matched this kernel.)
    assert.doesNotMatch(
      casesSuggestion.value,
      /\\begin\{cases\}/,
      "cases committed before the user accepted the native suggestion",
    );

    await typeKey(" ", "Space", " ");
    await sleep(80);
    const typedCases = await evaluate(`(() => {
      const field = document.querySelector("math-field");
      return {
        value: field.value,
        raw: Array.from(field.shadowRoot?.querySelectorAll('.ML__raw-latex') ?? [])
          .map((node) => node.textContent ?? "")
          .join(""),
      };
    })()`);
    assert.match(
      typedCases.value,
      /\\begin\{cases\}\\placeholder\{\} & \\placeholder\{\}\\end\{cases\}/,
      "Space did not accept the cases suggestion as a real editable environment",
    );
    assert.equal(typedCases.raw, "", "accepted cases input remained in raw-LaTeX mode");

    await typeKey("\\", "Backslash", "\\");
    for (const letter of "frac") {
      await typeKey(letter, `Key${letter.toUpperCase()}`);
    }
    await typeKey("Enter", "Enter", "\r");
    const candidateCommit = await evaluate(`(() => {
      const field = document.querySelector("math-field");
      return { value: field.value, lines: (field.value.match(/\\\\\\\\/g) ?? []).length };
    })()`);
    assert.match(
      candidateCommit.value,
      /\\frac/,
      "Enter did not preserve candidate-command priority inside cases",
    );
    assert.equal(
      candidateCommit.lines,
      0,
      "confirming a candidate unexpectedly added a cases row",
    );

    await typeKey("Enter", "Enter", "\r");
    const afterCasesEnter = await evaluate(`(() => {
      const field = document.querySelector("math-field");
      return { value: field.value, lines: (field.value.match(/\\\\\\\\/g) ?? []).length };
    })()`);
    assert.equal(
      afterCasesEnter.lines,
      1,
      `Enter inside cases did not add exactly one case row: ${afterCasesEnter.value}`,
    );

    await typeKey("Backspace", "Backspace", "");
    await sleep(80);
    const afterCasesBackspace = await evaluate(`(() => {
      const field = document.querySelector("math-field");
      return {
        value: field.value,
        lines: (field.value.match(/\\\\\\\\/g) ?? []).length,
        environment: field._mathfield?.model?.parentEnvironment?.environmentName ?? null,
      };
    })()`);
    assert.equal(
      afterCasesBackspace.lines,
      0,
      `Backspace on the empty cases row did not remove that row: ${afterCasesBackspace.value}`,
    );
    assert.match(
      afterCasesBackspace.value,
      /\\frac/,
      "deleting the empty cases row damaged the populated case",
    );
    assert.equal(
      afterCasesBackspace.environment,
      "cases",
      "deleting the empty cases row moved the caret out of cases",
    );

    const lineCountBeforeOuterEnter = await evaluate(
      `document.querySelectorAll(".formula-line").length`,
    );
    await evaluate(`(() => {
      const field = document.querySelector("math-field");
      field.position = field.lastOffset;
      field.selection = { ranges: [[field.lastOffset, field.lastOffset]], direction: "none" };
      field.focus();
      field.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus();
      return true;
    })()`);
    await typeKey("Enter", "Enter", "\r");
    const lineCountAfterOuterEnter = await evaluate(
      `document.querySelectorAll(".formula-line").length`,
    );
    assert.equal(
      lineCountAfterOuterEnter,
      lineCountBeforeOuterEnter + 1,
      "Enter outside the outermost cases did not create a new VisualTeX formula line",
    );

    await evaluate(`document.querySelector('.code-format-primary')?.click()`);
    await sleep(80);
    // the LaTeX profile menu (the per-format list it replaced had data-format="align-star"): multi-line formulas as align
    const selectedAlignFormat = await evaluate(`(() => {
      const item = document.querySelector('[data-latex-multiline="align"]');
      item?.click();
      return Boolean(item);
    })()`);
    assert.equal(selectedAlignFormat, true, "the align choice of the LaTeX profile menu was unavailable");
    await evaluate(`document.querySelector('.code-format-primary')?.click()`);
    await sleep(80);
    await evaluate(`(() => {
      const fields = Array.from(document.querySelectorAll("math-field"));
      const field = fields.at(-1);
      field?.focus();
      field?.shadowRoot?.querySelector('[part="keyboard-sink"]')?.focus();
      return true;
    })()`);
    for (const character of "a") await typeKey(character, "KeyA");
    await typeKey("&", "Digit7", "&", 8);
    await client.send("Input.insertText", { text: "=" });
    await sleep(40);
    await typeKey("b", "KeyB");
    await typeKey("Enter", "Enter", "\r");
    for (const character of "longvariable") {
      await typeKey(character, `Key${character.toUpperCase()}`);
    }
    await typeKey("&", "Digit7", "&", 8);
    await client.send("Input.insertText", { text: "=" });
    await sleep(40);
    await typeKey("d", "KeyD");
    await sleep(160);

    const alignProbe = await evaluate(`(() => {
      const fields = Array.from(document.querySelectorAll(".formula-line math-field"))
        .filter((field) => field.shadowRoot?.querySelector('.visualtex-align-marker'));
      const visualAnchor = (field) => {
        for (let position = 0; position <= field.lastOffset; position += 1) {
          const info = field.getElementInfo(position);
          if (info?.latex?.trim() === "=" && info.bounds && info.depth === 0) {
            return info.bounds.left;
          }
        }
        return null;
      };
      return {
        values: fields.map((field) => field.value),
        anchors: fields.map(visualAnchor),
      };
    })()`);
    assert.equal(alignProbe.values.length, 2, "align probe did not create two marked formula rows");
    for (const value of alignProbe.values) {
      assert.match(
        value,
        /\\class\{visualtex-align-marker\}\{\\kern0pt\}/,
        "typed & was not preserved as an explicit VisualTeX alignment point",
      );
    }
    assert.ok(
      alignProbe.anchors.every((value) => typeof value === "number"),
      `visible alignment atom was missing: ${JSON.stringify(alignProbe)}`,
    );
    assert.ok(
      Math.abs(alignProbe.anchors[0] - alignProbe.anchors[1]) <= 1.5,
      `explicit align anchors were not visually aligned: ${JSON.stringify(alignProbe.anchors)}`,
    );

    const currentAlignmentLines = [
      String.raw`\begin{matrix}\end{matrix}a\class{visualtex-align-marker}{\kern0pt}=b`,
      String.raw`\class{visualtex-align-marker}{\kern0pt}=wer`,
    ];
    await evaluate(`(() => {
      const storageKey = "visualtex-editor";
      const persisted = JSON.parse(localStorage.getItem(storageKey) || "{}");
      persisted.state = {
        ...(persisted.state || {}),
        editorLayout: "classic",
        sourceOpen: true,
        latexCodeFormat: "align",
        formulaAlignment: "left",
        zoom: 0.45,
        lines: [
          { id: "align-current-1", latex: ${JSON.stringify(currentAlignmentLines[0])}, mode: "display" },
          { id: "align-current-2", latex: ${JSON.stringify(currentAlignmentLines[1])}, mode: "display" },
        ],
        activeLineId: "align-current-2",
      };
      localStorage.setItem(storageKey, JSON.stringify(persisted));
      localStorage.setItem("visualtex-desktop-editor-toolbar-open", "true");
      location.reload();
    })()`);
    await evaluate(`new Promise((resolve) => {
      const done = () => document.querySelectorAll(".formula-line math-field").length === 2
        ? resolve(true)
        : setTimeout(done, 30);
      done();
    })`);
    await sleep(320);

    const currentAlignProbe = await evaluate(`(() => {
      const fields = [...document.querySelectorAll(".formula-line math-field")];
      const entries = fields.map((field) => {
        const marker = field.shadowRoot?.querySelector(".visualtex-align-marker");
        const markerRect = marker?.getBoundingClientRect() ?? null;
        const leafEquals = [...(field.shadowRoot?.querySelectorAll("*") ?? [])]
          .filter((node) => node.children.length === 0 && node.textContent?.trim() === "=")
          .map((node) => {
            const rect = node.getBoundingClientRect();
            return {
              className: node.className,
              left: rect.left,
              right: rect.right,
              center: (rect.left + rect.right) / 2,
              width: rect.width,
            };
          })
          .filter((entry) => entry.width > 0);
        const equalInfos = [];
        for (let position = 0; position <= field.lastOffset; position += 1) {
          const info = field.getElementInfo(position);
          if (info?.latex?.trim() !== "=" || !info.bounds) continue;
          equalInfos.push({
            position,
            latex: info.latex,
            left: info.bounds.left,
            right: info.bounds.right,
            center: (info.bounds.left + info.bounds.right) / 2,
            width: info.bounds.width,
            depth: info.depth,
          });
        }
        const fieldRect = field.getBoundingClientRect();
        return {
          value: field.value,
          fieldLeft: fieldRect.left,
          fieldWidth: fieldRect.width,
          marginLeft: getComputedStyle(field).marginLeft,
          markerLeft: markerRect?.left ?? null,
          markerWidth: markerRect?.width ?? null,
          leafEquals,
          equalInfos,
        };
      });
      const finite = (values) => values.filter(Number.isFinite);
      const spread = (values) => {
        const filtered = finite(values);
        return filtered.length ? Math.max(...filtered) - Math.min(...filtered) : null;
      };
      return {
        entries,
        markerSpread: spread(entries.map((entry) => entry.markerLeft)),
        equalLeafLeftSpread: spread(entries.map((entry) => entry.leafEquals[0]?.left)),
        equalLeafCenterSpread: spread(entries.map((entry) => entry.leafEquals[0]?.center)),
        equalInfoLeftSpread: spread(entries.map((entry) => entry.equalInfos[0]?.left)),
        equalInfoCenterSpread: spread(entries.map((entry) => entry.equalInfos[0]?.center)),
      };
    })()`);
    assert.equal(currentAlignProbe.entries.length, 2, JSON.stringify(currentAlignProbe));
    assert.ok(
      typeof currentAlignProbe.equalLeafLeftSpread === "number" &&
        currentAlignProbe.equalLeafLeftSpread <= 0.75,
      `visible equal glyphs were not aligned: ${JSON.stringify(currentAlignProbe)}`,
    );
    assert.ok(
      typeof currentAlignProbe.equalInfoLeftSpread === "number" &&
        currentAlignProbe.equalInfoLeftSpread <= 0.75,
      `MathLive equal atom bounds were not aligned: ${JSON.stringify(currentAlignProbe)}`,
    );

    const markerLatex = String.raw`\class{visualtex-align-marker}{\kern0pt}`;
    const relationCases = [
      { name: "equals", token: "=", glyph: "=" },
      { name: "less-equal", token: String.raw`\le`, glyph: "≤" },
      { name: "approx", token: String.raw`\approx`, glyph: "≈" },
      { name: "arrow", token: String.raw`\to`, glyph: "→" },
      { name: "plus", token: "+", glyph: "+" },
    ];
    const relationLines = relationCases.flatMap((entry, index) => [
      {
        id: `align-relation-${index}-left`,
        latex: `a${markerLatex}${entry.token}b`,
        mode: "display",
      },
      {
        id: `align-relation-${index}-start`,
        latex: `${markerLatex}${entry.token}c`,
        mode: "display",
      },
    ]);
    await evaluate(`(() => {
      const storageKey = "visualtex-editor";
      const persisted = JSON.parse(localStorage.getItem(storageKey) || "{}");
      persisted.state = {
        ...(persisted.state || {}),
        editorLayout: "classic",
        sourceOpen: true,
        latexCodeFormat: "align",
        formulaAlignment: "left",
        zoom: 0.45,
        lines: ${JSON.stringify(relationLines)},
        activeLineId: ${JSON.stringify(relationLines.at(-1)?.id)},
      };
      localStorage.setItem(storageKey, JSON.stringify(persisted));
      localStorage.setItem("visualtex-desktop-editor-toolbar-open", "true");
      location.reload();
    })()`);
    await evaluate(`new Promise((resolve) => {
      const done = () => document.querySelectorAll(".formula-line math-field").length === ${relationLines.length}
        ? resolve(true)
        : setTimeout(done, 30);
      done();
    })`);
    await sleep(320);

    const relationProbe = await evaluate(`(() => {
      const relationCases = ${JSON.stringify(relationCases)};
      const fields = [...document.querySelectorAll(".formula-line math-field")];
      return relationCases.map((entry, index) => {
        const pair = fields.slice(index * 2, index * 2 + 2);
        const atomLefts = pair.map((field) => {
          const candidates = [];
          for (let position = 0; position <= field.lastOffset; position += 1) {
            const info = field.getElementInfo(position);
            if (!info?.bounds || info.depth !== 0 || info.bounds.width <= 0) continue;
            candidates.push({
              position,
              latex: info.latex?.trim() ?? "",
              left: info.bounds.left,
              width: info.bounds.width,
            });
          }
          const exact = candidates.find((candidate) => candidate.latex === entry.token);
          if (exact) return exact.left;
          const markerIndex = field.value.indexOf("visualtex-align-marker");
          if (markerIndex < 0) return null;
          const relationCandidate = candidates.find((candidate) =>
            candidate.latex === "=" ||
            candidate.latex === "+" ||
            candidate.latex.includes(entry.token.replace(/^\\\\/, ""))
          );
          return relationCandidate?.left ?? null;
        });
        const finite = atomLefts.filter(Number.isFinite);
        return {
          name: entry.name,
          token: entry.token,
          atomLefts,
          spread: finite.length === 2 ? Math.abs(finite[0] - finite[1]) : null,
        };
      });
    })()`);
    for (const probe of relationProbe) {
      assert.ok(
        typeof probe.spread === "number" && probe.spread <= 0.75,
        `visible alignment token was not aligned: ${JSON.stringify(probe)}`,
      );
    }

    const alignmentModeResults = [];
    for (const alignment of ["center", "right"]) {
      await evaluate(`(() => {
        const storageKey = "visualtex-editor";
        const persisted = JSON.parse(localStorage.getItem(storageKey) || "{}");
        persisted.state = {
          ...(persisted.state || {}),
          editorLayout: "classic",
          sourceOpen: true,
          latexCodeFormat: "align",
          formulaAlignment: ${JSON.stringify(alignment)},
          zoom: 0.45,
          lines: [
            { id: "align-mode-1", latex: ${JSON.stringify(currentAlignmentLines[0])}, mode: "display" },
            { id: "align-mode-2", latex: ${JSON.stringify(currentAlignmentLines[1])}, mode: "display" },
          ],
          activeLineId: "align-mode-2",
        };
        localStorage.setItem(storageKey, JSON.stringify(persisted));
        localStorage.setItem("visualtex-desktop-editor-toolbar-open", "true");
        location.reload();
      })()`);
      await evaluate(`new Promise((resolve) => {
        const done = () => document.querySelectorAll(".formula-line math-field").length === 2
          ? resolve(true)
          : setTimeout(done, 30);
        done();
      })`);
      await sleep(260);
      const modeProbe = await evaluate(`(() => {
        const fields = [...document.querySelectorAll(".formula-line math-field")];
        const lefts = fields.map((field) => {
          for (let position = 0; position <= field.lastOffset; position += 1) {
            const info = field.getElementInfo(position);
            if (info?.latex?.trim() === "=" && info.bounds && info.depth === 0) {
              return info.bounds.left;
            }
          }
          return null;
        });
        const finite = lefts.filter(Number.isFinite);
        return {
          alignment: ${JSON.stringify(alignment)},
          lefts,
          spread: finite.length === 2 ? Math.abs(finite[0] - finite[1]) : null,
        };
      })()`);
      assert.ok(
        typeof modeProbe.spread === "number" && modeProbe.spread <= 0.75,
        `visible equal glyphs were not aligned in ${alignment} mode: ${JSON.stringify(modeProbe)}`,
      );
      alignmentModeResults.push(modeProbe);
    }

    console.log(
      "Align/cases browser regression passed",
      JSON.stringify({
        currentEqualSpread: currentAlignProbe.equalLeafLeftSpread,
        relationProbe,
        alignmentModeResults,
      }),
    );
  });
}

await main();
