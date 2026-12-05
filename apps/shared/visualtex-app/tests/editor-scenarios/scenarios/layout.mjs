// the header's order (category buttons, no loose actions) and the matrix size picker

export const names = ["layout"];

export async function run({ client, evaluate, waitForEvaluation }) {
  // 2026-11-27 header: [≡] [公式|文档] [title] … [↶][↷] [识别▾] [视图▾] [− % +] [⚙]; no loose file, export,
  // history, OCR or preference buttons
  const header = await waitForEvaluation(`(() => {
      const actions = document.querySelector(".app-header .header-actions");
      const seen = (selector) => {
        const node = actions?.querySelector(selector);
        const rect = node?.getBoundingClientRect();
        return rect && rect.width > 0 ? Math.round(rect.left) : null;
      };
      const order = {
        undo: seen(".edit-actions"),
        recognize: seen('[data-header-menu="recognize"]'),
        view: seen('[data-header-menu="view"]'),
        zoom: seen(".canvas-controls"),
        settings: seen(".settings-toggle"),
      };
      const loose = [
        ".file-actions", ".workspace-action", ".workspace-export-trigger", ".input-behavior-menu",
        "[data-quick-ocr-button]", "[data-silent-ocr-toggle]", ".canvas-ocr-model", ".code-format-control",
        "[data-keypad-mode-toggle]",
      ].filter((selector) => document.querySelector(".app-header " + selector));
      const values = Object.values(order);
      return {
        ready: values.every((value) => value !== null),
        order,
        loose,
        ordered: values.every((value, index) => index === 0 || value > values[index - 1]),
        overflow: (actions?.scrollWidth ?? 0) - (actions?.clientWidth ?? 0),
      };
    })()`, "header category buttons");
  if (!header.ordered || header.loose.length > 0 || header.overflow > 1) {
    throw new Error(`Incorrect header layout: ${JSON.stringify(header)}`);
  }

  await evaluate(`document.querySelector('button[data-category="matrix"]').click()`);
  const gridState = await waitForEvaluation(`(() => ({
      // the 5×5 picker of the shared toolbar (Windows since 2026-10-14)
      ready: document.querySelectorAll(".matrix-size-cell").length === 25,
      cellCount: document.querySelectorAll(".matrix-size-cell").length,
    }))()`, "5 by 5 matrix grid");

  const matrixHoverPoint = await evaluate(`(() => {
      const cell = document.querySelector('.matrix-size-cell[data-matrix-rows="3"][data-matrix-columns="4"]');
      const rect = cell?.getBoundingClientRect();
      return rect
        ? { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 }
        : null;
    })()`);
  if (!matrixHoverPoint) throw new Error("Missing 3×4 matrix cell");
  await client.send("Input.dispatchMouseEvent", {
    type: "mouseMoved",
    x: Math.max(1, matrixHoverPoint.x - 30),
    y: matrixHoverPoint.y,
  });
  await client.send("Input.dispatchMouseEvent", {
    type: "mouseMoved",
    x: matrixHoverPoint.x,
    y: matrixHoverPoint.y,
  });
  await evaluate(`(() => {
      const cell = document.querySelector('.matrix-size-cell[data-matrix-rows="3"][data-matrix-columns="4"]');
      cell?.dispatchEvent(new PointerEvent("pointerover", {
        bubbles: true,
        composed: true,
        pointerId: 1,
        pointerType: "mouse",
        isPrimary: true,
      }));
      return true;
    })()`);
  const hoverState = await waitForEvaluation(`(() => ({
      ready:
        document.querySelector(".matrix-size-badge")?.textContent?.replace(/\\s+/g, " ").trim() === "3 × 4" &&
        document.querySelectorAll(".matrix-size-cell.is-previewed").length === 12,
      badge: document.querySelector(".matrix-size-badge")?.textContent?.replace(/\\s+/g, " ").trim() ?? "",
      previewedCount: document.querySelectorAll(".matrix-size-cell.is-previewed").length,
    }))()`, "matrix hover preview");

  await evaluate(`document.querySelector('.matrix-size-cell[data-matrix-rows="3"][data-matrix-columns="4"]').click()`);
  const selectedState = await waitForEvaluation(`(() => ({
      ready:
        document.querySelector('.matrix-size-cell[data-matrix-rows="3"][data-matrix-columns="4"]')?.classList.contains("is-selected-corner") &&
        document.querySelector(".matrix-insert-button")?.textContent?.includes("3 × 4"),
      selectedCorner: document.querySelector('.matrix-size-cell[data-matrix-rows="3"][data-matrix-columns="4"]')?.classList.contains("is-selected-corner") ?? false,
      insertLabel: document.querySelector(".matrix-insert-button")?.textContent ?? "",
    }))()`, "matrix selection");

  await evaluate(`document.querySelector(".matrix-insert-button").click()`);
  const insertionState = await waitForEvaluation(`(() => {
      const field = document.querySelector(".formula-line.is-active math-field");
      const value = field?.value ?? "";
      const body = value.match(/\\\\begin\\{bmatrix\\}([\\s\\S]*?)\\\\end\\{bmatrix\\}/)?.[1] ?? "";
      const root = field?.shadowRoot;
      const symbol = field?.placeholderSymbol || "▢";
      const placeholders = [...(root?.querySelectorAll(
        ".visualtex-structural-placeholder",
      ) ?? [])];
      const rawLeaves = [...(root?.querySelectorAll("[data-atom-id]") ?? [])]
        .filter(
          (node) =>
            (node.textContent || "").trim() === symbol &&
            !node.querySelector("[data-atom-id]") &&
            !node.classList.contains("visualtex-structural-placeholder"),
        );
      return {
        ready:
          value.includes("\\\\begin{bmatrix}") &&
          body.split(/\\\\\\\\/).length === 3 &&
          body.split(/\\\\\\\\/).every((row) => row.split("&").length === 4) &&
          placeholders.length === 12 &&
          rawLeaves.length === 0,
        value,
        placeholderCount: placeholders.length,
        rawPlaceholderCount: rawLeaves.length,
        placeholderClasses: [...new Set(placeholders.map((node) => node.className))],
      };
    })()`, "3 by 4 matrix insertion with VisualTeX placeholders");

  console.log(
    JSON.stringify(
      {
        header,
        gridState,
        hoverState,
        selectedState,
        insertionState,
      },
      null,
      2,
    ),
  );
  console.log("Targeted layout regression passed");
}
