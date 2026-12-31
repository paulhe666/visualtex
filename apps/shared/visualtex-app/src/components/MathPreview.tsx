import {
  cancelBatchedMeasurement,
  scheduleBatchedMeasurement,
} from "./measureBatch";
import { memo, useLayoutEffect, useMemo, useRef, useSyncExternalStore } from "react";
import { convertVisualTexLatexToMarkup } from "../editor/mathLiveIntegralCompatibility";
import { inspectMathLiveSourceSafety } from "../editor/mathLiveSourceSafety";
import { markVisualTexFormulaFontGlyphs } from "../editor/formulaFontPreferences";
import { useCustomSymbolRevision } from "../math/customSymbolReact";
import { getFormulaFontRevision, subscribeFormulaFontRevision } from "../editor/visualTexLayoutRuntime";
import { createLayoutOscillationGuard } from "../runtime/layoutOscillationGuard";

interface MathPreviewProps {
  latex: string;
  className?: string;
  showPlaceholders?: boolean;
  fit?: boolean;
  fluidHeight?: boolean;
  intrinsicWidth?: boolean;
  intrinsicMaxWidth?: number;
  minimumFluidScale?: number;
  maximumFluidScale?: number;
  maximumFitScale?: number;
  fitInsetRatio?: number;
  minimumFluidHeight?: number;
  maximumFluidHeight?: number;
  fluidVerticalPadding?: number;
  staticLayout?: boolean;
  onMeasure?: (size: { width: number; height: number }) => void;
}

const defaultFitInsetRatio = 0.9;
const minimumFluidFitScale = 0.1;
const defaultMaximumFitScale = 8;
const visiblePlaceholderLatex =
  "\\htmlClass{visualtex-tile-placeholder}{\\phantom{\\rule{0.40em}{0.66em}}}";
const mathPreviewMarkupCache = new Map<string, string>();
const mathPreviewMarkupCacheLimit = 1024;

export function cachedPreviewMarkup(latex: string, customSymbolRevision: number, fontRevision: number) {
  const cacheKey = `${customSymbolRevision}\u0000${fontRevision}\u0000${latex}`;
  const cached = mathPreviewMarkupCache.get(cacheKey);
  if (cached !== undefined) return cached;
  let markup = "";
  const safetyIssue = inspectMathLiveSourceSafety(latex);
  if (safetyIssue) {
    console.warn("VisualTeX skipped an unsafe MathPreview source.", {
      sourceLength: latex.length,
      safetyIssue,
    });
  } else {
    try {
      markup = convertVisualTexLatexToMarkup(latex, { defaultMode: "math" });
    } catch (error) {
      // Persisted custom tiles and auxiliary previews must not be able to crash
      // the whole application during startup.
      console.warn(
        "VisualTeX skipped a MathPreview render after an exception.",
        { sourceLength: latex.length, error },
      );
    }
  }
  if (mathPreviewMarkupCache.size >= mathPreviewMarkupCacheLimit) {
    const oldestKey = mathPreviewMarkupCache.keys().next().value;
    if (typeof oldestKey === "string") mathPreviewMarkupCache.delete(oldestKey);
  }
  mathPreviewMarkupCache.set(cacheKey, markup);
  return markup;
}

export function latexWithVisiblePlaceholders(latex: string) {
  if (!latex.includes("\\placeholder")) return latex;

  let cursor = 0;
  let rendered = "";
  while (cursor < latex.length) {
    const commandStart = latex.indexOf("\\placeholder", cursor);
    if (commandStart < 0) {
      rendered += latex.slice(cursor);
      break;
    }

    rendered += latex.slice(cursor, commandStart);
    let commandEnd = commandStart + "\\placeholder".length;
    while (/\s/.test(latex[commandEnd] ?? "")) commandEnd += 1;

    if (latex[commandEnd] === "[") {
      let bracketDepth = 1;
      commandEnd += 1;
      while (commandEnd < latex.length && bracketDepth > 0) {
        if (latex[commandEnd] === "[") bracketDepth += 1;
        if (latex[commandEnd] === "]") bracketDepth -= 1;
        commandEnd += 1;
      }
      while (/\s/.test(latex[commandEnd] ?? "")) commandEnd += 1;
    }

    if (latex[commandEnd] !== "{") {
      rendered += "\\placeholder";
      cursor = commandStart + "\\placeholder".length;
      continue;
    }

    let braceDepth = 1;
    commandEnd += 1;
    while (commandEnd < latex.length && braceDepth > 0) {
      if (latex[commandEnd] === "{") braceDepth += 1;
      if (latex[commandEnd] === "}") braceDepth -= 1;
      commandEnd += 1;
    }
    if (braceDepth > 0) {
      rendered += latex.slice(commandStart);
      break;
    }

    rendered += visiblePlaceholderLatex;
    cursor = commandEnd;
  }
  return rendered;
}

function MathPreviewComponent({
  latex,
  className = "",
  showPlaceholders = false,
  fit = false,
  fluidHeight = false,
  intrinsicWidth = false,
  intrinsicMaxWidth = 280,
  minimumFluidScale = minimumFluidFitScale,
  maximumFluidScale = 1.35,
  maximumFitScale = defaultMaximumFitScale,
  fitInsetRatio = defaultFitInsetRatio,
  minimumFluidHeight = 52,
  maximumFluidHeight = 168,
  fluidVerticalPadding = 20,
  staticLayout = false,
  onMeasure,
}: MathPreviewProps) {
  const hostRef = useRef<HTMLSpanElement>(null);
  const contentRef = useRef<HTMLSpanElement>(null);
  const onMeasureRef = useRef(onMeasure);
  onMeasureRef.current = onMeasure;
  const customSymbolRevision = useCustomSymbolRevision();
  // previews are drawn in the formula fonts: a font change draws them again
  const fontRevision = useSyncExternalStore(subscribeFormulaFontRevision, getFormulaFontRevision, () => 0);
  const previewLatex = useMemo(
    () => (showPlaceholders ? latexWithVisiblePlaceholders(latex) : latex),
    [latex, showPlaceholders],
  );
  const markup = useMemo(
    () => cachedPreviewMarkup(previewLatex, customSymbolRevision, fontRevision),
    [customSymbolRevision, fontRevision, previewLatex],
  );

  useLayoutEffect(() => {
    const host = hostRef.current;
    const content = contentRef.current;
    if (!host || !content) return;

    markVisualTexFormulaFontGlyphs(content);

    if (staticLayout) {
      host.style.removeProperty("--math-preview-fluid-height");
      host.style.removeProperty("--math-preview-intrinsic-width");
      let disposed = false;
      let scale = 1;
      const prepareStatic = () => {
        content.style.setProperty("--math-preview-fit-scale", "1");
      };
      const readStatic = () => {
        scale = 1;
        if (fit) {
          const visualRoot =
            content.querySelector<HTMLElement>(".ML__latex") ?? content;
          const visualRect = visualRoot.getBoundingClientRect();
          const contentRect = content.getBoundingClientRect();
          const naturalWidth = Math.max(
            1,
            content.scrollWidth,
            contentRect.width,
            visualRect.width,
          );
          const naturalHeight = Math.max(
            1,
            content.offsetHeight,
            contentRect.height,
            visualRect.height,
          );
          const containedScale = Math.min(
            Math.max(1, host.clientWidth * fitInsetRatio) / naturalWidth,
            Math.max(1, host.clientHeight * fitInsetRatio) / naturalHeight,
          );
          // Static toolbar previews must obey the same visual sizing contract as
          // measured previews. Static mode exists only to avoid continuous
          // ResizeObserver work while scrolling; it must not make whole
          // categories (arrows/physics/set) permanently smaller than their tiles.
          scale = Math.max(
            Number.EPSILON,
            Math.min(maximumFitScale, containedScale),
          );
        }
      };
      const applyStatic = () => {
        content.style.setProperty(
          "--math-preview-fit-scale",
          scale.toFixed(4),
        );
        host.dataset.fitReady = "static";
        host.dataset.fitScale = scale.toFixed(4);
      };
      const staticMeasurement = {
        prepare: prepareStatic,
        read: readStatic,
        apply: applyStatic,
      };
      const scheduleStaticMeasure = () => {
        if (!disposed) scheduleBatchedMeasurement(staticMeasurement);
      };
      prepareStatic();
      readStatic();
      applyStatic();
      scheduleStaticMeasure();
      void document.fonts?.ready.then(scheduleStaticMeasure);
      return () => {
        disposed = true;
        cancelBatchedMeasurement(staticMeasurement);
      };
    }

    let disposed = false;
    // Fit-to-width previews change their own height, which can toggle a
    // tile list's classic scroll bar and hand the width back; the guard
    // settles that loop on the narrower width instead of re-scaling every
    // frame.
    const stableHostWidth = createLayoutOscillationGuard();
    let lastInputs = "";
    let lastScale = "";
    let naturalWidth = 1;
    let naturalHeight = 1;
    let hostWidth = 0;
    let hostHeight = 0;
    // The scale is a transform, so a host that only changed its own size leaves
    // the formula's natural size as it was: nothing to unscale and measure.
    let naturalSizeKnown = false;
    const prepare = () => {
      if (naturalSizeKnown) return;
      // Always measure the unscaled MathLive formula itself. WebView2 can report
      // a zero/near-zero outer inline-flex box during the first toolbar layout
      // pass; feeding that value back into the fit scale makes the preview appear
      // blank even though MathLive already produced valid markup.
      content.style.setProperty("--math-preview-fit-scale", "1");
    };
    const readNaturalSize = () => {
      const visualRoot =
        content.querySelector<HTMLElement>(".ML__latex") ?? content;
      const visualRect = visualRoot.getBoundingClientRect();
      // WebView2 can give the MathLive subtree narrower metrics than the
      // surrounding max-content flex box (notably for multi-integral glyphs).
      // Include the unscaled fit-content box itself so the containment scale
      // is based on what is actually painted, rather than an inner estimate.
      const contentRect = content.getBoundingClientRect();
      naturalWidth = Math.max(
        1,
        content.scrollWidth,
        contentRect.width,
        visualRect.width,
      );
      naturalHeight = Math.max(
        1,
        content.offsetHeight,
        contentRect.height,
        visualRect.height,
      );
    };
    const read = () => {
      if (!naturalSizeKnown) readNaturalSize();
      naturalSizeKnown = fit;
      hostWidth = stableHostWidth(host.clientWidth);
      hostHeight = host.clientHeight;
    };
    const apply = () => {
      // Writing the fluid row height resizes the host and re-triggers the
      // observer; with unchanged inputs there is nothing to recompute, only
      // the scale removed for measuring has to be put back.
      const inputs = `${hostWidth}|${fluidHeight ? "" : hostHeight}|${naturalWidth}|${naturalHeight}`;
      if (inputs === lastInputs && lastScale) {
        content.style.setProperty("--math-preview-fit-scale", lastScale);
        return;
      }
      lastInputs = inputs;
      onMeasureRef.current?.({ width: naturalWidth, height: naturalHeight });
      if (intrinsicWidth) {
        const desiredWidth = Math.min(
          intrinsicMaxWidth,
          Math.max(34, Math.ceil(naturalWidth)),
        );
        host.style.setProperty(
          "--math-preview-intrinsic-width",
          `${desiredWidth}px`,
        );
      } else {
        host.style.removeProperty("--math-preview-intrinsic-width");
      }

      if (!fit) {
        content.style.setProperty("--math-preview-fit-scale", "1");
        host.style.removeProperty("--math-preview-fluid-height");
        host.dataset.fitReady = "false";
        host.dataset.fitScale = "1";
        lastScale = "1";
        return;
      }

      const availableWidth = Math.max(1, hostWidth * fitInsetRatio);
      let scale = 1;

      if (fluidHeight) {
        const availableHeight = Math.max(
          1,
          maximumFluidHeight - fluidVerticalPadding,
        );
        const widthScale = availableWidth / naturalWidth;
        const heightScale = availableHeight / naturalHeight;
        scale = Math.max(
          minimumFluidScale,
          Math.min(maximumFluidScale, widthScale, heightScale),
        );
        const renderedHeight = naturalHeight * scale;
        const rowHeight = Math.min(
          maximumFluidHeight,
          Math.max(
            minimumFluidHeight,
            Math.ceil(renderedHeight + fluidVerticalPadding),
          ),
        );
        host.style.setProperty("--math-preview-fluid-height", `${rowHeight}px`);
      } else {
        host.style.removeProperty("--math-preview-fluid-height");
        const availableHeight = Math.max(1, hostHeight * fitInsetRatio);
        const containedScale = Math.min(
          availableWidth / naturalWidth,
          availableHeight / naturalHeight,
        );
        // Non-fluid previews are strict contain boxes: never impose a visual
        // minimum that could make a tall integral, sum, or matrix overflow.
        // The caller may cap upscaling (the formula toolbar uses 1) while
        // oversized content is always allowed to shrink as far as required.
        scale = Math.max(
          Number.EPSILON,
          Math.min(maximumFitScale, containedScale),
        );
      }

      lastScale = scale.toFixed(4);
      content.style.setProperty("--math-preview-fit-scale", lastScale);
      host.dataset.fitReady = "true";
      host.dataset.fitScale = scale.toFixed(4);
    };
    const measurement = { prepare, read, apply };
    const scheduleMeasure = () => {
      naturalSizeKnown = false;
      if (!disposed) scheduleBatchedMeasurement(measurement);
    };

    // Establish a usable fit state in the same layout phase so large toolbar
    // batches never expose an unmeasured preview for a full animation frame.
    // Keep the scheduled pass as a geometry/font refinement after paint.
    prepare();
    read();
    apply();
    scheduleMeasure();
    void document.fonts?.ready.then(scheduleMeasure);
    let observedHostWidth = host.clientWidth;
    const resizeObserver = new ResizeObserver((entries) => {
      if (fluidHeight) {
        // A fluid tile writes its own measured height back to the host. Watching
        // that height creates a feedback loop on fractional-DPI WebView2 setups:
        // ResizeObserver -> temporarily unscale -> measure -> resize -> repeat,
        // which makes the formula appear to breathe by a fraction of a pixel.
        // Fluid previews only need a new fit calculation when their width changes;
        // markup changes and font loading already schedule their own measurements.
        const nextWidth = host.clientWidth;
        if (nextWidth === observedHostWidth) return;
        observedHostWidth = nextWidth;
      }
      if (entries.every((entry) => entry.target === host)) {
        scheduleBatchedMeasurement(measurement);
      } else {
        scheduleMeasure();
      }
    });
    resizeObserver.observe(host);
    if (!fluidHeight) {
      resizeObserver.observe(content);
      const observedVisualRoot = content.querySelector<HTMLElement>(".ML__latex");
      if (observedVisualRoot) resizeObserver.observe(observedVisualRoot);
    }

    return () => {
      disposed = true;
      cancelBatchedMeasurement(measurement);
      resizeObserver.disconnect();
    };
  }, [
    fit,
    fluidHeight,
    intrinsicMaxWidth,
    intrinsicWidth,
    markup,
    fluidVerticalPadding,
    maximumFluidHeight,
    maximumFluidScale,
    maximumFitScale,
    fitInsetRatio,
    minimumFluidHeight,
    minimumFluidScale,
    staticLayout,
  ]);

  return (
    <span
      ref={hostRef}
      className={"math-preview " + className}
      aria-hidden="true"
      data-fit={fit ? "contain" : "none"}
      data-show-placeholders={showPlaceholders ? "true" : "false"}
      data-fluid-height={fluidHeight ? "true" : "false"}
      data-intrinsic-width={intrinsicWidth ? "true" : "false"}
      data-static-layout={staticLayout ? "true" : "false"}
    >
      <span
        ref={contentRef}
        className="math-preview-fit-content"
        dangerouslySetInnerHTML={{ __html: markup }}
      />
    </span>
  );
}

export const MathPreview = memo(MathPreviewComponent);
