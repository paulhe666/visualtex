// One glyph drawn from an outline made for it: shapes no TeX font has, sized to what they surround (MathJax's
// \enclose{circle}). The painter and the SVG export draw it as they draw the path fonts' glyphs.
import { NULL_CHARACTER, TeXFont, type CharInfo, type TfmData } from "./tfm.ts";

const SIZE = 10 * 65536;

const TFM: TfmData = {
  name: "paths:outline-glyph",
  checksum: 0,
  designSize: 10 << 20,
  codingScheme: "paths",
  bc: 0,
  ec: 0,
  widths: [0],
  heights: [0],
  depths: [0],
  italics: [0],
  chars: {},
  ligKern: [],
  kerns: [],
  exten: [],
  params: [0, 0, 0, 0, 0, 0, 0],
};

/** A font of one character (code 0): `outline` in thousandths of 10pt, y up, origin on the baseline; box in sp. */
export class OutlineGlyphFont extends TeXFont {
  readonly paths = true;
  readonly unitsPerEm = 1000;
  readonly outlines: string[];
  private readonly glyphInfo: CharInfo = { exists: true, wi: 0, hi: 0, di: 0, ii: 0, tag: 0, rem: 0 };

  constructor(outline: string, private readonly box: { width: number; height: number; depth: number }) {
    super(TFM, SIZE);
    this.outlines = [outline];
  }

  /** sp to the outline's units */
  static units(sp: number): number {
    return (sp / SIZE) * 1000;
  }

  override charInfo(c: number): CharInfo {
    return c === 0 ? this.glyphInfo : NULL_CHARACTER;
  }

  override charWidth(): number {
    return this.box.width;
  }

  override charHeight(): number {
    return this.box.height;
  }

  override charDepth(): number {
    return this.box.depth;
  }

  override charItalic(): number {
    return 0;
  }
}

/** An ellipse ring (stroke `t` wide, centred on the ellipse of semi-axes rx, ry about cx, cy) as an outline, in sp. */
export function ellipseRing(cx: number, cy: number, rx: number, ry: number, t: number): string {
  const k = 0.5522847498; // cubic Bezier quarter circle
  const u = OutlineGlyphFont.units;
  const f = (v: number) => u(v).toFixed(1);
  const ring = (a: number, b: number, clockwise: boolean): string => {
    const s = clockwise ? -1 : 1;
    const p = (x: number, y: number) => `${f(cx + x)} ${f(cy + y)}`;
    return (
      `M${p(a, 0)}` +
      `C${p(a, s * k * b)} ${p(k * a, s * b)} ${p(0, s * b)}` +
      `C${p(-k * a, s * b)} ${p(-a, s * k * b)} ${p(-a, 0)}` +
      `C${p(-a, -s * k * b)} ${p(-k * a, -s * b)} ${p(0, -s * b)}` +
      `C${p(k * a, -s * b)} ${p(a, -s * k * b)} ${p(a, 0)}Z`
    );
  };
  return ring(rx + t / 2, ry + t / 2, false) + ring(rx - t / 2, ry - t / 2, true);
}

/** A straight stroke `t` wide from (x0, y0) to (x1, y1), butt ends, as an outline, in sp. */
export function lineStroke(x0: number, y0: number, x1: number, y1: number, t: number): string {
  const f = (v: number) => OutlineGlyphFont.units(v).toFixed(1);
  const len = Math.hypot(x1 - x0, y1 - y0) || 1;
  const nx = (-(y1 - y0) / len) * (t / 2), ny = ((x1 - x0) / len) * (t / 2);
  const p = (x: number, y: number) => `${f(x)} ${f(y)}`;
  return `M${p(x0 + nx, y0 + ny)}L${p(x1 + nx, y1 + ny)}L${p(x1 - nx, y1 - ny)}L${p(x0 - nx, y0 - ny)}Z`;
}
