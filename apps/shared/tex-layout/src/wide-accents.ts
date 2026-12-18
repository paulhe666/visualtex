// The stretchy arcs over and under a formula and the wide check, drawn from outlines (wide-accents.generated.ts).
//
// Over arcs are yhmath's \wideparen: a math accent whose character in yhcmex10 is the first of a chain of 13 arcs,
// so TeX's make_math_accent takes the widest arc not wider than the formula, as for cmex10's \widehat. The arcs under
// a formula are the same arcs upside down, and the wide check is cmex10's \widehat chain upside down; both keep the
// metrics of the characters they turn over. One font at every size: yhmath's font definitions scale yhcmex10, as
// LaTeX scales cmex10.
import { storeScaled } from "./arith.ts";
import { WIDE_ACCENTS } from "./wide-accents.generated.ts";
import { NULL_CHARACTER, TeXFont, type CharInfo, type TfmData } from "./tfm.ts";

/** The first character of each chain in the font. */
export const WIDE_ACCENT = { paren: 0x00, underparen: 0x10, check: 0x20 } as const;

const LIST_TAG = 2;

const TFM: TfmData = {
  name: "paths:wide-accents",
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
  params: [...WIDE_ACCENTS.params],
};

export class WideAccentFont extends TeXFont {
  readonly paths = true;
  readonly unitsPerEm = WIDE_ACCENTS.unitsPerEm;
  /** outline of each character code, in thousandths of this size */
  readonly outlines: string[] = [];
  private readonly infos: CharInfo[] = [];
  private readonly w: number[] = [];
  private readonly h: number[] = [];
  private readonly d: number[] = [];

  constructor(size: number) {
    super(TFM, size);
    for (const [name, first] of Object.entries(WIDE_ACCENT) as [keyof typeof WIDE_ACCENT, number][]) {
      const glyphs = WIDE_ACCENTS[name];
      glyphs.forEach((g, i) => {
        const code = first + i;
        this.outlines[code] = g.path;
        // TeX's scaling of TFM fix_words (tex.web 571-572)
        this.w[code] = storeScaled(g.width, size);
        this.h[code] = storeScaled(g.height, size);
        this.d[code] = storeScaled(g.depth, size);
        const next = i + 1 < glyphs.length;
        this.infos[code] = { exists: true, wi: code, hi: code, di: code, ii: code, tag: next ? LIST_TAG : 0, rem: next ? code + 1 : 0 };
      });
    }
  }

  override charInfo(c: number): CharInfo {
    return this.infos[c] ?? NULL_CHARACTER;
  }

  override charWidth(i: CharInfo): number {
    return this.w[i.wi];
  }

  override charHeight(i: CharInfo): number {
    return this.h[i.hi];
  }

  override charDepth(i: CharInfo): number {
    return this.d[i.di];
  }

  override charItalic(): number {
    return 0;
  }
}
