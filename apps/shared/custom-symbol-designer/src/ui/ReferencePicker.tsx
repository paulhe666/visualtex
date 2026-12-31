import { useEffect, useMemo, useState } from "react";
import { Plus, X } from "lucide-react";
import type { CustomSymbolGlyphAsset } from "../designerTypes.ts";
import {
  MAX_REFERENCES,
  REFERENCE_FONTS,
  REFERENCE_GROUPS,
  referenceCharacterFromInput,
  referenceDrawable,
  referenceFontAvailable,
  referenceFontById,
  referenceKey,
  referenceNativeFamily,
  referenceText,
  type DesignerReference,
  type ReferenceFontId,
  type ReferenceGroupId,
} from "../references.ts";
import { ShapeElement } from "./DesignerCanvas.tsx";

// The reference characters' menu (the canvas toolbar's 参考字符): the ones shown, and a table to add more, each
// in the font and style chosen above the table when it is added.

export interface ReferencePickerState {
  font: ReferenceFontId;
  italic: boolean;
  group: ReferenceGroupId;
}

interface Props {
  isEn: boolean;
  references: readonly DesignerReference[];
  /** the families the application's font service found (null: none; undefined: not asked yet) */
  nativeFamilies: ReadonlySet<string> | null | undefined;
  state: ReferencePickerState;
  onState: (state: ReferencePickerState) => void;
  /** a reference's drawing; null when its font has no such character */
  loadAsset: (reference: DesignerReference) => Promise<CustomSymbolGlyphAsset | null>;
  onToggle: (reference: DesignerReference) => void;
  onRemove: (key: string) => void;
  onClear: () => void;
}

/** A drawing at `em` CSS pixels per em, its baseline where every other one's is. */
function GlyphPreview({ asset, em }: { asset: CustomSymbolGlyphAsset; em: number }) {
  const width = Math.max(1, asset.metrics.widthEm * 1000);
  const ascent = asset.metrics.ascentEm * 1000;
  const top = -Math.max(800, ascent);
  const height = Math.max(250, asset.metrics.descentEm * 1000) - top;
  return (
    <svg
      className="csd-reference-glyph"
      viewBox={`0 ${top} ${width} ${height}`}
      width={(width / 1000) * em}
      height={(height / 1000) * em}
      aria-hidden="true"
      overflow="visible"
    >
      <g transform={`translate(0 ${-ascent})`}>
        {asset.shapes.map((shape, index) => (
          <ShapeElement key={index} shape={shape} clipId={`csd-refpick-${index}`} paint="currentColor" />
        ))}
      </g>
    </svg>
  );
}

function useReferenceAsset(
  reference: DesignerReference | null,
  load: (reference: DesignerReference) => Promise<CustomSymbolGlyphAsset | null>,
) {
  const key = reference ? referenceKey(reference) : "";
  const [state, setState] = useState<{ key: string; asset: CustomSymbolGlyphAsset | null } | null>(null);
  useEffect(() => {
    if (!reference) return;
    let live = true;
    void load(reference).then((asset) => {
      if (live) setState({ key, asset });
    });
    return () => {
      live = false;
    };
    // the key names the reference
  }, [key, load]);
  return state && state.key === key ? state.asset : undefined;
}

/**
 * A table cell whose character is drawn as the canvas draws it (by the engine, or from the font service): its
 * drawing once made; a font without the character leaves the cell disabled.
 */
function DrawnCell({
  reference,
  active,
  full,
  load,
  onToggle,
}: {
  reference: DesignerReference;
  active: boolean;
  full: boolean;
  load: (reference: DesignerReference) => Promise<CustomSymbolGlyphAsset | null>;
  onToggle: (reference: DesignerReference) => void;
}) {
  const asset = useReferenceAsset(reference, load);
  return (
    <button
      type="button"
      className={active ? "is-active" : ""}
      aria-pressed={active}
      disabled={asset === null || (full && !active)}
      title={reference.character}
      data-csd-reference-cell={reference.character}
      onClick={() => onToggle(reference)}
    >
      {asset ? <GlyphPreview asset={asset} em={22} /> : <span className="csd-reference-pending">{reference.character}</span>}
    </button>
  );
}

function ReferenceChip({
  reference,
  isEn,
  load,
  onRemove,
}: {
  reference: DesignerReference;
  isEn: boolean;
  load: (reference: DesignerReference) => Promise<CustomSymbolGlyphAsset | null>;
  onRemove: () => void;
}) {
  const asset = useReferenceAsset(reference, load);
  const font = referenceFontById(reference.font);
  const style = reference.italic ? (isEn ? "italic" : "斜体") : isEn ? "upright" : "正体";
  return (
    <span
      className={`csd-reference-chip${asset === null ? " is-missing" : ""}`}
      title={`${reference.character} · ${font?.label ?? reference.font} · ${style}`}
      data-csd-reference-chip={referenceKey(reference)}
    >
      <span className="csd-reference-chip-glyph">{asset ? <GlyphPreview asset={asset} em={16} /> : reference.character}</span>
      <span className="csd-reference-chip-font">{font?.short ?? reference.font}</span>
      <button type="button" title={isEn ? "Remove" : "移除"} onClick={onRemove}>
        <X size={11} />
      </button>
    </span>
  );
}

export function ReferencePicker({ isEn, references, nativeFamilies, state, onState, loadAsset, onToggle, onRemove, onClear }: Props) {
  const [typed, setTyped] = useState("");
  const [message, setMessage] = useState("");
  const font = referenceFontById(state.font) ?? REFERENCE_FONTS[0];
  const group = REFERENCE_GROUPS.find((item) => item.id === state.group) ?? REFERENCE_GROUPS[0];
  const chosen = useMemo(() => new Set(references.map(referenceKey)), [references]);
  const available = useMemo(
    () =>
      Object.fromEntries(REFERENCE_FONTS.map((item) => [item.id, referenceFontAvailable(item, nativeFamilies)])) as Record<
        ReferenceFontId,
        boolean
      >,
    [nativeFamilies],
  );
  // drawn as the canvas draws it: by the engine, or from the font service where the web view lacks the font
  const drawnAsCanvas = Boolean(font.engine) || referenceNativeFamily(font, nativeFamilies) !== null;
  const full = references.length >= MAX_REFERENCES;
  const typedCharacter = referenceCharacterFromInput(typed);
  const styleName = (italic: boolean) => (italic ? (isEn ? "Italic" : "斜体") : isEn ? "Upright" : "正体");

  useEffect(() => setMessage(""), [state.font, state.italic, state.group]);

  const addTyped = async () => {
    if (!typedCharacter) return;
    const reference: DesignerReference = { character: typedCharacter, font: font.id, italic: state.italic };
    if (chosen.has(referenceKey(reference))) {
      setTyped("");
      return;
    }
    if (!(await loadAsset(reference))) {
      setMessage(isEn ? `${font.label} has no ${typedCharacter} (${styleName(state.italic)})` : `${font.label} 没有${styleName(state.italic)} ${typedCharacter}`);
      return;
    }
    setMessage("");
    setTyped("");
    onToggle(reference);
  };

  const engineFonts = REFERENCE_FONTS.filter((item) => item.engine);
  const installedFonts = REFERENCE_FONTS.filter((item) => !item.engine);
  const option = (item: (typeof REFERENCE_FONTS)[number]) => (
    <option key={item.id} value={item.id} disabled={!available[item.id]}>
      {item.label}
      {available[item.id] ? "" : isEn ? " · not installed" : " · 未安装"}
    </option>
  );

  return (
    <div className="csd-reference-menu" data-csd-reference-menu>
      {references.length ? (
        <div className="csd-reference-chosen" data-csd-reference-chosen={references.length}>
          {references.map((reference) => (
            <ReferenceChip
              key={referenceKey(reference)}
              reference={reference}
              isEn={isEn}
              load={loadAsset}
              onRemove={() => onRemove(referenceKey(reference))}
            />
          ))}
          <button type="button" className="csd-reference-clear" onClick={onClear} data-csd-reference-clear>
            {isEn ? "Clear" : "清空"}
          </button>
        </div>
      ) : null}

      <div className="csd-reference-row">
        <select
          value={font.id}
          aria-label={isEn ? "Font" : "字体"}
          data-csd-reference-font
          onChange={(event) => onState({ ...state, font: event.currentTarget.value as ReferenceFontId })}
        >
          <optgroup label={isEn ? "Formula" : "公式"}>{engineFonts.map(option)}</optgroup>
          <optgroup label={isEn ? "System" : "系统"}>{installedFonts.map(option)}</optgroup>
        </select>
        <div className="csd-segmented">
          {[false, true].map((italic) => (
            <button
              key={String(italic)}
              type="button"
              className={state.italic === italic ? "is-active" : ""}
              aria-pressed={state.italic === italic}
              data-csd-reference-style={italic ? "italic" : "upright"}
              onClick={() => onState({ ...state, italic })}
            >
              {styleName(italic)}
            </button>
          ))}
        </div>
      </div>

      <div className="csd-chips">
        {REFERENCE_GROUPS.map((item) => (
          <button
            key={item.id}
            type="button"
            className={item.id === group.id ? "is-active" : ""}
            aria-pressed={item.id === group.id}
            data-csd-reference-group={item.id}
            onClick={() => onState({ ...state, group: item.id })}
          >
            {isEn ? item.en : item.zh}
          </button>
        ))}
      </div>

      <div className="csd-grid csd-reference-grid" data-csd-reference-grid={group.id}>
        {group.characters.map((character) => {
          const reference: DesignerReference = { character, font: font.id, italic: state.italic };
          const key = referenceKey(reference);
          const active = chosen.has(key);
          const drawable = available[font.id] && referenceDrawable(character, font, state.italic, nativeFamilies);
          if (drawable && drawnAsCanvas) {
            return <DrawnCell key={character} reference={reference} active={active} full={full} load={loadAsset} onToggle={onToggle} />;
          }
          const drawn = drawable ? referenceText(character, font, state.italic) : null;
          return (
            <button
              key={character}
              type="button"
              className={active ? "is-active" : ""}
              aria-pressed={active}
              disabled={!drawn || (full && !active)}
              title={character}
              data-csd-reference-cell={character}
              onClick={() => onToggle(reference)}
            >
              {drawn ? (
                <span style={{ fontFamily: `"${drawn.family}"`, fontStyle: drawn.italic ? "italic" : "normal" }}>{drawn.text}</span>
              ) : (
                <span className="csd-reference-pending">{character}</span>
              )}
            </button>
          );
        })}
      </div>

      <form
        className="csd-source-row"
        onSubmit={(event) => {
          event.preventDefault();
          void addTyped();
        }}
      >
        <input
          value={typed}
          spellCheck={false}
          placeholder={isEn ? "Character or U+ code" : "字符或 U+ 编码"}
          aria-label={isEn ? "Reference character" : "参考字符"}
          data-csd-reference-input
          onChange={(event) => {
            setTyped(event.currentTarget.value);
            setMessage("");
          }}
        />
        <button type="submit" disabled={!typedCharacter || full} title={isEn ? "Add" : "加入"} data-csd-reference-add>
          <Plus size={14} />
        </button>
      </form>
      {message ? (
        <p className="csd-message is-error" role="alert">
          {message}
        </p>
      ) : null}
    </div>
  );
}
