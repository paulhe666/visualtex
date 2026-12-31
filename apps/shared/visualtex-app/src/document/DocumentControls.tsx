// The document's formatting controls in the workspace's bottom bar, laid out as the formula controls that formula
// mode puts there (docs/document-editor/DESIGN.md §6.4). In the text: alignment, section, lists, indent, table,
// size, bold / italic / underline / strike, colours. While a formula is open: its display style, its colours and
// its LaTeX. Undo / redo are the header's (DocumentHistoryButtons), as in formula mode. They read the editor through the document store and run the shared commands.
import { useEffect, useMemo, useState, type CSSProperties, type ReactNode } from "react";
import type { Command, EditorState } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { redo, redoDepth, undo, undoDepth } from "prosemirror-history";
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  IndentDecrease,
  IndentIncrease,
  Italic,
  List,
  ListOrdered,
  Redo2,
  SquareCode,
  Strikethrough,
  Table,
  Image as ImageIcon,
  Underline,
  Undo2,
  Link2,
  BookMarked,
  FileCog,
  Hash,
  Superscript,
  Pilcrow,
  Heading1,
  Heading2,
  Heading3,
  TextQuote,
  ListChecks,
  Sigma,
  SeparatorHorizontal,
  SquarePlus,
  FileText,
  Type,
  Highlighter,
  CaseSensitive,
  LayoutTemplate,
  Star,
  Trash2,
} from "lucide-react";
import {
  FONT_SIZES,
  currentAlign,
  lineListKind,
  toggleLineList,
  toggleLineQuote,
  cycleLineTask,
  insertDisplayFormula,
  insertDivider,
  indentLines,
  outdentLines,
  insertCodeFence,
  insertTable,
  requestImage,
  isInTable,
  openFormulaId,
  insertSourceLink,
  sectionLevel,
  setAlign,
  setSourceHeading,
  sourceFormatActive,
  toggleDocumentBold,
  toggleSourceFormat,
  CHINESE_FONT_SIZES,
  chineseSizeName,
  bodyLayout,
  documentSettings,
  insertFootnote,
  LINE_SPACINGS,
  PAPER_SIZES,
  MARGIN_PRESETS,
  POINT_FONT_SIZES,
  clampMargin,
  type MarginName,
  setDocumentSettings,
  type DocumentSettings,
  type EquationBrackets,
  type EquationNumbering,
  type HeadingNumbering,
  type PaperName,
} from "../../../visualtex-document/src/index.ts";
import { fontLabel, PREFERRED_CJK, PREFERRED_LATIN, systemFontFamilies, type SystemFontFamily } from "./systemFonts";
import { CitationPicker } from "./CitationPicker";
import { applyFormat, formatOf, sameFormat, useDocumentTemplateStore, type TemplateFormat } from "./documentTemplates";
import { useDocumentEditorStore } from "../stores/documentEditorStore";
import { useEditorStore } from "../stores/editorStore";
import { openDocumentFormula } from "./openDocumentFormula";
import { ColorMenuButton, ColorPaletteBody } from "./ColorPalette";
import { FontColorIcon } from "../components/FontColorIcon";
import { setMathLivePersistentTypingStyle, type MathLivePersistentTypingStyle } from "../editor/mathLiveKernelCommands";
import { onPlatform } from "../runtime/platformConventions";
import { HeaderMenu, type HeaderMenuItem } from "../components/HeaderMenu";

type Lang = "en" | "zh";
const t = (lang: Lang, en: string, zh: string) => (lang === "en" ? en : zh);

function run(view: EditorView | null, command: Command) {
  if (!view) return false;
  const done = command(view.state, view.dispatch, view);
  view.focus();
  return done;
}

/** Bold: an open formula's own, in the text the source's "**" (sourceMarkdown.ts). */
const sourceBold: Command = (state, dispatch, view) =>
  openFormulaId(state) ? toggleDocumentBold(state, dispatch, view) : toggleSourceFormat("strong")(state, dispatch, view);

/** The value of an attribute mark (colour, size) at the selection, if one is set. */
function markValue(state: EditorState, name: string, attr: string): string | null {
  const type = state.schema.marks[name];
  const { $from, empty, from, to } = state.selection;
  if (empty) return (type.isInSet(state.storedMarks ?? $from.marks())?.attrs[attr] as string | undefined) ?? null;
  let value: string | null = null;
  state.doc.nodesBetween(from, to, (node) => {
    const mark = type.isInSet(node.marks);
    if (mark && value === null) value = mark.attrs[attr];
  });
  return value;
}

/** Set (or with null, remove) an attribute mark on the selection or the typing style. */
function setAttrMark(name: string, attrs: Record<string, string> | null): Command {
  return (state, dispatch) => {
    const type = state.schema.marks[name];
    const { from, to, empty } = state.selection;
    if (!dispatch) return true;
    if (empty) {
      const marks = (state.storedMarks ?? state.selection.$from.marks()).filter((m) => m.type !== type);
      dispatch(state.tr.setStoredMarks(attrs ? [...marks, type.create(attrs)] : marks));
      return true;
    }
    const tr = state.tr.removeMark(from, to, type);
    if (attrs) tr.addMark(from, to, type.create(attrs));
    dispatch(tr);
    return true;
  };
}

// The controls never take the focus: the editor keeps its selection.
const keepFocus = (event: { preventDefault: () => void }) => event.preventDefault();

function Button(props: {
  label: string;
  onClick: () => void;
  active?: boolean;
  disabled?: boolean;
  className?: string;
  style?: CSSProperties;
  children: ReactNode;
}) {
  return (
    <button
      type="button"
      className={"icon-button compact formula-formatting-button" + (props.active ? " is-active" : "") + (props.className ? ` ${props.className}` : "")}
      style={props.style}
      title={props.label}
      aria-label={props.label}
      aria-pressed={props.active}
      disabled={props.disabled}
      onMouseDown={keepFocus}
      onClick={props.onClick}
    >
      {props.children}
    </button>
  );
}

const Divider = () => <span className="formula-formatting-divider" aria-hidden="true" />;

/** The table size picker: rows x columns on an 8 x 8 grid. */
function TablePicker(props: { onPick: (rows: number, cols: number) => void }) {
  const [hover, setHover] = useState<[number, number]>([3, 3]);
  return (
    <div className="document-table-picker">
      <div className="document-table-grid">
        {Array.from({ length: 8 * 8 }, (_, k) => {
          const r = Math.floor(k / 8) + 1;
          const c = (k % 8) + 1;
          return (
            <span
              key={k}
              className={"document-table-cell" + (r <= hover[0] && c <= hover[1] ? " is-on" : "")}
              onMouseEnter={() => setHover([r, c])}
              onClick={() => props.onPick(r, c)}
            />
          );
        })}
      </div>
      <div className="document-table-size">
        {hover[0]} × {hover[1]}
      </div>
    </div>
  );
}

// ------------------------------------------------------------- page and body --

/** A press in a panel's field: it may take the focus (the panels otherwise keep the editor's). */
const letFocus = (event: { stopPropagation: () => void }) => event.stopPropagation();

const sameFamily = (a: string, b: string) => a.replace(/\s+/g, "").toLowerCase() === b.replace(/\s+/g, "").toLowerCase();

/** The system's fonts as a menu: a search field, the usual ones first, then all of them, each in its own face. */
function FontList(props: { lang: Lang; cjkOnly: boolean; value: string; onPick: (family: string) => void }) {
  const [fonts, setFonts] = useState<SystemFontFamily[] | null>(null);
  const [query, setQuery] = useState("");
  useEffect(() => {
    let live = true;
    // the list at hand first; then, in a browser, the fonts it may use (asked once: the user opened this menu)
    const take = (list: SystemFontFamily[]) => live && setFonts((shown) => (shown && shown.length > list.length ? shown : list));
    void systemFontFamilies().then(take);
    void systemFontFamilies({ ask: true }).then(take);
    return () => {
      live = false;
    };
  }, []);
  const isEn = props.lang === "en";
  const { preferred, rest } = useMemo(() => {
    const list = (fonts ?? []).filter((font) => !props.cjkOnly || font.cjk);
    const q = query.trim().toLowerCase();
    const matching = q ? list.filter((font) => font.family.toLowerCase().includes(q) || (font.localized ?? "").toLowerCase().includes(q)) : list;
    const order = props.cjkOnly ? PREFERRED_CJK : PREFERRED_LATIN;
    const preferred = order.map((name) => matching.find((font) => sameFamily(font.family, name))).filter((font): font is SystemFontFamily => !!font);
    return { preferred, rest: matching.filter((font) => !preferred.includes(font)) };
  }, [fonts, query, props.cjkOnly]);
  const item = (font: SystemFontFamily) => (
    <button
      key={font.family}
      type="button"
      className={"document-menu-item document-font-item" + (sameFamily(font.family, props.value) ? " is-current" : "")}
      style={{ fontFamily: `"${font.family.replace(/"/g, "")}", var(--font-ui, sans-serif)` }}
      title={font.localized ? `${font.localized} (${font.family})` : font.family}
      onClick={() => props.onPick(font.family)}
    >
      {fontLabel(font, isEn)}
    </button>
  );
  return (
    <div className="document-font-list">
      <input
        className="document-font-search"
        autoFocus
        value={query}
        onMouseDown={letFocus}
        onChange={(event) => setQuery(event.target.value)}
        placeholder={t(props.lang, "Search fonts", "搜索字体")}
        spellCheck={false}
      />
      {!fonts && <div className="document-menu-note">{t(props.lang, "Reading the system's fonts…", "正在读取系统字体…")}</div>}
      {preferred.length > 0 && <div className="document-menu-heading">{t(props.lang, "Common", "常用")}</div>}
      {preferred.map(item)}
      {rest.length > 0 && <div className="document-menu-heading">{t(props.lang, "All fonts", "全部字体")}</div>}
      {rest.map(item)}
      {fonts && !preferred.length && !rest.length && <div className="document-menu-note">{t(props.lang, "No font matches", "没有匹配的字体")}</div>}
    </div>
  );
}

const formatPt = (pt: number) => `${Math.round(pt * 10) / 10}`;

/** The font sizes: the body text's (the whole document: Chinese named sizes or points) and, for the selected text,
 *  LaTeX's sizes relative to it (\small … \Huge, each with the size it gives). In 页面▾ > 字号. */
function SizeColumns(props: { lang: Lang; body: number; mark: string; close: () => void; onBody: (pt: number) => void; onMark: (name: string) => void }) {
  const { lang, body, mark, close } = props;
  return (
    <div className="document-size-columns">
      <div>
        <div className="document-menu-heading">{t(lang, "Body · Chinese sizes", "正文 · 中文字号")}</div>
        {CHINESE_FONT_SIZES.filter((size) => size.pt >= 7.5 && size.pt <= 26).map((size) => (
          <button
            key={size.name}
            type="button"
            className={"document-menu-item" + (Math.abs(size.pt - body) < 0.01 ? " is-current" : "")}
            onClick={() => {
              close();
              props.onBody(size.pt);
            }}
          >
            {size.name}
            <span className="document-menu-hint">{formatPt(size.pt)} pt</span>
          </button>
        ))}
      </div>
      <div>
        <div className="document-menu-heading">{t(lang, "Body · points", "正文 · 磅值")}</div>
        {POINT_FONT_SIZES.map((pt) => (
          <button
            key={pt}
            type="button"
            className={"document-menu-item" + (Math.abs(pt - body) < 0.01 ? " is-current" : "")}
            onClick={() => {
              close();
              props.onBody(pt);
            }}
          >
            {formatPt(pt)}
          </button>
        ))}
      </div>
      <div>
        <div className="document-menu-heading">{t(lang, "Selected text", "所选文字")}</div>
        {FONT_SIZES.map((s) => (
          <button
            key={s.name}
            type="button"
            className={"document-menu-item" + (s.name === mark ? " is-current" : "")}
            onClick={() => {
              close();
              props.onMark(s.name);
            }}
          >
            {`\\${s.name}`}
            <span className="document-menu-hint">{formatPt(s.ratio * body)} pt</span>
          </button>
        ))}
      </div>
    </div>
  );
}

/** Equation and section numbers. */
function NumberingSetup(props: { lang: Lang; settings: DocumentSettings; apply: (patch: Partial<DocumentSettings>) => void }) {
  const { lang, settings, apply } = props;
  const open = settings.equationBrackets === "[]" ? "[" : "(";
  const close = settings.equationBrackets === "[]" ? "]" : ")";
  const row = <T extends string>(choices: Array<[T, string]>, current: T, set: (value: T) => void) => (
    <div className="document-page-papers">
      {choices.map(([value, label]) => (
        <button key={value} type="button" className={"document-menu-item" + (current === value ? " is-current" : "")} onClick={() => set(value)}>
          {label}
        </button>
      ))}
    </div>
  );
  return (
    <div className="document-page-setup">
      <div className="document-menu-heading">{t(lang, "Equation numbers", "公式编号")}</div>
      {row<EquationNumbering>(
        [
          ["1", `${open}1${close}`],
          ["1.1", `${open}1.1${close}`],
          ["1-1", `${open}1-1${close}`],
        ],
        settings.equationNumbering,
        (equationNumbering) => apply({ equationNumbering }),
      )}
      <div className="document-menu-heading">{t(lang, "Brackets", "括号")}</div>
      {row<EquationBrackets>(
        [
          ["()", "( )"],
          ["[]", "[ ]"],
        ],
        settings.equationBrackets,
        (equationBrackets) => apply({ equationBrackets }),
      )}
      <div className="document-menu-heading">{t(lang, "Section numbers", "章节编号")}</div>
      {row<HeadingNumbering>(
        [
          ["1", "1  1.1"],
          ["1.", "1.  1.1."],
          ["none", t(lang, "None", "无")],
        ],
        settings.headingNumbering,
        (headingNumbering) => apply({ headingNumbering }),
      )}
    </div>
  );
}

/** The format templates: applied to this document, taken by new ones (the star), saved from this one's format. */
function TemplateSetup(props: { lang: Lang; format: TemplateFormat; apply: (format: TemplateFormat) => void }) {
  const { lang, format, apply } = props;
  const { templates, defaultId, save, remove, setDefault } = useDocumentTemplateStore();
  const [name, setName] = useState("");
  const saveNamed = () => {
    if (!name.trim()) return;
    save(name.trim(), format);
    setName("");
  };
  const forNew = t(lang, "Use for new documents", "用于新建文档");
  return (
    <div className="document-page-setup document-templates">
      {[{ id: null, name: t(lang, "Built-in format", "内置格式"), format: {} as TemplateFormat }, ...templates].map((template) => (
        <div key={template.id ?? ""} className="document-template-row">
          <button
            type="button"
            className={"document-menu-item" + (sameFormat(template.format, format) ? " is-current" : "")}
            title={template.name}
            onClick={() => apply(template.format)}
          >
            <span>{template.name}</span>
          </button>
          <button
            type="button"
            className={"document-template-icon" + (template.id === defaultId ? " is-on" : "")}
            aria-pressed={template.id === defaultId}
            aria-label={forNew}
            title={forNew}
            onClick={() => setDefault(template.id)}
          >
            <Star size={14} fill={template.id === defaultId ? "currentColor" : "none"} />
          </button>
          {template.id === null ? (
            <span />
          ) : (
            <button type="button" className="document-template-icon" aria-label={t(lang, "Delete", "删除")} title={t(lang, "Delete", "删除")} onClick={() => remove(template.id)}>
              <Trash2 size={14} />
            </button>
          )}
        </div>
      ))}
      <div className="document-menu-heading">{t(lang, "Save this format", "保存当前格式")}</div>
      <div className="document-template-save">
        <input
          type="text"
          value={name}
          maxLength={60}
          placeholder={t(lang, "Name", "名称")}
          aria-label={t(lang, "Template name", "模板名称")}
          onMouseDown={letFocus}
          onChange={(event) => setName(event.target.value)}
          onKeyDown={(event) => {
            if (event.key !== "Enter" || event.nativeEvent.isComposing) return;
            event.preventDefault();
            saveNamed();
          }}
        />
        <button type="button" className="document-menu-item" disabled={!name.trim()} onClick={saveNamed}>
          {t(lang, "Save", "保存")}
        </button>
      </div>
    </div>
  );
}

/** Paper, margins and line spacing. */
/** A margin typed in mm: shows the document's value (also after a drag on the sheet); Enter or leaving the field
 *  sets it, Esc puts the value back, ↑/↓ step 0.1 mm (Shift: 1 mm). */
function MarginField(props: { name: MarginName; label: string; settings: DocumentSettings; apply: (patch: Partial<DocumentSettings>) => void }) {
  const { name, settings, apply } = props;
  const current = Math.round(settings[name] * 10) / 10;
  const [draft, setDraft] = useState<string | null>(null);
  const commit = (text: string) => {
    setDraft(null);
    const value = Number(text.replace(",", "."));
    if (!Number.isFinite(value)) return;
    const mm = clampMargin(settings, name, value);
    if (Math.abs(mm - settings[name]) > 0.01) apply({ [name]: mm });
  };
  return (
    <label className="document-page-field">
      <span>{props.label}</span>
      <input
        type="text"
        inputMode="decimal"
        data-margin={name}
        value={draft ?? String(current)}
        onMouseDown={letFocus}
        onChange={(event) => setDraft(event.target.value)}
        onBlur={(event) => commit(event.target.value)}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            event.preventDefault();
            commit(event.currentTarget.value);
          } else if (event.key === "Escape") {
            event.stopPropagation();
            setDraft(null);
          } else if (event.key === "ArrowUp" || event.key === "ArrowDown") {
            event.preventDefault();
            const step = (event.shiftKey ? 1 : 0.1) * (event.key === "ArrowUp" ? 1 : -1);
            commit(String((Number(event.currentTarget.value) || current) + step));
          }
        }}
      />
      <span className="document-page-unit">mm</span>
    </label>
  );
}

function PageSetup(props: { lang: Lang; settings: DocumentSettings; apply: (patch: Partial<DocumentSettings>) => void; type: (patch: Partial<DocumentSettings>) => void }) {
  const { lang, settings, apply } = props;
  const preset = MARGIN_PRESETS.find(
    (p) => Math.abs(p.top - settings.marginTop) < 0.05 && Math.abs(p.bottom - settings.marginBottom) < 0.05 && Math.abs(p.left - settings.marginLeft) < 0.05 && Math.abs(p.right - settings.marginRight) < 0.05,
  );
  return (
    <div className="document-page-setup">
      <div className="document-menu-heading">{t(lang, "Paper", "纸张")}</div>
      <div className="document-page-papers">
        {(Object.keys(PAPER_SIZES) as PaperName[]).map((name) => (
          <button
            key={name}
            type="button"
            className={"document-menu-item" + (settings.paper === name ? " is-current" : "")}
            onClick={() => apply({ paper: name })}
            title={`${PAPER_SIZES[name].width} × ${PAPER_SIZES[name].height} mm`}
          >
            {PAPER_SIZES[name].label}
          </button>
        ))}
      </div>
      <div className="document-menu-heading">{t(lang, "Margins", "页边距")}</div>
      <div className="document-page-margins">
        <MarginField name="marginTop" label={t(lang, "Top", "上")} settings={settings} apply={props.type} />
        <MarginField name="marginBottom" label={t(lang, "Bottom", "下")} settings={settings} apply={props.type} />
        <MarginField name="marginLeft" label={t(lang, "Left", "左")} settings={settings} apply={props.type} />
        <MarginField name="marginRight" label={t(lang, "Right", "右")} settings={settings} apply={props.type} />
      </div>
      <div className="document-page-papers document-margin-presets">
        {MARGIN_PRESETS.map((p) => (
          <button
            key={p.name}
            type="button"
            className={"document-menu-item" + (preset === p ? " is-current" : "")}
            title={`${p.top} / ${p.bottom} / ${p.left} / ${p.right} mm`}
            onClick={() => apply({ marginTop: p.top, marginBottom: p.bottom, marginLeft: p.left, marginRight: p.right })}
          >
            {t(lang, p.en, p.zh)}
          </button>
        ))}
      </div>
      <div className="document-menu-heading">{t(lang, "Line spacing", "行距")}</div>
      <div className="document-page-papers">
        {LINE_SPACINGS.map((spacing) => (
          <button
            key={spacing}
            type="button"
            className={"document-menu-item" + (Math.abs(settings.lineSpacing - spacing) < 0.001 ? " is-current" : "")}
            onClick={() => apply({ lineSpacing: spacing })}
          >
            {spacing === 1 ? t(lang, "Single", "单倍") : `${spacing}`}
          </button>
        ))}
      </div>
    </div>
  );
}

// ----------------------------------------------------------- the open formula --

function toggleDisplayStyle() {
  const target = openDocumentFormula();
  if (!target) return;
  const { field, mutate } = target;
  field.focus();
  mutate(() => {
    const latex = field.value;
    const next = /^\s*\\displaystyle\b/.test(latex) ? latex.replace(/^\s*\\displaystyle\s*/, "") : `\\displaystyle ${latex}`;
    field.setValue(next, { mode: "math", format: "latex", insertionMode: "replaceAll", selectionMode: "after", silenceNotifications: true });
    return true;
  });
}

/** Colour the open formula's selection (no selection: what is typed next). */
function setFormulaStyle(style: { color?: string; backgroundColor?: string }) {
  const target = openDocumentFormula();
  if (!target) return;
  const { field, mutate } = target;
  field.focus();
  mutate(() => {
    const [[start, end]] = field.selection.ranges;
    const range: [number, number] = [Math.min(start, end), Math.max(start, end)];
    if (range[0] === range[1]) {
      // what is typed next takes its colours from the field's typing style (the kernel ignores applyStyle here)
      const current =
        (field as unknown as { visualTexPersistentTypingStyle?: Partial<MathLivePersistentTypingStyle> }).visualTexPersistentTypingStyle ?? {};
      const pick = (value: string | undefined, kept: string | null | undefined) =>
        value === undefined ? (kept ?? null) : value === "none" ? null : value;
      setMathLivePersistentTypingStyle(field, {
        bold: false,
        italic: null,
        color: pick(style.color, current.color),
        backgroundColor: pick(style.backgroundColor, current.backgroundColor),
      });
      return false;
    }
    field.applyStyle(style, { range, operation: "set" });
    return true;
  });
}

// ------------------------------------------------------------------ controls --

function useLang(): Lang {
  const language = useEditorStore((store) => store.language);
  return language === "en" ? "en" : "zh";
}

/**
 * The bottom strip in document mode: the open formula's display style and font color (no copy button and no
 * background color since 2026-11-27, as in formula mode); the document's own buttons are at the top.
 */
export function DocumentControls() {
  const state = useDocumentEditorStore((store) => store.state);
  const lang = useLang();
  if (!state || !openFormulaId(state)) return <div className="formula-alignment-controls document-controls" />;
  const display = /^\s*\\displaystyle\b/.test(openDocumentFormula()?.field.value ?? "");
  return (
    <div className="formula-alignment-controls document-controls" role="toolbar" aria-label={t(lang, "Formula", "公式")}>
      <Button label={t(lang, "Display style (\\displaystyle)", "显示样式 (\\displaystyle)")} active={display} className="is-text-action" onClick={toggleDisplayStyle}>
        <span className="document-control-text">Σ→<span className="document-big-sigma">Σ</span></span>
      </Button>
      <Divider />
      <ColorMenuButton
        kind="color"
        lang={lang}
        value={null}
        label={t(lang, "Font color", "字体颜色")}
        title={t(lang, "Font color", "字体颜色")}
        onApply={(color) => setFormulaStyle({ color: color ?? "none" })}
      />
    </div>
  );
}

/** A key chord as the system writes it: "Shift-Mod-q" -> Ctrl+Shift+Q / ⇧⌘Q. */
function chord(spec: string) {
  const parts = spec.split("-");
  const key = parts.pop()!;
  const name = key.length === 1 ? key.toUpperCase() : key;
  const win = parts.map((part) => (part === "Mod" ? "Ctrl" : part)).concat(name).join("+");
  const symbol: Record<string, string> = { Ctrl: "⌃", Alt: "⌥", Shift: "⇧", Mod: "⌘" };
  const mac = ["Ctrl", "Alt", "Shift", "Mod"].filter((part) => parts.includes(part)).map((part) => symbol[part]).join("") + name;
  return onPlatform(win, mac);
}

/**
 * The document's own buttons, above the document, in one row (2026-11-27, the user's rule: similar features under
 * one button that says what it is): [段落▾] | B I U S, colours | [列表▾] [对齐▾] | [插入▾] | [页面▾].
 */
export function DocumentTextToolbar() {
  const view = useDocumentEditorStore((store) => store.view);
  const state = useDocumentEditorStore((store) => store.state);
  const lang = useLang();
  if (!state) return <div className="document-controls document-top-toolbar" />;
  const inMath = !!openFormulaId(state);
  const align = currentAlign(state);
  const list = lineListKind(state);
  const level = sectionLevel(state);
  const size = markValue(state, "fontSize", "size") ?? "normalsize";
  const color = markValue(state, "textColor", "color");
  const highlight = markValue(state, "highlight", "color");
  const settings = documentSettings(state.doc);
  const applySettings = (patch: Partial<DocumentSettings>) => run(view, setDocumentSettings(patch));
  // a value typed in a field: set without taking the focus from the field
  const typeSettings = (patch: Partial<DocumentSettings>) => {
    if (view) setDocumentSettings(patch)(view.state, view.dispatch);
  };
  const exec = (command: Command) => () => run(view, command);

  const paragraphLabel = level > 0 ? t(lang, `Heading ${level}`, `标题 ${level}`) : t(lang, "Body", "正文");
  const paragraphItems: HeaderMenuItem[] = [
    { kind: "radio", id: "body", label: t(lang, "Body text", "正文"), icon: <Pilcrow size={15} />, shortcut: chord("Mod-0"), checked: level === 0, onSelect: exec(setSourceHeading(0)) },
    ...[1, 2, 3].map((n): HeaderMenuItem => ({
      kind: "radio",
      id: `heading-${n}`,
      label: t(lang, `Heading ${n}`, `标题 ${n}`),
      icon: [<Heading1 size={15} />, <Heading2 size={15} />, <Heading3 size={15} />][n - 1],
      shortcut: chord(`Mod-${n}`),
      checked: level === n,
      onSelect: exec(setSourceHeading(n)),
    })),
    { kind: "divider", id: "d1" },
    { kind: "action", id: "quote", label: t(lang, "Quote", "引用"), icon: <TextQuote size={15} />, shortcut: chord("Shift-Mod-q"), onSelect: exec(toggleLineQuote) },
    { kind: "action", id: "code", label: t(lang, "Code block", "代码块"), icon: <SquareCode size={15} />, shortcut: onPlatform(chord("Shift-Mod-k"), chord("Alt-Mod-c")), onSelect: exec(insertCodeFence) },
  ];

  const listItems: HeaderMenuItem[] = [
    { kind: "check", id: "bullet", label: t(lang, "Bulleted list", "无序列表"), icon: <List size={15} />, shortcut: chord("Shift-Mod-]"), checked: list === "bullet", onSelect: exec(toggleLineList("bullet")) },
    { kind: "check", id: "ordered", label: t(lang, "Numbered list", "有序列表"), icon: <ListOrdered size={15} />, shortcut: chord("Shift-Mod-["), checked: list === "ordered", onSelect: exec(toggleLineList("ordered")) },
    { kind: "action", id: "task", label: t(lang, "Task list", "任务列表"), icon: <ListChecks size={15} />, shortcut: chord("Mod-l"), onSelect: exec(cycleLineTask) },
    { kind: "divider", id: "d1" },
    { kind: "action", id: "indent", label: t(lang, "Indent", "增加缩进"), icon: <IndentIncrease size={15} />, shortcut: chord("Mod-]"), onSelect: exec(indentLines) },
    { kind: "action", id: "outdent", label: t(lang, "Outdent", "减少缩进"), icon: <IndentDecrease size={15} />, shortcut: chord("Mod-["), onSelect: exec(outdentLines) },
  ];
  const ListIcon = list === "ordered" ? ListOrdered : List;

  const alignChoices = [
    ["left", AlignLeft, t(lang, "Align left", "左对齐"), "Shift-Mod-l"],
    ["center", AlignCenter, t(lang, "Centre", "居中"), "Shift-Mod-e"],
    ["right", AlignRight, t(lang, "Align right", "右对齐"), "Shift-Mod-r"],
    ["justify", AlignJustify, t(lang, "Justify", "两端对齐"), "Shift-Mod-j"],
  ] as const;
  const AlignIcon = (alignChoices.find(([value]) => value === align) ?? alignChoices[0])[1];
  const alignItems: HeaderMenuItem[] = alignChoices.map(([value, Icon, label, keys]) => ({
    kind: "radio",
    id: `align-${value}`,
    label,
    icon: <Icon size={15} />,
    shortcut: chord(keys),
    checked: align === value,
    onSelect: exec(setAlign(value)),
  }));

  const insertItems: HeaderMenuItem[] = [
    { kind: "action", id: "formula", label: t(lang, "Display formula", "行间公式"), icon: <Sigma size={15} />, shortcut: chord("Shift-Mod-m"), onSelect: exec(insertDisplayFormula) },
    {
      kind: "panel",
      id: "table",
      label: t(lang, "Table", "表格"),
      icon: <Table size={15} />,
      render: (close) =>
        isInTable(state) ? (
          <div className="document-menu-note">{t(lang, "Already in a table", "已在表格中")}</div>
        ) : (
          <TablePicker
            onPick={(rows, cols) => {
              close();
              run(view, insertTable(rows, cols));
            }}
          />
        ),
    },
    { kind: "action", id: "image", label: t(lang, "Image", "图片"), icon: <ImageIcon size={15} />, shortcut: chord("Shift-Mod-i"), onSelect: () => view && requestImage(view) },
    { kind: "action", id: "link", label: t(lang, "Link", "链接"), icon: <Link2 size={15} />, shortcut: chord("Mod-k"), onSelect: exec(insertSourceLink) },
    { kind: "action", id: "footnote", label: t(lang, "Footnote", "脚注"), icon: <Superscript size={15} />, shortcut: chord("Alt-Mod-f"), onSelect: exec(insertFootnote()) },
    {
      kind: "panel",
      id: "citation",
      label: t(lang, "Citation", "引用文献"),
      icon: <BookMarked size={15} />,
      render: (close) => <CitationPicker lang={lang} view={view} state={state} close={close} />,
    },
    { kind: "action", id: "divider", label: t(lang, "Divider", "分隔线"), icon: <SeparatorHorizontal size={15} />, onSelect: exec(insertDivider) },
  ];

  const named = chineseSizeName(bodyLayout(state.doc).fontSize);
  const pageItems: HeaderMenuItem[] = [
    {
      kind: "panel",
      id: "cjk-font",
      label: t(lang, "Chinese font", "中文字体"),
      icon: <span className="document-font-caption">{t(lang, "CJK", "中")}</span>,
      value: settings.cjkFont,
      render: (close) => <FontList lang={lang} cjkOnly value={settings.cjkFont} onPick={(cjkFont) => { close(); applySettings({ cjkFont }); }} />,
    },
    {
      kind: "panel",
      id: "latin-font",
      label: t(lang, "Latin font", "西文字体"),
      icon: <span className="document-font-caption">{t(lang, "Latin", "西")}</span>,
      value: settings.latinFont,
      render: (close) => <FontList lang={lang} cjkOnly={false} value={settings.latinFont} onPick={(latinFont) => { close(); applySettings({ latinFont }); }} />,
    },
    {
      kind: "panel",
      id: "size",
      label: t(lang, "Font size", "字号"),
      icon: <Type size={15} />,
      value: size !== "normalsize" ? `\\${size}` : lang === "en" ? `${formatPt(bodyLayout(state.doc).fontSize)} pt` : (named ?? `${formatPt(bodyLayout(state.doc).fontSize)} 磅`),
      render: (close) => (
        <SizeColumns
          lang={lang}
          body={bodyLayout(state.doc).fontSize}
          mark={size}
          close={close}
          onBody={(fontSize) => applySettings({ fontSize })}
          onMark={(name) => run(view, setAttrMark("fontSize", name === "normalsize" ? null : { size: name }))}
        />
      ),
    },
    { kind: "divider", id: "d1" },
    {
      kind: "panel",
      id: "page-setup",
      label: t(lang, "Page setup", "页面设置"),
      icon: <FileCog size={15} />,
      render: () => <PageSetup lang={lang} settings={settings} apply={applySettings} type={typeSettings} />,
    },
    {
      kind: "panel",
      id: "numbering",
      label: t(lang, "Numbering", "编号格式"),
      icon: <Hash size={15} />,
      render: () => <NumberingSetup lang={lang} settings={settings} apply={applySettings} />,
    },
    { kind: "divider", id: "d2" },
    {
      kind: "panel",
      id: "templates",
      label: t(lang, "Format templates", "格式模板"),
      icon: <LayoutTemplate size={15} />,
      render: () => <TemplateSetup lang={lang} format={formatOf(state.doc)} apply={(format) => run(view, applyFormat(format))} />,
    },
  ];

  // B I U S and the two colours folded into one category button when the window is too narrow for them
  // (the app header's last collapse level, styles/responsive.css)
  const formatChoices = [
    ["strong", Bold, t(lang, "Bold", "加粗"), "Mod-b", sourceBold],
    ["em", Italic, t(lang, "Italic", "斜体"), "Mod-i", toggleSourceFormat("em")],
    ["underline", Underline, t(lang, "Underline", "下划线"), "Mod-u", toggleSourceFormat("underline")],
    ["strike", Strikethrough, t(lang, "Strikethrough", "删除线"), "Shift-Alt-5", toggleSourceFormat("strike")],
  ] as const;
  const formatItems: HeaderMenuItem[] = [
    ...formatChoices.map(([mark, Icon, label, keys, command]): HeaderMenuItem => ({
      kind: "check",
      id: mark,
      label,
      icon: <Icon size={15} strokeWidth={2.2} />,
      shortcut: chord(keys),
      checked: sourceFormatActive(state, mark),
      onSelect: exec(command),
    })),
    { kind: "divider", id: "d1" },
    {
      kind: "panel",
      id: "text-color",
      label: t(lang, "Font color", "字体颜色"),
      icon: <FontColorIcon />,
      render: (close) => <ColorPaletteBody kind="color" lang={lang} value={color} onApply={(c) => { close(); run(view, setAttrMark("textColor", c ? { color: c } : null)); }} />,
    },
    {
      kind: "panel",
      id: "highlight",
      label: t(lang, "Highlight", "文字底色"),
      icon: <Highlighter size={15} strokeWidth={2} />,
      render: (close) => <ColorPaletteBody kind="backgroundColor" lang={lang} value={highlight} onApply={(c) => { close(); run(view, setAttrMark("highlight", c ? { color: c } : null)); }} />,
    },
  ];
  const formatOn = formatChoices.some(([mark]) => sourceFormatActive(state, mark));

  return (
    <div className={"document-controls document-top-toolbar" + (inMath ? " is-in-formula" : "")} role="toolbar" aria-label={t(lang, "Document", "文档")}>
      <HeaderMenu id="doc-paragraph" align="start" icon={level > 0 ? [<Heading1 size={15} />, <Heading2 size={15} />, <Heading3 size={15} />][Math.min(level, 3) - 1] : <Pilcrow size={15} />} label={paragraphLabel} title={t(lang, "Paragraph", "段落")} items={paragraphItems} />
      <Divider />
      <div className="document-format-buttons">
        <Button label={t(lang, `Bold (${chord("Mod-b")})`, `加粗 (${chord("Mod-b")})`)} active={sourceFormatActive(state, "strong")} onClick={() => run(view, sourceBold)}>
          <Bold size={15} strokeWidth={2.2} />
        </Button>
        <Button label={t(lang, `Italic (${chord("Mod-i")})`, `斜体 (${chord("Mod-i")})`)} active={sourceFormatActive(state, "em")} onClick={() => run(view, toggleSourceFormat("em"))}>
          <Italic size={15} strokeWidth={2.2} />
        </Button>
        <Button label={t(lang, `Underline (${chord("Mod-u")})`, `下划线 (${chord("Mod-u")})`)} active={sourceFormatActive(state, "underline")} onClick={() => run(view, toggleSourceFormat("underline"))}>
          <Underline size={15} strokeWidth={2.2} />
        </Button>
        <Button label={t(lang, `Strikethrough (${chord("Shift-Alt-5")})`, `删除线 (${chord("Shift-Alt-5")})`)} active={sourceFormatActive(state, "strike")} onClick={() => run(view, toggleSourceFormat("strike"))}>
          <Strikethrough size={15} strokeWidth={2.2} />
        </Button>
        <ColorMenuButton
          kind="color"
          lang={lang}
          value={color}
          label={t(lang, "Font color", "字体颜色")}
          title={t(lang, "Font color", "字体颜色")}
          onApply={(c) => run(view, setAttrMark("textColor", c ? { color: c } : null))}
        />
        <ColorMenuButton
          kind="backgroundColor"
          lang={lang}
          value={highlight}
          label={t(lang, "Highlight", "文字底色")}
          title={t(lang, "Highlight", "文字底色")}
          onApply={(c) => run(view, setAttrMark("highlight", c ? { color: c } : null))}
        />
      </div>
      <HeaderMenu id="doc-format" className="document-format-menu" align="start" icon={<CaseSensitive size={17} strokeWidth={2} />} label={t(lang, "Format", "格式")} active={formatOn} items={formatItems} />
      <Divider />
      <HeaderMenu id="doc-list" align="start" icon={<ListIcon size={15} />} label={t(lang, "List", "列表")} active={list !== null} items={listItems} />
      <HeaderMenu id="doc-align" align="start" icon={<AlignIcon size={15} />} label={t(lang, "Align", "对齐")} items={alignItems} />
      <Divider />
      <HeaderMenu id="doc-insert" align="start" icon={<SquarePlus size={15} />} label={t(lang, "Insert", "插入")} items={insertItems} />
      <HeaderMenu id="doc-page" align="start" icon={<FileText size={15} />} label={t(lang, "Page", "页面")} items={pageItems} />
    </div>
  );
}

/** Undo / redo of the document, for the main window's header (where formula mode has its own). */
export function DocumentHistoryButtons(props: { isEn: boolean }) {
  const view = useDocumentEditorStore((store) => store.view);
  const state = useDocumentEditorStore((store) => store.state);
  const { isEn } = props;
  return (
    <>
      <button
        type="button"
        className="icon-button"
        onMouseDown={keepFocus}
        onClick={() => run(view, undo)}
        disabled={!state || undoDepth(state) === 0}
        aria-label={isEn ? "Undo" : "撤销"}
        title={isEn ? `Undo (${onPlatform("Ctrl+Z", "⌘Z")})` : `撤销 (${onPlatform("Ctrl+Z", "⌘Z")})`}
      >
        <Undo2 size={17} />
      </button>
      <button
        type="button"
        className="icon-button"
        onMouseDown={keepFocus}
        onClick={() => run(view, redo)}
        disabled={!state || redoDepth(state) === 0}
        aria-label={isEn ? "Redo" : "重做"}
        title={isEn ? `Redo (${onPlatform("Ctrl+Y / Ctrl+Shift+Z", "⌘⇧Z")})` : `重做 (${onPlatform("Ctrl+Y / Ctrl+Shift+Z", "⌘⇧Z")})`}
      >
        <Redo2 size={17} />
      </button>
    </>
  );
}
