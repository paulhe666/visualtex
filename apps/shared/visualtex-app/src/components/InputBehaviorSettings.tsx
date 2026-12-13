import { useMemo, useState, type ReactNode } from "react";
import { MathPreview } from "./MathPreview";
import { ArrowRight, ChevronDown, ChevronUp, Search } from "lucide-react";
import type { InputBehaviorSettingKey } from "../types/formula";
import { useEditorStore } from "../stores/editorStore";
import { userLatexToStored } from "../math/examZhSymbols";
import {
  visualTexAutoEscapeInlineShortcuts,
  visualTexAutoEscapeShortcutGroups,
  type VisualTexInlineShortcutDefinition,
  type VisualTexInlineShortcutDefinitions,
} from "../editor/normalizeChineseLatex";

interface InputBehaviorOption {
  key: InputBehaviorSettingKey;
  titleZh: string;
  titleEn: string;
  descriptionZh: string;
  descriptionEn: string;
}

const AUTO_ESCAPE_OPTIONS: InputBehaviorOption[] = [
  {
    key: "autoEscapeShortcuts",
    titleZh: "常用数学快捷转义",
    titleEn: "Common math shortcuts",
    descriptionZh: "按确认转义键（默认 Space，可在快捷键设置中修改）只转换光标前的命令名：alpha→α、frac→分式，thetaalpha 只转换 alpha；紧接着按 Backspace 撤销。Tab、运算符和方向键不会转义；>=、-> 等符号组合即时转换",
    descriptionEn: "The confirm-escape key (Space by default, changeable in the shortcut settings) converts only the name right before the caret: alpha → α, frac → fraction, and thetaalpha converts only alpha; Backspace right after undoes it. Tab, operators and arrows never escape; symbol sequences such as >= and -> convert as typed",
  },
  {
    key: "autoUprightTypography",
    titleZh: "自动正体排版",
    titleEn: "Automatic upright typography",
    descriptionZh: "按 SI/ISO 规则把单位（km/h）、函数名（sin、lg(x)）、常数 e 和 i、微分 d、描述性下标（v_max）排成正体。关闭后完全不做正体判断；工具栏和候选框插入的内容不受影响",
    descriptionEn: "Sets units (km/h), function names (sin, lg(x)), the constants e and i, the differential d and descriptive subscripts (v_max) upright, following SI/ISO. Off: no upright judgment at all; toolbar and candidate insertions are unaffected",
  },
];

const CARET_BEHAVIOR_OPTIONS: InputBehaviorOption[] = [
  {
    key: "autoExitSuperscript",
    titleZh: "上标输入后跳出",
    titleEn: "Exit superscript after input",
    descriptionZh: "输入一个字符或一个工具栏符号后返回主公式区域；开头的负号等待下一个字符，用 {…} 可输入多个字符",
    descriptionEn: "Return to the main formula after one character or toolbar symbol; a leading minus waits for the next one, and {…} holds several",
  },
  {
    key: "autoExitSubscript",
    titleZh: "下标输入后跳出",
    titleEn: "Exit subscript after input",
    descriptionZh: "输入一个字符或一个工具栏符号后返回主公式区域；开头的负号等待下一个字符，用 {…} 可输入多个字符",
    descriptionEn: "Return to the main formula after one character or toolbar symbol; a leading minus waits for the next one, and {…} holds several",
  },
  {
    key: "autoExitAccent",
    titleZh: "重音内容输入后跳出",
    titleEn: "Exit accent after input",
    descriptionZh: "适用于 hat、bar、vec、tilde、dot 等包裹结构",
    descriptionEn: "Applies to hat, bar, vec, tilde, dot and similar accents",
  },
  {
    key: "autoExitWrapperCommand",
    titleZh: "字体命令输入后跳出",
    titleEn: "Exit font command after input",
    descriptionZh: "开启时输入一个字符后自动结束；关闭后可连续输入，并按 Enter 确认 mathbb、mathbf、mathcal 等字体作用域",
    descriptionEn: "When enabled, exit after one character; when disabled, keep typing and press Enter to confirm mathbb, mathbf, mathcal and similar font scopes",
  },
];

function shortcutLatex(definition: VisualTexInlineShortcutDefinition) {
  return typeof definition === "string" ? definition : definition.value;
}

function shortcutAfter(definition: VisualTexInlineShortcutDefinition) {
  return typeof definition === "string" ? "" : definition.after ?? "";
}

function previewLatex(definition: VisualTexInlineShortcutDefinition) {
  // what the word turns into: cong and sim in the spelling the user writes
  return userLatexToStored(shortcutLatex(definition)).replaceAll("#?", "\\square");
}

function readActiveInlineShortcuts(): VisualTexInlineShortcutDefinitions {
  return { ...visualTexAutoEscapeInlineShortcuts };
}

function ShortcutOutput({ definition }: { definition: VisualTexInlineShortcutDefinition }) {
  useEditorStore((state) => state.examZhSymbols);
  const latex = previewLatex(definition);
  return (
    <span className="auto-escape-map-output-formula">
      <MathPreview latex={latex} staticLayout />
    </span>
  );
}

// Settings > Formula editor (2026-11-27: was a header popover; a preference is no toolbar button). The mappings
// list opens in place under the switches.
export function InputBehaviorSettings() {
  const [mappingsOpen, setMappingsOpen] = useState(false);
  const [mappingQuery, setMappingQuery] = useState("");
  const [activeShortcutDefinitions, setActiveShortcutDefinitions] =
    useState<VisualTexInlineShortcutDefinitions>(() => readActiveInlineShortcuts());
  const language = useEditorStore((state) => state.language);
  const inputBehavior = useEditorStore((state) => state.inputBehavior);
  const setInputBehavior = useEditorStore((state) => state.setInputBehavior);
  const isEn = language === "en";

  const filteredShortcutGroups = useMemo(() => {
    const query = mappingQuery.trim().toLocaleLowerCase();
    const seen = new Set<string>();
    const groups = visualTexAutoEscapeShortcutGroups.map((group) => {
      const entries = Object.keys(group.shortcuts)
        .filter((shortcut) => shortcut in activeShortcutDefinitions)
        .map((shortcut) => [shortcut, activeShortcutDefinitions[shortcut]] as const);
      entries.forEach(([shortcut]) => seen.add(shortcut));
      return { ...group, entries };
    });
    const otherEntries = Object.entries(activeShortcutDefinitions).filter(
      ([shortcut]) => !seen.has(shortcut),
    );
    if (otherEntries.length > 0) {
      groups.push({
        id: "other",
        titleZh: "其他内置映射",
        titleEn: "Other built-in mappings",
        shortcuts: {},
        entries: otherEntries,
      });
    }
    return groups
      .map((group) => ({
        ...group,
        entries: group.entries.filter(([shortcut, definition]) => {
          if (!query) return true;
          return (
            shortcut.toLocaleLowerCase().includes(query) ||
            shortcutLatex(definition).toLocaleLowerCase().includes(query)
          );
        }),
      }))
      .filter((group) => group.entries.length > 0);
  }, [activeShortcutDefinitions, mappingQuery]);

  const mappingCount = useMemo(
    () => filteredShortcutGroups.reduce((sum, group) => sum + group.entries.length, 0),
    [filteredShortcutGroups],
  );

  const switchRow = (option: InputBehaviorOption, secondary?: ReactNode) => (
    <label className="switch-row" key={option.key} data-input-behavior={option.key}>
      <span>
        <strong>{isEn ? option.titleEn : option.titleZh}</strong>
        {secondary}
      </span>
      <input
        type="checkbox"
        checked={inputBehavior[option.key]}
        onChange={(event) => setInputBehavior(option.key, event.target.checked)}
      />
      <span className="switch-control" />
    </label>
  );

  return (
    <>
      <div className="settings-group input-behavior-settings">
        <h4>{isEn ? "Automatic conversion" : "输入自动转义"}</h4>
        {AUTO_ESCAPE_OPTIONS.map((option) =>
          switchRow(
            option,
            option.key === "autoEscapeShortcuts" ? (
              <button
                type="button"
                className="input-behavior-map-button"
                data-open-auto-escape-map
                aria-expanded={mappingsOpen}
                onClick={(event) => {
                  // the button sits inside the switch's label: no toggle
                  event.preventDefault();
                  if (!mappingsOpen) setActiveShortcutDefinitions(readActiveInlineShortcuts());
                  setMappingsOpen((value) => !value);
                  setMappingQuery("");
                }}
              >
                {mappingsOpen ? (isEn ? "Hide mappings" : "收起映射") : isEn ? "View mappings" : "查看映射"}
                {mappingsOpen ? <ChevronUp size={13} aria-hidden="true" /> : <ChevronDown size={13} aria-hidden="true" />}
              </button>
            ) : null,
          ),
        )}
        {mappingsOpen && (
          <div className="auto-escape-mappings" data-auto-escape-mappings>
            <label className="auto-escape-map-search">
              <Search size={14} aria-hidden="true" />
              <input
                value={mappingQuery}
                onChange={(event) => setMappingQuery(event.target.value)}
                placeholder={isEn ? "Search input or LaTeX" : "搜索输入或 LaTeX"}
                aria-label={isEn ? "Search conversion mappings" : "搜索自动转义映射"}
                autoFocus
              />
              <span className="auto-escape-map-count">{mappingCount}</span>
            </label>
            <div className="auto-escape-map-groups">
              {filteredShortcutGroups.map((group) => (
                <section className="auto-escape-map-group" key={group.id}>
                  <div className="auto-escape-map-group-heading">
                    <strong>{isEn ? group.titleEn : group.titleZh}</strong>
                    {group.entries.some(([, definition]) => shortcutAfter(definition)) ? (
                      <span>{isEn ? "context" : "有前置条件"}</span>
                    ) : null}
                  </div>
                  <div className="auto-escape-map-grid">
                    {group.entries.map(([shortcut, definition]) => (
                      <div
                        className="auto-escape-map-row"
                        key={shortcut}
                        data-auto-escape-shortcut={shortcut}
                        data-auto-escape-output={shortcutLatex(definition)}
                        data-auto-escape-after={shortcutAfter(definition)}
                        title={`${shortcut} → ${shortcutLatex(definition)}${
                          shortcutAfter(definition) ? ` · after: ${shortcutAfter(definition)}` : ""
                        }`}
                      >
                        <span className="auto-escape-map-input-wrap">
                          <code className="auto-escape-map-input">{shortcut}</code>
                          {shortcutAfter(definition) ? (
                            <span
                              className="auto-escape-condition-mark"
                              aria-label={isEn ? "Has context condition" : "有前置条件"}
                            />
                          ) : null}
                        </span>
                        <ArrowRight size={13} aria-hidden="true" />
                        <span className="auto-escape-map-output">
                          <ShortcutOutput definition={definition} />
                        </span>
                      </div>
                    ))}
                  </div>
                </section>
              ))}
              {filteredShortcutGroups.length === 0 ? (
                <div className="auto-escape-map-empty">
                  {isEn ? "No matching mapping" : "没有匹配的映射"}
                </div>
              ) : null}
            </div>
          </div>
        )}
      </div>
      <div className="settings-group input-behavior-settings">
        <h4>{isEn ? "Caret auto-exit" : "光标自动跳出"}</h4>
        {CARET_BEHAVIOR_OPTIONS.map((option) => switchRow(option))}
      </div>
    </>
  );
}
