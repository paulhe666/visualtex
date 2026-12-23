import type { Selector } from '../public/commands';
import { splitGraphemes } from '../core/grapheme-splitter';
import { Atom } from '../core/atom';

import { keyboardEventToChar, keyboardEventToString } from '../editor/keyboard';
import { getInlineShortcut } from '../editor/shortcuts';
import { getCommandForKeybinding } from '../editor/keybindings';
import {
  getActiveKeyboardLayout,
  validateKeyboardLayout,
} from '../editor/keyboard-layout';

import { moveAfterParent } from '../editor-model/commands-move';
import { range } from '../editor-model/selection-utils';

import { complete, removeSuggestion, updateAutocomplete } from './autocomplete';
import { getLatexGroupBody } from './mode-editor-latex';
import { getDefinition } from '../latex-commands/definitions-utils';
import { requestUpdate } from './render';
import type { _Mathfield } from './mathfield-private';
import { removeIsolatedSpace, smartMode } from './smartmode';
import { ModeEditor } from './mode-editor';
import type { ParseMode, Style } from '../public/core-types';
import type { _Model } from '../editor-model/model-private';
import { LeftRightAtom } from '../atoms/leftright';
import { RIGHT_DELIM, LEFT_DELIM } from '../core/delimiters';
import { mightProducePrintableCharacter } from '../ui/events/utils';
import { computeInsertStyle } from './styling';
import {
  visualTexEditingCore,
  visualTexLateFunctions,
} from './visualtex-hooks';
import { LatexGroupAtom, LatexAtom } from '../atoms/latex';
import {
  visualTexStructuralSlotStillOccupied,
  visualTexRestoreStructuralPlaceholder,
  visualTexShouldRetainStructuralPlaceholder,
} from '../editor-model/delete';
import {
  LATEX_COMMANDS,
  MATH_SYMBOLS,
  visualTexCompletionInfo,
} from '../latex-commands/definitions-utils';
import { parseLatex } from '../core/parser';
import { hideSuggestionPopover } from '../editor/suggestion-popover';
import { visualTexIsBoundedOperatorParent } from '../editor-model/commands-move';
import {
  applyInputJudgment as visualTexApplyInputJudgment,
  escapeWordAtEnd as visualTexEscapeWordAtEnd,
  revertedWords as visualTexRevertedWords,
  visualTexSourceWrapperKindsData,
  visualTexSourceWrapperCanonicalTargetsData,
} from 'virtual:visualtex-kernel-host';
import { register } from '../editor/commands';
import {
  visualTexCandidateIndexForDigit,
  visualTexCandidatePanelOpen,
} from '../latex-commands/definitions-utils';
import {
  visualTexFreshStructuralSlot,
  type VisualTexStructuralSlot,
} from '../editor-model/delete';
import { getLatexGroup } from './mode-editor-latex';
import { visualTexIsWrapper, visualTexLiveStructuralSlot, visualTexSameStructuralBranch } from '../editor-model/delete';
import {
  visualTexRestoreTemplateRelations,
  visualTexTemplateRelationOffsets,
  visualTexTypeOverTemplateRelation,
} from './template-relations';

// src/editor-mathfield/keyboard-input.ts
export function visualTexCaretIsInsideTextRun(model: _Model): boolean {
  // VisualTeX editing core (text.ts): between two characters of one run
  return model.selectionIsCollapsed && visualTexEditingCore.inTextRun(model, model.position);
}
/**
 * Text commands (\text, \textbf, ...) picked or typed: an explicit switch to text, which holds until the caret moves
 * (docs/editing-core/DESIGN.md §6.6). The command was inserted bare, with nothing in it, and what was typed next went
 * into the formula as math (2026-11-26).
 */
export const VISUALTEX_TEXT_MODE_COMMANDS: Record<string, Style> = {
  "\\text": {},
  "\\textrm": {},
  "\\textnormal": {},
  "\\textup": {},
  "\\mbox": {},
  "\\textbf": { fontSeries: "b" },
  "\\textit": { fontShape: "it" },
  "\\textsf": { fontFamily: "sans-serif" },
  "\\texttt": { fontFamily: "monospace" },
};
export function visualTexHoldTextMode(mathfield: _Mathfield, command: string): boolean {
  const style = VISUALTEX_TEXT_MODE_COMMANDS[command];
  if (!style) return false;
  const { model } = mathfield;
  if (!model.selectionIsCollapsed) model.collapseSelection("forward");
  mathfield.switchMode("text");
  // (the style is kept here: the command that ran this clears the field's style for the next input)
  mathfield.visualTexHeldText = { anchor: model.at(model.position), textStyle: style };
  return true;
}
/** Whether held text mode still holds: the caret is where the switch was, or at the end of the run typed there. */
export function visualTexTextModeHeld(mathfield: _Mathfield): boolean {
  const held = mathfield.visualTexHeldText;
  if (!held) return false;
  const { model } = mathfield;
  const at = model.selectionIsCollapsed ? model.at(model.position) : undefined;
  // (at the switch, or at the end of the run typed there; not at its start once there is one: Home went back there)
  let atom = at?.rightSibling?.mode === "text" ? undefined : at;
  while (atom && atom !== held.anchor && atom.mode === "text") atom = atom.leftSibling;
  if (atom && atom === held.anchor) return true;
  mathfield.visualTexHeldText = null;
  return false;
}
export function visualTexNormalizeTextBoundaryMode(mathfield: _Mathfield, forceMath = false): boolean {
  const { model } = mathfield;
  if (model.mode !== "text" || !model.selectionIsCollapsed) return false;
  // MathLive stores a caret at the offset of the atom to its left. A caret is
  // genuinely inside prose only when both sides belong to the same text run.
  // Every other text-adjacent position is a math boundary in VisualTeX.
  if (forceMath) mathfield.visualTexHeldText = null;
  if (!forceMath && (visualTexCaretIsInsideTextRun(model) || visualTexTextModeHeld(mathfield))) return false;
  model.mode = "math";
  return true;
}

/**
 * Handler in response to a keystroke event (or to a virtual keyboard keycap
 * with a `key` property).
 *
 * Return `false` if the event has been handled as a shortcut or command and
 * needs no further processing.
 *
 * Return `true` if the event should be handled as a regular textual input.
 *
 *
 * ## Theory of Operation
 *
 * When the user types on the keyboard, printable keys (i.e. not arrows, shift,
 * escape, etc...) are captured in a `inlineShortcutBuffer`.
 *
 * The buffer is used to determine if the user intended to type an
 * inline shortcut (e.g. "pi" for `\pi`) or a multichar symbol.
 *
 * Characters are added to this buffer while the user type printable characters
 * consecutively. If the user change selection (with the mouse, or by
 * navigating with the keyboard), if an unambiguous match for the buffer is
 * found, the buffer is cleared.
 *
 * Associated with this buffer are `states`
 *
 */
export function onKeystroke(
  mathfield: _Mathfield,
  evt: KeyboardEvent
): boolean {
  const { model } = mathfield;
  visualTexNormalizeTextBoundaryMode(mathfield);
  let keystroke = keyboardEventToString(evt);
  // Right or Tab at the end of the held text run: back to math where the caret is
  if ((keystroke === "[ArrowRight]" || keystroke === "[Tab]") && model.mode === "text" &&
      visualTexTextModeHeld(mathfield) && model.at(model.position)?.rightSibling?.mode !== "text") {
    mathfield.visualTexHeldText = null;
    model.mode = "math";
    if (evt.preventDefault) { evt.preventDefault(); evt.stopPropagation(); }
    requestUpdate(mathfield);
    return false;
  }
  if (keystroke === "[Tab]" && model.mode === "latex")
    keystroke = mathfield.visualTexSourceWrapper && !visualTexCandidatePanelOpen(mathfield) ? "[Enter]" : "[Space]";
  if (evt.isTrusted) {
    validateKeyboardLayout(evt);
    const activeLayout = getActiveKeyboardLayout();
    if (mathfield.keyboardLayout !== activeLayout.id) {
      mathfield.keyboardLayout = activeLayout.id;
      mathfield._keybindings = void 0;
    }
  }
  clearTimeout(mathfield.inlineShortcutBufferFlushTimer);
  mathfield.inlineShortcutBufferFlushTimer = 0;
  if (evt.isTrusted && evt.defaultPrevented) {
    mathfield.flushInlineShortcutBuffer();
    return false;
  }
  // VisualTeX kernel: a key that finishes a typed word runs the input
  // judgment first (part-021); the Space that finished a converted word and
  // the Backspace that reverted one are used up here.
  if (visualTexJudgeKeystroke(mathfield, evt, keystroke)) {
    mathfield.flushInlineShortcutBuffer();
    if (evt.preventDefault) {
      evt.preventDefault();
      evt.stopPropagation();
    }
    return false;
  }
  let shortcut: string | undefined;
  let shortcutLength = 0;
  let selector: Selector | '' | [Selector, ...any[]] = '';
  let stateIndex = 0;
  const buffer = mathfield.inlineShortcutBuffer;
  let placeholderReplaced = false;
  mathfield.visualTexPendingPlaceholderSelection = null;
  if (mathfield.isSelectionEditable && model.selectionIsPlaceholder && mightProducePrintableCharacter(evt)) {
    const selected = model.at(Math.max(model.position, model.anchor));
    // A direct glyph replacement is not a continuation of a previous raw command.
    mathfield.visualTexPendingStructuralCommandSlot = null;
    mathfield.visualTexPendingPlaceholderSelection = {
      position: Math.min(model.position, model.anchor),
      style: { ...selected.style },
      slot: visualTexFreshStructuralSlot(selected),
    };
    // Keep the placeholder alive until the actual insert transaction.
    // If beforeinput is cancelled, the model must remain byte-for-byte unchanged.
    mathfield.flushInlineShortcutBuffer();
    placeholderReplaced = true;
  }
  if (mathfield.isSelectionEditable) {
    if (model.mode === "math" && (!model.selectionIsPlaceholder || placeholderReplaced)) {
      if (keystroke === "[Backspace]") {
        if (mathfield.undoManager.lastOp === "insert-shortcut")
          selector = "undo";
        else buffer.pop();
      } else if (!mightProducePrintableCharacter(evt)) {
        mathfield.flushInlineShortcutBuffer();
      } else {
        const c = keyboardEventToChar(evt);
        const keystrokes = [
          ...buffer[buffer.length - 1]?.keystrokes ?? [],
          c
        ];
        buffer.push({
          state: model.getState(),
          keystrokes,
          leftSiblings: getLeftSiblings(mathfield),
          templateRelations: visualTexTemplateRelationOffsets(model)
        });
        shortcutLength = 0;
        let candidate = "";
        while (!shortcut && shortcutLength < keystrokes.length) {
          stateIndex = buffer.length - (keystrokes.length - shortcutLength);
          candidate = keystrokes.slice(shortcutLength).join("");
          shortcut = getInlineShortcut(
            buffer[stateIndex].leftSiblings,
            candidate,
            mathfield.options.inlineShortcuts
          );
          if (!shortcut && /^[a-zA-Z][a-zA-Z0-9]+?([_\^][a-zA-Z0-9\*\+\-]+?)?$/.test(candidate))
            shortcut = mathfield.options.onInlineShortcut(mathfield, candidate);
          shortcutLength += 1;
        }
        mathfield.flushInlineShortcutBuffer({ defer: true });
      }
    }
    if (mathfield.options.smartMode) {
      if (shortcut) {
        mathfield.switchMode("math");
      } else if (smartMode(mathfield, keystroke, evt)) {
        mathfield.switchMode(
          ({ math: "text", text: "math" } as Record<string, ParseMode>)[model.mode]
        );
        selector = "";
      }
    }
  }
  if (!shortcut) {
    if (!selector) {
      selector = getCommandForKeybinding(
        mathfield.keybindings,
        model.mode,
        evt
      );
    }
    // VisualTeX persistent variant input (source wrapper): Enter commits it,
    // Backspace in an empty one cancels it. Every other Enter belongs to the
    // editor (VisualTeX editing core, keys.ts).
    if (mathfield.visualTexSourceWrapper &&
        (keystroke === "[Enter]" || keystroke === "[Return]")) {
      const visualTexCommittedSourceWrapper = visualTexCommitSourceWrapper(mathfield);
      if (visualTexCommittedSourceWrapper) {
        mathfield.snapshot("insert-source-wrapper");
        mathfield.model.announce("replacement");
      }
      if (evt.preventDefault) evt.preventDefault();
      if (evt.stopPropagation) evt.stopPropagation();
      return false;
    }
    if (mathfield.visualTexSourceWrapper && keystroke === "[Backspace]" &&
        visualTexSourceWrapperContent(mathfield.visualTexSourceWrapper) === "") {
      visualTexCancelSourceWrapper(mathfield);
      mathfield.snapshot("delete-source-wrapper");
      if (evt.preventDefault) evt.preventDefault();
      if (evt.stopPropagation) evt.stopPropagation();
      return false;
    }
    const visualTexPickedCandidate = visualTexCandidateIndexForDigit(mathfield, evt);
    if (visualTexPickedCandidate === -2) {
      if (evt.preventDefault) { evt.preventDefault(); evt.stopPropagation(); }
      return false;
    }
    if (visualTexPickedCandidate >= 0) {
      mathfield.suggestionIndex = visualTexPickedCandidate;
      keystroke = "[Space]";
    }
    if (keystroke === "[Space]" && model.mode === "latex" && mathfield.visualTexSourceWrapper) {
      const visualTexState = mathfield.visualTexSourceWrapper;
      const visualTexGroup = getLatexGroup(model);
      if (visualTexGroup === visualTexState.group) {
        const visualTexAcceptedSuggestion = visualTexAcceptSourceWrapperCompletion(mathfield);
        visualTexSyncSourceWrapper(mathfield);
        const visualTexContent = visualTexSourceWrapperContent(visualTexState);
        const visualTexCanCommit = visualTexSourceWrapperAutoExitEnabled(mathfield, visualTexState) &&
          (Array.from(visualTexContent || "").length === 1 || visualTexSourceWrapperSimpleCommand(mathfield, visualTexContent || ""));
        if (visualTexCanCommit) {
          visualTexCommitSourceWrapper(mathfield);
          mathfield.snapshot("insert-source-wrapper");
          mathfield.model.announce("replacement");
        } else if (visualTexAcceptedSuggestion) {
          mathfield.snapshot("insert-latex-suggestion");
          requestUpdate(mathfield);
        }
        mathfield.dirty = true;
        mathfield.scrollIntoView();
        if (evt.preventDefault) { evt.preventDefault(); evt.stopPropagation(); }
        return false;
      }
    }
    if (keystroke === "[Space]" && model.mode === "latex") {
      if (complete(mathfield, "accept-all")) {
        mathfield.dirty = true;
        mathfield.scrollIntoView();
        if (evt.preventDefault) {
          evt.preventDefault();
          evt.stopPropagation();
        }
        return false;
      }
    }
    if ((!selector || keystroke === "[Space]") && model.mode === "math") {
      if (keystroke === "[Space]") {
        mathfield.styleBias = "none";
        mathfield.flushInlineShortcutBuffer();
        if (mathfield.options.mathModeSpace) {
          ModeEditor.insert(model, mathfield.options.mathModeSpace, {
            format: "latex",
            mode: "math"
          });
          mathfield.snapshot("insert-space");
          selector = "";
          mathfield.dirty = true;
          mathfield.scrollIntoView();
          if (evt.preventDefault) {
            evt.preventDefault();
            evt.stopPropagation();
          }
          return false;
        }
      }
      if ((model.at(model.position)?.isDigit()) && globalThis.MathfieldElement.decimalSeparator === "," && keyboardEventToChar(evt) === ",")
        selector = "insertDecimalSeparator";
    }
  }
  if (!shortcut && !selector) {
    if (visualTexScriptBrace(mathfield, keyboardEventToChar(evt))) {
      mathfield.dirty = true;
      mathfield.scrollIntoView();
      if (evt.preventDefault) evt.preventDefault();
      return false;
    }
    if (!model.mathfield.smartFence) {
      const { parent: parent2 } = model.at(model.position);
      if (parent2 instanceof LeftRightAtom && parent2.rightDelim === "?" && model.at(model.position).isLastSibling && /^[)}\]|]$/.test(keystroke)) {
        mathfield.snapshot();
        parent2.isDirty = true;
        parent2.rightDelim = keystroke;
        model.position += 1;
        model.selectionDidChange();
        model.contentDidChange({
          data: keyboardEventToChar(evt),
          inputType: "insertText"
        });
        mathfield.snapshot("insert-fence");
        mathfield.dirty = true;
        mathfield.scrollIntoView();
        if (evt.preventDefault) evt.preventDefault();
        return false;
      }
      if (!model.selectionIsCollapsed) {
        const fence = keyboardEventToChar(evt);
        if (fence === "(" || fence === "{" || fence === "[") {
          const lDelim = { "(": "(", "{": "\\lbrace", "[": "\\lbrack" }[fence];
          const rDelim = { "(": ")", "{": "\\rbrace", "[": "\\rbrack" }[fence];
          const [start, end] = range(model.selection);
          mathfield.snapshot();
          model.position = end;
          ModeEditor.insert(model, rDelim, { format: "latex" });
          model.position = start;
          ModeEditor.insert(model, lDelim, { format: "latex" });
          model.setSelection(start + 1, end + 1);
          model.contentDidChange({
            data: fence,
            inputType: "insertText"
          });
          mathfield.snapshot("insert-fence");
          mathfield.dirty = true;
          mathfield.scrollIntoView();
          if (evt.preventDefault) evt.preventDefault();
          return false;
        }
      }
    } else if (insertSmartFence(
      model,
      keyboardEventToChar(evt),
      computeInsertStyle(mathfield)
    )) {
      mathfield.dirty = true;
      mathfield.scrollIntoView();
      if (evt.preventDefault) evt.preventDefault();
      return false;
    }
    return true;
  }
  const child = model.at(Math.max(model.position, model.anchor));
  const { parent } = child;
  if (selector === "moveAfterParent" && parent instanceof LeftRightAtom && child.isLastSibling && mathfield.options.smartFence && parent.rightDelim === "?") {
    mathfield.snapshot();
    parent.rightDelim = parent.matchingRightDelim();
    parent.isDirty = true;
    model.contentDidChange({ inputType: "insertText" });
    mathfield.snapshot("insert-fence");
  }
  mathfield.keyboardDelegate.cancelComposition();
  if (selector) mathfield.executeCommand(selector);
  else if (shortcut) {
    const style = computeInsertStyle(mathfield);
    model.setState(buffer[stateIndex].state);
    visualTexRestoreTemplateRelations(model, buffer[stateIndex].templateRelations);
    let keystrokes = buffer[buffer.length - 1].keystrokes;
    keystrokes = keystrokes.slice(shortcutLength - 1);
    for (const c of keystrokes) {
      ModeEditor.insert(model, c, {
        silenceNotifications: true,
        style
      });
    }
    mathfield.snapshot(`insert-shortcut`);
    model.setState(buffer[stateIndex].state);
    visualTexRestoreTemplateRelations(model, buffer[stateIndex].templateRelations);
    model.deferNotifications(
      {
        content: true,
        selection: true,
        data: shortcut,
        type: "insertText"
      },
      () => {
        ModeEditor.insert(model, shortcut, { format: "latex", style });
        removeIsolatedSpace(mathfield.model);
        // x-> before a template's \to: past it (template-relations.ts); the typed sequence is used up
        if (visualTexTypeOverTemplateRelation(model)) mathfield.flushInlineShortcutBuffer();
        if (shortcut.endsWith(" ")) {
          mathfield.switchMode("text");
          ModeEditor.insert(model, " ", { style, mode: "text" });
        }
        mathfield.snapshot();
        if (!model.selectionIsCollapsed) mathfield.flushInlineShortcutBuffer();
        return true;
      }
    );
    mathfield.dirty = true;
    model.announce("replacement");
  }
  mathfield.scrollIntoView();
  if (evt.preventDefault) evt.preventDefault();
  return false;
}

/**
 * Detect if the content before the cursor matches a scientific notation pattern.
 * Returns the match information if found, null otherwise.
 *
 * Pattern: digits + (e|E) + optional(+|-) + digits
 * Examples: 3.14e2, 5E-3, 1.23e+10
 */
function detectScientificNotation(model: _Model): {
  startOffset: number;
  endOffset: number;
  significand: string;
  exponent: string;
} | null {
  const { position } = model;

  // Get atoms at and to the left of the cursor
  // We need to check from position (not position-1) because when a non-inserting
  // character like space is pressed, the cursor doesn't advance
  let offset = position;
  const atoms: Atom[] = [];

  // Collect atoms going backwards from cursor position
  // Include digits, decimal points, 'e'/'E', and +/- signs
  while (offset > 0) {
    const atom = model.at(offset);
    const value = atom.value;

    // Only collect atoms that could be part of scientific notation
    if (
      atom.type === 'mord' ||
      (atom.type === 'mbin' &&
        (value === '+' || value === '-' || value === '\u2212'))
    ) {
      atoms.unshift(atom);
      offset--;
    } else break;
  }

  if (atoms.length === 0) return null;

  // Build the string from atoms
  const text = atoms.map((a) => a.value).join('');

  // Match scientific notation pattern: significand e|E [+|-] exponent
  // Respect the localized decimal separator
  const separator = globalThis.MathfieldElement?.decimalSeparator ?? '.';
  const separatorRegex = separator === '.' ? '\\.' : ',';
  // Use non-capturing group (?:...) to avoid shifting match groups
  const pattern = new RegExp(
    `^(\\d+(?:${separatorRegex}\\d*)?)[eE]([+\\-\u2212]?)(\\d+)$`
  );
  const match = text.match(pattern);

  if (!match) return null;

  const significand = match[1];
  const sign = match[2];
  const exponentDigits = match[3];
  const exponent = sign + exponentDigits;

  return {
    startOffset: offset,
    endOffset: position,
    significand,
    exponent,
  };
}

/**
 * Apply the scientific notation template to format the detected pattern.
 * Template uses #1 for significand and #2 for exponent.
 */
function applyScientificNotationTemplate(
  significand: string,
  exponent: string
): string | null {
  const template = globalThis.MathfieldElement?.scientificNotationTemplate;

  // Validate template
  if (
    !template ||
    template === '' ||
    !template.includes('#1') ||
    !template.includes('#2')
  )
    return null;

  // Replace placeholders
  let result = template.replace('#1', significand);
  result = result.replace('#2', exponent);

  return result;
}

/**
 * Check if scientific notation should be formatted and apply the template if applicable.
 * This is called when a non-digit character is typed or after a timeout.
 */
function formatScientificNotationIfApplicable(mathfield: _Mathfield): boolean {
  const { model } = mathfield;

  // Only format in math mode
  if (model.mode !== 'math') return false;

  // Detect scientific notation pattern
  const match = detectScientificNotation(model);
  if (!match) return false;

  // Apply template
  const formatted = applyScientificNotationTemplate(
    match.significand,
    match.exponent
  );
  if (!formatted) return false;

  // Replace the matched range with the formatted template
  model.deferNotifications(
    { content: true, selection: true, type: 'insertText' },
    () => {
      // Select the scientific notation atoms
      model.selection = {
        ranges: [[match.startOffset, match.endOffset]],
        direction: 'forward',
      };

      // Insert the formatted template
      ModeEditor.insert(model, formatted, {
        insertionMode: 'replaceSelection',
        selectionMode: 'after',
      });
    }
  );

  mathfield.snapshot('format-scientific-notation');
  mathfield.dirty = true;
  mathfield.scrollIntoView();

  return true;
}

/**
 * This handler is invoked when text has been input with an input method.
 * As a result, `text` can be a sequence of characters to be inserted.
 * @param {object} options
 * @param {boolean} options.focus - If true, the mathfield will be focused
 * @param {boolean} options.feedback - If true, provide audio and haptic feedback
 * @param {boolean} options.simulateKeystroke - If true, generate some synthetic
 * keystrokes (useful to trigger inline shortcuts, for example)
 * @private
 */
export function onInput(
  mathfield: _Mathfield,
  text: string,
  options?: {
    focus?: boolean;
    mode?: ParseMode;
    simulateKeystroke?: boolean;
  }
): void {
  const { model } = mathfield;
  visualTexNormalizeTextBoundaryMode(mathfield);
  if (!mathfield.isSelectionEditable) {
    model.announce("plonk");
    return;
  }
  options ??= {};
  if (options.focus) mathfield.focus();
  if (typeof options.mode === "string") {
    mathfield.switchMode(options.mode);
    mathfield.snapshot();
  }
  const graphemes = splitGraphemes(text);
  if (options.simulateKeystroke) {
    let handled = true;
    for (const c of graphemes) {
      if (onKeystroke(mathfield, new KeyboardEvent("keypress", { key: c })))
        handled = false;
    }
    if (handled) return;
  }
  if (model.mode === "latex") {
    model.deferNotifications(
      { content: true, selection: true, data: text, type: "insertText" },
      () => {
        removeSuggestion(mathfield);
        for (const c of graphemes)
          ModeEditor.insert(model, c, { insertionMode: "replaceSelection" });
        mathfield.snapshot("insert-latex");
        updateAutocomplete(mathfield);
      }
    );
    if (text === "}") {
      const latexBody = getLatexGroupBody(model);
      const latex = latexBody.map((x) => x.value).join("");
      const commandMatch = latex.match(/^\\([a-zA-Z]+)/);
      if (commandMatch) {
        const commandName = "\\" + commandMatch[1];
        const def = getDefinition(commandName, "math");
        if ((def?.definitionType) === "function") {
          const mandatoryArgCount = def.params.filter(
            (p) => !p.isOptional
          ).length;
          if (mandatoryArgCount > 0) {
            let depth = 0;
            let completedBraces = 0;
            let inCommandName = true;
            for (let i = 0; i < latex.length; i++) {
              const char = latex[i];
              if (inCommandName) {
                if (char === "\\" || /[a-zA-Z]/.test(char)) continue;
                inCommandName = false;
              }
              if (char === "{") depth++;
              else if (char === "}") {
                depth--;
                if (depth === 0) completedBraces++;
              }
            }
            if (depth === 0 && completedBraces === mandatoryArgCount) {
              if (complete(mathfield, "accept-all")) {
                mathfield.dirty = true;
                mathfield.scrollIntoView();
                return;
              }
            }
          }
        }
      }
    }
  } else if (model.mode === "text") {
    // VisualTeX: text after a math atom does not take its style (a variant, italic); the run a text command started
    // takes the command's style (\textbf)
    const heldStyle = visualTexTextModeHeld(mathfield) ? mathfield.visualTexHeldText!.textStyle : {};
    const left = model.at(model.position);
    const inherited = model.selectionIsCollapsed && left?.mode !== "text" ? {} : getSelectionStyle(model);
    const style = { ...inherited, ...heldStyle, ...mathfield.defaultStyle };
    for (const c of graphemes)
      ModeEditor.insert(model, c, { style, insertionMode: "replaceSelection" });
    mathfield.snapshot("insert-text");
  } else if (model.mode === "math")
    for (const c of graphemes) insertMathModeChar(mathfield, c);
  mathfield.dirty = true;
  mathfield.scrollIntoView();
}

// VisualTeX kernel: the input judgment. One routine and one dictionary
// (apps/shared/visualtex-app/src/editor/inputJudgment.ts) decide what is set upright (units, function
// names, constants, labels, the differential d), automatically, once a word
// is finished: by a key that is not a letter, a caret move, or leaving the
// field. Quick escapes (alpha -> \alpha) happen only on the confirm-escape
// key (Space by default) and only for the name right before the caret. The
// host sets visualTexJudgmentSettings = { upright, escapes, escapeKey } from
// the editor's two switches and its shortcut settings.
/** The key that confirms a quick escape; null turns quick escapes off */
export type VisualTexEscapeKey = {
  code: string;
  ctrlKey?: boolean;
  altKey?: boolean;
  shiftKey?: boolean;
  metaKey?: boolean;
} | null;
/** The editor element: the host gives the judgment's switches */
type VisualTexJudgingHost = HTMLElement & {
  visualTexJudgmentSettings?: { upright?: boolean; escapes?: boolean; escapeKey?: VisualTexEscapeKey };
};
const VISUALTEX_DEFAULT_ESCAPE_KEY: VisualTexEscapeKey = { code: "Space" };
export function visualTexJudgmentSettings(mathfield: _Mathfield): {
  upright: boolean;
  escapes: boolean;
  escapeKey: VisualTexEscapeKey;
} {
  const settings = (mathfield.host as VisualTexJudgingHost | undefined)
    ?.visualTexJudgmentSettings;
  return {
    upright: (settings?.upright) !== false,
    escapes: (settings?.escapes) !== false,
    escapeKey: settings?.escapeKey === undefined ? VISUALTEX_DEFAULT_ESCAPE_KEY : settings.escapeKey
  };
}
function visualTexIsEscapeKey(mathfield: _Mathfield, evt: KeyboardEvent): boolean {
  const key = visualTexJudgmentSettings(mathfield).escapeKey;
  return Boolean(key) && evt.code === key!.code &&
    Boolean(evt.ctrlKey) === Boolean(key!.ctrlKey) && Boolean(evt.altKey) === Boolean(key!.altKey) &&
    Boolean(evt.shiftKey) === Boolean(key!.shiftKey) && Boolean(evt.metaKey) === Boolean(key!.metaKey);
}
// A Latin letter typed in the default math style. Letters typed after the
// first carry variant "normal", which is still the default (italic);
// \mathrm letters add an upright variantStyle.
export function visualTexIsPlainLetter(atom: Atom | undefined): atom is Atom {
  return Boolean(atom) && atom!.type === "mord" && atom!.mode === "math" && /^[A-Za-z]$/.test(atom!.value || "") && (!atom!.style.variant || atom!.style.variant === "normal") && !atom!.style.variantStyle;
}
// The plain (italic) Latin letters right before the caret.
export function visualTexWordBeforeCaret(model: _Model): string {
  let text = "";
  let atom = model.at(model.position);
  while (visualTexIsPlainLetter(atom)) {
    text = atom.value + text;
    atom = atom.leftSibling;
  }
  return text;
}
// The Latin letters right before the caret in any style (km stays km when
// it only turns upright).
export function visualTexLettersBeforeCaret(model: _Model): string {
  let text = "";
  let atom = model.at(model.position);
  while (atom && atom.type === "mord" && /^[A-Za-z]$/.test(atom.value || "")) {
    text = atom.value + text;
    atom = atom.leftSibling;
  }
  return text;
}
export function visualTexSetJudgedValue(mathfield: _Mathfield, latex: string): void {
  const model = mathfield.model;
  // VisualTeX editing core (restore.ts): the caret follows its atom, or goes
  // after the conversion that replaced it
  const caret = visualTexEditingCore.captureCaret(model);
  mathfield.setValue(latex, {
    mode: "math",
    format: "latex",
    insertionMode: "replaceAll",
    selectionMode: "after"
  });
  visualTexEditingCore.restoreCaret(model, caret);
}
/**
 * Applies the automatic input judgment (upright typography) to the whole
 * formula. `finishing`: the word at the caret is finished too. `typed: false`
 * judges like stored LaTeX. Quick escapes never happen here: only the
 * confirm-escape key does them (visualTexEscapeAtCaret). Returns whether the
 * formula changed.
 */
export function visualTexJudgeInput(
  mathfield: _Mathfield,
  options?: { typed?: boolean; finishing?: boolean }
): boolean {
  const model = mathfield.model;
  if (model.mode !== "math" || !model.selectionIsCollapsed || !mathfield.isSelectionEditable) return false;
  const settings = visualTexJudgmentSettings(mathfield);
  const typed = (options?.typed) !== false;
  const judgment = {
    upright: settings.upright,
    escapes: false,
    typed,
    deferLetterRuns: !(options?.finishing) && visualTexWordBeforeCaret(model) !== "",
    // the words the user turned back to letters, and those the formula had when it was opened, stay as typed
    keep: mathfield.visualTexKeptWords
  };
  const before = model.getValue();
  // a formula not edited since it was set keeps its letters as they are
  if (before === mathfield.visualTexUnjudged) return false;
  visualTexForgetGoneWords(mathfield, before);
  const after = visualTexApplyInputJudgment(before, judgment);
  if (after === before) return false;
  const revert = visualTexApplyInputJudgment(before, { ...judgment, revert: true });
  visualTexSetJudgedValue(mathfield, after);
  mathfield.visualTexLastJudgment = {
    after: model.getValue(),
    before,
    revert,
    position: model.position
  };
  return true;
}
// Backspace right after a conversion puts back the letters as they were typed
// (plain ln, no command around them) and keeps those words as typed in this
// formula from then on (visualTexKeptWords). (It used to leave \mathit{ln}:
// the text italic, not the letters' own, as the mark that kept them.)
function visualTexPutBackTypedLetters(mathfield: _Mathfield, last: NonNullable<_Mathfield["visualTexLastJudgment"]>): void {
  const words = visualTexRevertedWords(last.before, last.revert);
  mathfield.visualTexKeptWords = new Set([...(mathfield.visualTexKeptWords ?? []), ...words]);
  visualTexSetJudgedValue(mathfield, last.before);
}
export function visualTexRevertLastJudgment(mathfield: _Mathfield): boolean {
  const last = mathfield.visualTexLastJudgment;
  mathfield.visualTexLastJudgment = void 0;
  const model = mathfield.model;
  if (!last || !model.selectionIsCollapsed) return false;
  if (model.getValue() === last.after && model.position === last.position) {
    visualTexPutBackTypedLetters(mathfield, last);
    return true;
  }
  // "ln_": the "_" that finished the word opened a subscript on the converted word. Backspace in that script, still
  // empty, gives the letters back with the script open (ln_{}): what is typed next is the script, as was meant.
  // (Backspace there deleted the converted function and its script, the letters too.)
  const script = last.script;
  if (!script || !last.atom) return false;
  const branch = script === "_" ? "subscript" : "superscript";
  const here = model.at(model.position);
  if (here?.type !== "first" || here.parent !== last.atom || here.parentBranch !== branch) return false;
  if ((last.atom.branch(branch) ?? []).some((atom) => atom.type !== "first")) return false;
  if (model.getValue().replace(`${script}{}`, "") !== last.after) return false;
  visualTexPutBackTypedLetters(mathfield, last);
  mathfield.executeCommand(script === "_" ? "moveToSubscript" : "moveToSuperscript");
  return true;
}
// A kept word the formula no longer has is forgotten: typed again later, it is judged as any word is (a row emptied
// and typed anew is a new formula). The differential's "d" stays while a d is there.
export function visualTexForgetGoneWords(mathfield: _Mathfield, latex: string): void {
  const kept = mathfield.visualTexKeptWords;
  if (!kept?.size) return;
  for (const word of [...kept]) {
    const present = word === "d" ? /(?<![A-Za-z\\])d/ : new RegExp(`(?<![A-Za-z\\\\])${word}(?![A-Za-z])`);
    if (!/^[A-Za-z]+$/.test(word) || !present.test(latex)) kept.delete(word);
  }
}
// (read through a function: the caller cleared it just before a call that may set it again)
function visualTexLastJudgmentOf(mathfield: _Mathfield) {
  return mathfield.visualTexLastJudgment;
}
// The atom is a digit, or a space right after one (30 deg).
function visualTexFollowsNumber(atom: Atom | undefined): boolean {
  const isDigit = (candidate: Atom | undefined) =>
    Boolean(candidate) && candidate!.mode === "math" && /^[0-9]$/.test(candidate!.value || "");
  if (isDigit(atom)) return true;
  const isSpace = Boolean(atom) && (atom!.type === "space" || atom!.value === " " || atom!.command === "\\ ");
  return isSpace && isDigit(atom!.leftSibling);
}
/**
 * The confirm-escape key: the name the plain letters right before the caret
 * end with becomes its command, and nothing else changes (thetaalpha ->
 * theta\alpha; sin stays for automatic upright typography). Works the same
 * in any structure: only those letter atoms are replaced. A template (frac)
 * leaves the caret in its first slot. Returns whether it escaped something.
 */
export function visualTexEscapeAtCaret(mathfield: _Mathfield): boolean {
  const model = mathfield.model;
  if (model.mode !== "math" || !model.selectionIsCollapsed || !mathfield.isSelectionEditable) return false;
  if (!visualTexJudgmentSettings(mathfield).escapes) return false;
  const letters = visualTexWordBeforeCaret(model);
  if (!letters) return false;
  const end = model.position;
  const beforeWord = model.at(end - letters.length);
  const escape = visualTexEscapeWordAtEnd(letters, visualTexFollowsNumber(beforeWord));
  if (!escape || escape.length < 1 || escape.length > letters.length) return false;
  const from = end - escape.length;
  const typed = letters.slice(letters.length - escape.length);
  const lastOffsetBefore = model.lastOffset;
  model.setSelection(from, end);
  ModeEditor.insert(model, escape.latex, {
    format: "latex",
    mode: "math",
    insertionMode: "replaceSelection",
    selectionMode: /\\placeholder/.test(escape.latex) ? "placeholder" : "after",
    visualTexPreserveStyle: true
  });
  mathfield.snapshot("insert-shortcut");
  mathfield.visualTexLastEscape = {
    value: model.getValue(),
    position: model.position,
    anchor: model.anchor,
    from,
    length: model.lastOffset - lastOffsetBefore + escape.length,
    typed
  };
  mathfield.dirty = true;
  mathfield.scrollIntoView();
  return true;
}
// Backspace right after a quick escape restores the letters it replaced, in
// whatever structure it happened, as long as nothing changed since.
export function visualTexRevertLastEscape(mathfield: _Mathfield): boolean {
  const last = mathfield.visualTexLastEscape;
  mathfield.visualTexLastEscape = void 0;
  const model = mathfield.model;
  if (!last || model.getValue() !== last.value || model.position !== last.position || model.anchor !== last.anchor)
    return false;
  model.setSelection(last.from, last.from + last.length);
  ModeEditor.insert(model, last.typed, {
    format: "latex",
    mode: "math",
    insertionMode: "replaceSelection",
    selectionMode: "after",
    visualTexPreserveStyle: true
  });
  mathfield.snapshot("delete");
  mathfield.dirty = true;
  mathfield.scrollIntoView();
  return true;
}
/**
 * Called for every keystroke before MathLive handles it. Returns true when
 * the keystroke was used up: the confirm-escape key that escaped a name, or
 * the Backspace that reverted an escape or an upright conversion. Any other
 * key that finishes a word runs the automatic upright typography and goes on.
 */
export function visualTexJudgeKeystroke(
  mathfield: _Mathfield,
  evt: KeyboardEvent,
  keystroke: string
): boolean {
  const model = mathfield.model;
  if (model.mode !== "math" || evt.isComposing) return false;
  if (keystroke === "[Backspace]")
    return visualTexRevertLastEscape(mathfield) || visualTexRevertLastJudgment(mathfield);
  const key = evt.key ?? "";
  if (/^(?:Shift|Control|Alt|Meta|CapsLock|Process|Dead|Unidentified)$/.test(key)) return false;
  mathfield.visualTexLastJudgment = void 0;
  mathfield.visualTexLastEscape = void 0;
  if (visualTexIsEscapeKey(mathfield, evt) && visualTexEscapeAtCaret(mathfield)) return true;
  if (evt.ctrlKey || evt.metaKey || evt.altKey) return false;
  if (/^[A-Za-z]$/.test(key) || key === "Delete") return false;
  const wordBefore = visualTexWordBeforeCaret(model);
  if (!visualTexJudgeInput(mathfield, { finishing: true })) return false;
  // "_" or "^" goes on to open that script on the converted word: Backspace in it, while it is empty, still gives
  // the letters back (visualTexRevertLastJudgment).
  const judged = visualTexLastJudgmentOf(mathfield);
  if (judged && (key === "_" || key === "^")) {
    judged.script = key;
    judged.atom = model.at(model.position);
  }
  // The word became a function name (sin x): the Space that finished it is
  // not inserted. A unit keeps its letters (3 km h) and its Space.
  if (!wordBefore || visualTexLettersBeforeCaret(model).endsWith(wordBefore)) return false;
  return keystroke === "[Space]";
}

register(
  {
    visualTexJudgeInput: (mathfield: _Mathfield, options) => visualTexJudgeInput(mathfield, options),
  },
  { target: 'mathfield' }
);

function getLeftSiblings(mf: _Mathfield): Atom[] {
  const model = mf.model;

  const result: Atom[] = [];
  let atom = model.at(Math.min(model.position, model.anchor));
  while (atom.type !== 'first') {
    result.push(atom);
    atom = atom.leftSibling!;
  }

  return result;
}

/** VisualTeX: a command typed in the LaTeX box around its argument (\mathbf{...}), not yet committed */
export type VisualTexSourceWrapperState = {
  command: string;
  kind: string;
  group: LatexGroupAtom;
  structuralSlot: VisualTexStructuralSlot | null;
};

export const VISUALTEX_SOURCE_WRAPPER_KINDS = visualTexSourceWrapperKindsData;
export const VISUALTEX_SOURCE_WRAPPER_CANONICAL_TARGETS = visualTexSourceWrapperCanonicalTargetsData;
export function visualTexCanonicalVariantInputCommand(command: string): string {
  return VISUALTEX_SOURCE_WRAPPER_CANONICAL_TARGETS[command] || command;
}
export function visualTexSourceWrapperKind(command: string): string | null {
  const canonical = visualTexCanonicalVariantInputCommand(command);
  return VISUALTEX_SOURCE_WRAPPER_KINDS[command] ||
    VISUALTEX_SOURCE_WRAPPER_KINDS[canonical] || null;
}
export function visualTexIsAccentSourceCommand(command: string): boolean {
  return visualTexSourceWrapperKind(command) === "accent";
}
export function visualTexSourceWrapperTemplate(input: unknown): { command: string; kind: string } | null {
  if (typeof input !== "string") return null;
  const match = input.match(/^(\\[a-zA-Z]+)\{\\placeholder\{\}\}$/);
  if (!match) return null;
  const command = visualTexCanonicalVariantInputCommand(match[1]);
  const kind = visualTexSourceWrapperKind(command);
  return kind ? { command, kind } : null;
}
export function visualTexSourceWrapperRaw(state: VisualTexSourceWrapperState | null | undefined): string | null {
  const group = state?.group;
  if (!group?.parent) return null;
  return (group.body || []).filter((atom) => atom.type === "latex" && !(atom as LatexAtom).isSuggestion).map((atom) => atom.value).join("");
}
export function visualTexSourceWrapperContent(state: VisualTexSourceWrapperState | null | undefined): string | null {
  const raw = visualTexSourceWrapperRaw(state);
  const prefix = state?.command + "{";
  if (raw == null || !raw.startsWith(prefix) || !raw.endsWith("}")) return null;
  return raw.slice(prefix.length, -1);
}
export function visualTexSyncSourceWrapper(mathfield: _Mathfield): void {
  let state = mathfield.visualTexSourceWrapper;
  if (state) {
    const group = state.group;
    const offset = group?.parent ? mathfield.model.offsetOf(group) : -1;
    if (!group?.parent || offset < 0 || mathfield.model.at(offset) !== group) {
      mathfield.visualTexSourceWrapper = null;
      state = null;
    }
  }
  const host = mathfield.host;
  if (!host) return;
  const content = state ? visualTexSourceWrapperContent(state) : null;
  if (state && content != null) {
    host.dataset.visualtexSourceWrapperCommand = state.command;
    host.dataset.visualtexSourceWrapperKind = state.kind;
    host.dataset.visualtexSourceWrapperContent = content;
  } else {
    delete host.dataset.visualtexSourceWrapperCommand;
    delete host.dataset.visualtexSourceWrapperKind;
    delete host.dataset.visualtexSourceWrapperContent;
  }
}
export function visualTexSourceWrapperAutoExitEnabled(
  mathfield: _Mathfield,
  state: VisualTexSourceWrapperState | null | undefined
): boolean {
  if (state?.kind === "accent") return (mathfield.host == null ? void 0 : mathfield.host.dataset.visualtexAutoExitAccent) === "true";
  return (mathfield.host == null ? void 0 : mathfield.host.dataset.visualtexAutoExitWrapperCommand) !== "false";
}
export function visualTexSourceWrapperCaretIsInside(
  mathfield: _Mathfield,
  state: VisualTexSourceWrapperState | null | undefined
): boolean {
  const current = mathfield.model.at(mathfield.model.position);
  return Boolean(state?.group?.parent && (current === state.group || current?.parent === state.group));
}
/** An atom inside the wrapper's source */
export function visualTexSourceWrapperOwnsAtom(
  state: VisualTexSourceWrapperState | null | undefined,
  atom: Atom | undefined | null
): boolean {
  return Boolean(state?.group?.parent && atom?.parent === state.group);
}
type VisualTexExitSelection = { anchorAtom: Atom | undefined; positionAtom: Atom | undefined } | null;
/** The selection outside the wrapper the caret moved to (null when it is in the wrapper) */
function visualTexCaptureSourceWrapperExitSelection(
  model: _Model,
  state: VisualTexSourceWrapperState
): VisualTexExitSelection {
  const anchorAtom = model.at(model.anchor);
  const positionAtom = model.at(model.position);
  if (anchorAtom === state.group || positionAtom === state.group ||
      visualTexSourceWrapperOwnsAtom(state, anchorAtom) ||
      visualTexSourceWrapperOwnsAtom(state, positionAtom)) return null;
  return { anchorAtom, positionAtom };
}
function visualTexRestoreSourceWrapperExitSelection(model: _Model, selection: VisualTexExitSelection): boolean {
  if (!selection?.anchorAtom || !selection?.positionAtom) return false;
  const anchor = model.offsetOf(selection.anchorAtom);
  const position = model.offsetOf(selection.positionAtom);
  if (anchor < 0 || position < 0) return false;
  const savedSilence = model.silenceNotifications;
  model.silenceNotifications = true;
  model.setSelection(anchor, position);
  model.silenceNotifications = savedSilence;
  return true;
}
export function visualTexStartSourceWrapper(
  model: _Model,
  input: string,
  structuralSlot: VisualTexStructuralSlot | null = null
): boolean {
  const mathfield = model.mathfield;
  // a wrapper left behind by the caret is finished before a new one starts
  if (mathfield.visualTexSourceWrapper) {
    visualTexFinalizeSourceWrapperOnCaretExit(mathfield);
    if (mathfield.visualTexSourceWrapper) return false;
  }
  const info = visualTexSourceWrapperTemplate(input);
  if (!info) return false;
  const shell = info.command + "{}";
  const group = new LatexGroupAtom(shell);
  const cursor = model.at(model.position);
  if (!cursor?.parent) return false;
  cursor.parent.addChildAfter(group, cursor);
  const latexAtoms = (group.body || []).filter((atom) => atom.type === "latex");
  const close = latexAtoms[latexAtoms.length - 1];
  const beforeClose = close?.leftSibling;
  if (!close || !beforeClose) {
    group.parent?.removeChild(group);
    return false;
  }
  const state = { command: info.command, kind: info.kind, group, structuralSlot };
  group.visualTexSourceWrapper = state;
  if (structuralSlot) group.visualTexStructuralSlot = structuralSlot;
  mathfield.visualTexSourceWrapper = state;
  // Keep the raw-shell selection private until the matching input event
  // has updated host state. Publishing selection first can make a host
  // render stale content and replace this live LatexGroup.
  const visualTexSavedSilence = model.silenceNotifications;
  model.silenceNotifications = true;
  model.mode = "latex";
  model.position = model.offsetOf(beforeClose);
  model.silenceNotifications = visualTexSavedSilence;
  if (!visualTexSavedSilence) mathfield.visualTexDeferredSelectionAfterInput = true;
  visualTexSyncSourceWrapper(mathfield);
  model.contentDidChange({ data: shell, inputType: "insertText" });
  requestUpdate(mathfield);
  return true;
}
/**
 * A typed accent (\hat{a}, \overline{x}, \vec{v}...) whose body a deletion emptied goes back to the source shell it
 * was typed as: \hat{} with the caret between its braces, exactly as right after typing \hat, not an empty accent
 * with a placeholder. (One with scripts keeps its placeholder: the shell has no place for them.)
 */
export function visualTexReopenEmptiedSourceWrapper(model: _Model): boolean {
  const mathfield = model.mathfield;
  if (mathfield.visualTexSourceWrapper) return false;
  const at = model.at(model.position);
  const owner = at?.parent;
  if (!owner?.parent || at.parentBranch !== "body" || !owner.command) return false;
  if (!visualTexIsAccentSourceCommand(owner.command)) return false;
  const body = owner.branch("body") ?? [];
  if (body.some((atom) => atom.type !== "first" && atom.type !== "placeholder")) return false;
  if (!owner.hasEmptyBranch("superscript") || !owner.hasEmptyBranch("subscript")) return false;
  const shell = owner.command + "{}";
  const group = new LatexGroupAtom(shell);
  const parent = owner.parent;
  const left = owner.leftSibling;
  const structuralSlot = visualTexLiveStructuralSlot(owner);
  parent.removeChild(owner);
  parent.addChildAfter(group, left);
  const latexAtoms = (group.body || []).filter((atom) => atom.type === "latex");
  const beforeClose = latexAtoms[latexAtoms.length - 1]?.leftSibling;
  if (!beforeClose) return false;
  const state = { command: owner.command, kind: "accent", group, structuralSlot };
  group.visualTexSourceWrapper = state;
  if (structuralSlot) group.visualTexStructuralSlot = structuralSlot;
  mathfield.visualTexSourceWrapper = state;
  const savedSilence = model.silenceNotifications;
  model.silenceNotifications = true;
  model.mode = "latex";
  model.position = model.offsetOf(beforeClose);
  model.silenceNotifications = savedSilence;
  visualTexSyncSourceWrapper(mathfield);
  model.contentDidChange({ data: shell, inputType: "deleteContentBackward" });
  requestUpdate(mathfield);
  return true;
}
export function visualTexClearSourceWrapper(mathfield: _Mathfield): void {
  if (!mathfield.visualTexSourceWrapper) return;
  mathfield.visualTexSourceWrapper = null;
  visualTexSyncSourceWrapper(mathfield);
}
export function visualTexCancelSourceWrapper(
  mathfield: _Mathfield,
  { preserveSelection = false } = {}
): boolean {
  const state = mathfield.visualTexSourceWrapper;
  const group = state?.group;
  if (!state || !group?.parent) { visualTexClearSourceWrapper(mathfield); return false; }
  const model = mathfield.model;
  const preservedSelection = preserveSelection
    ? visualTexCaptureSourceWrapperExitSelection(model, state)
    : null;
  const parent = group.parent;
  const branch = group.parentBranch;
  const left = group.leftSibling;
  parent.removeChild(group);
  model.mode = "math";
  model.position = Math.max(0, model.offsetOf(left));
  visualTexClearSourceWrapper(mathfield);
  if (state.structuralSlot?.parent &&
      !visualTexStructuralSlotStillOccupied(state.structuralSlot.parent, state.structuralSlot.branch, state.structuralSlot)) {
    visualTexRestoreStructuralPlaceholder(model, state.structuralSlot.parent, state.structuralSlot.branch, state.structuralSlot.after, true, state.structuralSlot);
  } else if (visualTexShouldRetainStructuralPlaceholder(parent, branch) && parent.hasEmptyBranch(branch)) {
    visualTexRestoreStructuralPlaceholder(model, parent, branch, left);
  }
  visualTexRestoreSourceWrapperExitSelection(model, preservedSelection);
  mathfield.stopCoalescingUndo();
  requestUpdate(mathfield);
  // the host hears that the shell went away
  const visualTexSavedSilence = model.silenceNotifications;
  model.silenceNotifications = false;
  model.contentDidChange({ data: "", inputType: "deleteContentBackward" });
  model.silenceNotifications = visualTexSavedSilence;
  return true;
}
export function visualTexSourceWrapperSimpleCommand(mathfield: _Mathfield, content: string): boolean {
  if (!/^\\[a-zA-Z]+\*?$/.test(content)) return false;
  const native = LATEX_COMMANDS[content];
  if (MATH_SYMBOLS[content]) return true;
  if (native && !(native.params || []).some((param) => !(param as any).optional)) return true;
  const macro = mathfield.options.macros?.[content.slice(1)];
  return typeof macro === "string" && !/#\d/.test(macro);
}
export function visualTexCommitSourceWrapper(
  mathfield: _Mathfield,
  { requireComplete = false, notify = true, preserveSelection = false } = {}
): boolean {
  const state = mathfield.visualTexSourceWrapper;
  const group = state?.group;
  if (!state || !group?.parent) { visualTexClearSourceWrapper(mathfield); return false; }
  const content = visualTexSourceWrapperContent(state);
  if (!content) return false;
  if (requireComplete && Array.from(content).length !== 1 && !visualTexSourceWrapperSimpleCommand(mathfield, content)) return false;
  const model = mathfield.model;
  const preservedSelection = preserveSelection
    ? visualTexCaptureSourceWrapperExitSelection(model, state)
    : null;
  let command = state.command;
  if (command === "\\mathcal" && /^[a-z]$/.test(content)) command = "\\mathscr";
  const latex = command + "{" + content + "}";
  const parsed = parseLatex(latex, { context: mathfield.context });
  if (!parsed?.length) return false;
  const parent = group.parent;
  const left = group.leftSibling;
  parent.removeChild(group);
  const last = parent.addChildrenAfter(parsed, left);
  if (state.structuralSlot) {
    for (const atom of parsed) atom.visualTexStructuralSlot = state.structuralSlot;
  }
  const visualTexSavedSilence = model.silenceNotifications;
  model.silenceNotifications = true;
  model.mode = "math";
  model.position = model.offsetOf(last);
  model.silenceNotifications = visualTexSavedSilence;
  visualTexClearSourceWrapper(mathfield);
  if (!preserveSelection && state.structuralSlot && !model.selectionIsPlaceholder)
    visualTexAutoExitAfterComposition(mathfield, state.structuralSlot);
  visualTexRestoreSourceWrapperExitSelection(model, preservedSelection);
  if (notify && !visualTexSavedSilence)
    mathfield.visualTexDeferredSelectionAfterInput = true;
  mathfield.stopCoalescingUndo();
  requestUpdate(mathfield);
  if (notify) model.contentDidChange({ data: latex, inputType: "insertText" });
  return true;
}
/** Commits the wrapper (cancels an empty one) */
export function visualTexFinalizeSourceWrapper(
  mathfield: _Mathfield,
  { preserveSelection = false, notify = false } = {}
): boolean {
  const state = mathfield.visualTexSourceWrapper;
  if (!state?.group?.parent) { visualTexClearSourceWrapper(mathfield); return false; }
  const content = visualTexSourceWrapperContent(state);
  if (!content) return visualTexCancelSourceWrapper(mathfield, { preserveSelection });
  return visualTexCommitSourceWrapper(mathfield, { preserveSelection, notify });
}
/** The caret left the wrapper (click, arrow, editing core move): the wrapper is finished where it is */
export function visualTexFinalizeSourceWrapperOnCaretExit(mathfield: _Mathfield): boolean {
  const state = mathfield.visualTexSourceWrapper;
  if (!state || mathfield.visualTexCompositionSourceWrapper === state ||
      visualTexSourceWrapperCaretIsInside(mathfield, state)) return false;
  return visualTexFinalizeSourceWrapper(mathfield, { preserveSelection: true, notify: false });
}
/**
 * A symbol put in whole while a source wrapper is open (a toolbar tile, the Greek hotkey, an input method's α): its
 * LaTeX joins the wrapper's source, and a source that is then one symbol finishes the wrapper as a typed character does
 * (then the step after every insert). Those paths went past the wrapper: the toolbar's α replaced \hat{} (the accent
 * was lost), the hotkey was not taken, an input method's α was dropped (the source is ASCII LaTeX) (2026-11-26).
 * False: no wrapper open at the caret, or not one symbol (a template with slots).
 */
export function visualTexInsertIntoSourceWrapper(mathfield: _Mathfield, latex: string): boolean {
  const state = mathfield.visualTexSourceWrapper;
  if (!state || !visualTexSourceWrapperCaretIsInside(mathfield, state)) return false;
  const source = latex.trim();
  if (!source || source.includes("\\placeholder") || !(Array.from(source).length === 1 || visualTexSourceWrapperSimpleCommand(mathfield, source)))
    return false;
  const model = mathfield.model;
  if (!model.selectionIsCollapsed) model.collapseSelection("forward");
  const saved = model.silenceNotifications;
  model.silenceNotifications = true;
  ModeEditor.insert(model, source, { mode: "latex", insertionMode: "replaceSelection", selectionMode: "after" });
  model.silenceNotifications = saved;
  model.mode = "latex";
  visualTexSyncSourceWrapper(mathfield);
  const content = visualTexSourceWrapperContent(state) ?? "";
  const whole = Array.from(content).length === 1 || visualTexSourceWrapperSimpleCommand(mathfield, content);
  if (visualTexSourceWrapperAutoExitEnabled(mathfield, state) && whole &&
      visualTexCommitSourceWrapper(mathfield, { requireComplete: true, notify: false }) && !state.structuralSlot)
    visualTexAutoExitAfterSymbol(mathfield, model.at(model.position));
  mathfield.snapshot("insert-source-wrapper");
  model.contentDidChange({ data: source, inputType: "insertText" });
  requestUpdate(mathfield);
  return true;
}
export function visualTexMaybeAutoCommitSourceWrapper(mathfield: _Mathfield): boolean {
  const state = mathfield.visualTexSourceWrapper;
  if (!state || mathfield.visualTexCompositionCommit || !visualTexSourceWrapperCaretIsInside(mathfield, state)) return false;
  if (!visualTexSourceWrapperAutoExitEnabled(mathfield, state)) { visualTexSyncSourceWrapper(mathfield); return false; }
  const content = visualTexSourceWrapperContent(state);
  visualTexSyncSourceWrapper(mathfield);
  if (content == null || Array.from(content).length !== 1 || content === "\\") return false;
  if (!visualTexCommitSourceWrapper(mathfield, { requireComplete: true, notify: false })) return false;
  // \mathcal{H} is one symbol: the script it went into is left as after a typed letter (a wrapper typed into a
  // placeholder was left by the commit already). It stayed open: U_{\mathcal{H}12} (2026-11-26).
  if (!state.structuralSlot) visualTexAutoExitAfterSymbol(mathfield, mathfield.model.at(mathfield.model.position));
  return true;
}
export function visualTexAcceptSourceWrapperCompletion(mathfield: _Mathfield): boolean {
  const state = mathfield.visualTexSourceWrapper;
  const completion = mathfield.visualTexCompletion;
  if (!state?.group?.parent || completion?.group !== state.group) return false;
  const selected = completion!.suggestions?.[mathfield.suggestionIndex];
  if (!selected) return false;
  const info = visualTexCompletionInfo(mathfield, selected);
  const token = (info?.command || selected).match(/^\\[a-zA-Z]+\*?/)?.[0];
  if (!token) return false;
  const model = mathfield.model;
  let atom = model.at(model.position);
  while (atom instanceof LatexAtom && /^[a-zA-Z\*]$/.test(atom.value)) atom = atom.leftSibling;
  if (!(atom instanceof LatexAtom) || atom.value !== "\\" || atom.parent !== state.group) return false;
  const first = atom;
  const commandAtoms = [first];
  atom = first.rightSibling;
  while (atom instanceof LatexAtom && /^[a-zA-Z\*]$/.test(atom.value)) { commandAtoms.push(atom); atom = atom.rightSibling; }
  const left = first.leftSibling;
  if (!left) return false;
  for (const item of commandAtoms) state.group.removeChild(item);
  const visualTexTemplate = selected.startsWith(token) ? selected : token;
  const visualTexSource = visualTexTemplate.replace(/\\placeholder\{\}/g, "");
  const replacement = [...visualTexSource].map((value) => new LatexAtom(value));
  const last = state.group.addChildrenAfter(replacement, left);
  const visualTexEmptyArgument = visualTexSource.indexOf("{}");
  const visualTexCaretAtom = visualTexEmptyArgument >= 0
    ? replacement[visualTexEmptyArgument]
    : last;
  model.position = model.offsetOf(visualTexCaretAtom);
  mathfield.visualTexCompletion = null;
  hideSuggestionPopover(mathfield);
  visualTexSyncSourceWrapper(mathfield);
  model.contentDidChange({ data: visualTexSource, inputType: "insertText" });
  requestUpdate(mathfield);
  return true;
}
/**
 * One symbol went in whole (a typed character, a command's symbol, a finished \mathcal{H}): the accent and then the
 * script it is in are left, as the settings say ("after one character or toolbar symbol").
 */
export function visualTexAutoExitAfterSymbol(mathfield: _Mathfield, atom: Atom | undefined): boolean {
  if (visualTexAutoExitAccentAfterDirectInput(mathfield, atom)) {
    visualTexAutoExitScriptAfterDirectInput(mathfield, mathfield.model.at(mathfield.model.position));
    return true;
  }
  return visualTexAutoExitScriptAfterDirectInput(mathfield, atom);
}
export function visualTexAutoExitAccentAfterDirectInput(mathfield: _Mathfield, atom: Atom | undefined): boolean {
  if (mathfield.visualTexCompositionCommit) return false;
  if ((mathfield.host == null ? void 0 : mathfield.host.dataset.visualtexAutoExitAccent) !== "true") return false;
  if (atom?.type === "accent" && visualTexIsAccentSourceCommand(atom.command)) {
    const previousPosition = mathfield.model.position;
    const target = mathfield.model.offsetOf(atom);
    if (target >= 0 && target !== previousPosition) {
      mathfield.model.position = target;
      mathfield.stopCoalescingUndo();
      mathfield.model.announce("move", previousPosition);
      return true;
    }
  }
  let current = atom;
  while (current?.parent) {
    if (current.parent.type === "accent") {
      if (!visualTexIsAccentSourceCommand(current.parent.command)) return false;
      if (current !== atom) return false;
      const previousPosition = mathfield.model.position;
      const target = mathfield.model.offsetOf(current.parent);
      if (target < 0 || target === previousPosition) return false;
      mathfield.model.position = target;
      mathfield.stopCoalescingUndo();
      mathfield.model.announce("move", previousPosition);
      return true;
    }
    current = current.parent;
  }
  return false;
}
/**
 * A composition or a finished \mathcal{} box filled an empty slot: the same step as every other input
 * (visualTexAutoExitAfterSymbol) for what went into it. This was a copy of that rule with its own cases: in an empty
 * \sum or \int limit it jumped to the next limit, where a typed, picked or toolbar symbol stays (2026-11-26).
 */
export function visualTexAutoExitAfterComposition(
  mathfield: _Mathfield,
  slot: VisualTexStructuralSlot | null | undefined
): boolean {
  if (!slot?.parent) return false;
  const atom = mathfield.model.at(mathfield.model.position);
  if (atom?.parent !== slot.parent || !visualTexSameStructuralBranch(slot.branch, atom.parentBranch)) return false;
  return visualTexAutoExitAfterSymbol(mathfield, atom);
}
/**
 * The script a direct input would leave, as the atom that starts its branch (it lives as long as the branch). It was
 * the branch's id, which the atoms get when drawn: a symbol put in before the formula was drawn again (a toolbar
 * template right after setValue) found no id, or one a replaced formula had used, and stayed in the script (2026-11-26).
 */
export function visualTexScriptAutoExitKey(mathfield: _Mathfield, atom: Atom | undefined): Atom | null {
  const branch = atom?.parentBranch;
  if (branch !== "superscript" && branch !== "subscript") return null;
  const parent = atom?.parent;
  if (!parent) return null;
  if (visualTexIsBoundedOperatorParent(parent)) return null;
  const enabled = branch === "superscript"
    ? (mathfield.host == null ? void 0 : mathfield.host.dataset.visualtexAutoExitSuperscript) === "true"
    : (mathfield.host == null ? void 0 : mathfield.host.dataset.visualtexAutoExitSubscript) === "true";
  if (!enabled) return null;
  return parent.branch(branch)?.[0] ?? null;
}
export function visualTexAutoExitScriptAfterDirectInput(mathfield: _Mathfield, atom: Atom | undefined): boolean {
  if (mathfield.visualTexCompositionCommit) return false;
  const key = visualTexScriptAutoExitKey(mathfield, atom);
  if (!key) return false;
  if (key.visualTexBracedScript) return false;
  const consumed = (mathfield.visualTexConsumedScriptAutoExitKeys ??= new WeakSet());
  if (consumed.has(key)) return false;
  consumed.add(key);
  return visualTexLeaveScript(mathfield, atom!);
}
/** The caret goes from the script holding `atom` to the empty script beside it, else after the scripts. */
function visualTexLeaveScript(mathfield: _Mathfield, atom: Atom): boolean {
  const parent = atom.parent;
  if (!parent || !parent.parent) return false;
  const model = mathfield.model;
  const previousPosition = model.position;
  // Ctrl+J builds base_{#?}^{#?}: fill the still-empty sibling script
  // first, like the bounded-operator limits above, instead of leaving it.
  const siblingBranch = atom.parentBranch === "subscript" ? "superscript" : "subscript";
  const siblingAtoms = (parent.branch(siblingBranch) || []).filter((item) => item.type !== "first");
  if (siblingAtoms.length === 1 && siblingAtoms[0].type === "placeholder") {
    const placeholderOffset = model.offsetOf(siblingAtoms[0]);
    model.setSelection(placeholderOffset - 1, placeholderOffset);
    model.mathfield.stopCoalescingUndo();
    model.announce("move", previousPosition);
    return true;
  }
  const targetPosition = model.offsetOf(parent);
  if (targetPosition < 0 || targetPosition === previousPosition) return false;
  model.position = targetPosition;
  model.mathfield.stopCoalescingUndo();
  model.announce("move", previousPosition);
  return true;
}

/** A typed "{" without its "}" at the atom's left, in its slot or around it up to `top` (the whole formula without) */
function visualTexHasOpenBrace(atom: Atom, top?: Atom | null): boolean {
  let current = atom;
  while (current.parent) {
    let closed = 0;
    for (let item: Atom | undefined = current; item; item = item.leftSibling) {
      if (item.type === "mclose" && item.value === "\\rbrace") closed += 1;
      else if (item.type === "mopen" && item.value === "\\lbrace" && closed-- === 0) return true;
    }
    const parent: Atom = current.parent;
    if (parent === top) return false;
    if (parent instanceof LeftRightAtom && parent.leftDelim === "\\lbrace" && (parent.rightDelim === "?" || parent.rightDelim === "."))
      return true;
    current = parent;
  }
  return false;
}
/**
 * Braces typed around a script are LaTeX's, not signs: x_{ij}. "{" in an empty script keeps the caret there until "}"
 * (no exit after one character); "}" at the script's end leaves it. A second "{" is the sign (2^{{a,b}}), and so is a
 * "}" that closes a brace typed before. False: the character is typed as any other.
 */
function visualTexScriptBrace(mathfield: _Mathfield, c: string): boolean {
  if (c !== "{" && c !== "}") return false;
  const model = mathfield.model;
  if (model.mode !== "math" || (!model.selectionIsCollapsed && !model.selectionIsPlaceholder)) return false;
  let atom = model.at(model.position);
  // a formula read again (undo, an upright conversion) holds the script's content in a bare group
  while (atom.isLastSibling && visualTexIsWrapper(atom.parent)) atom = atom.parent!;
  const { parent, parentBranch: branch } = atom;
  if (!parent || (branch !== "superscript" && branch !== "subscript")) return false;
  const items = parent.branch(branch) ?? [];
  const start = items[0];
  if (!start) return false;
  if (c === "{") {
    if (start.visualTexBracedScript || !items.every((item) => item.type === "first" || item.type === "placeholder")) return false;
    start.visualTexBracedScript = true;
    return true;
  }
  if (!atom.isLastSibling || visualTexHasOpenBrace(model.at(model.position), start.visualTexBracedScript ? parent : null)) return false;
  start.visualTexBracedScript = false;
  return visualTexLeaveScript(mathfield, atom);
}

function insertMathModeChar(mathfield: _Mathfield, c: string): void {
  if (visualTexScriptBrace(mathfield, c)) {
    mathfield.dirty = true;
    return;
  }
  const model = mathfield.model;
  if (!/\d/.test(c)) formatScientificNotationIfApplicable(mathfield);
  // VisualTeX editing core: Space is a visible space (a word space beside
  // text), never a move (navigation.ts). (It no longer closes an open fence
  // either: the fence is closed by its closing character, Tab or Right.)
  const selector = {
    "^": "moveToSuperscript",
    "_": "moveToSubscript",
    " ": mathfield.options.mathModeSpace ? ["insert", mathfield.options.mathModeSpace] : "visualTexSpace"
  }[c];
  if (selector) {
    mathfield.executeCommand(selector as any);
    return;
  }
  const style = { ...computeInsertStyle(mathfield) };
  if (!/[a-zA-Z0-9]/.test(c) && mathfield.styleBias !== "none") {
    style.variant = "normal";
    style.variantStyle = void 0;
  }
  const atom = model.at(model.position);
  const wasPlaceholderSelected = model.selectionIsPlaceholder;
  const visualTexInheritedStructuralSlot = visualTexLiveStructuralSlot(model.at(model.position));
  const pendingPlaceholder = mathfield.visualTexPendingPlaceholderSelection;
  mathfield.visualTexPendingPlaceholderSelection = null;
  const replacedPlaceholder = wasPlaceholderSelected || pendingPlaceholder?.position === model.position;
  // A font command such as \mathbb is represented by style on its
  // placeholder atom. Replacing that atom must carry the style to the
  // typed glyph; otherwise the whole variant silently disappears.
  if (replacedPlaceholder && /[a-zA-Z0-9]/.test(c)) {
    const selectedPlaceholder = wasPlaceholderSelected ? model.at(Math.max(model.position, model.anchor)) : null;
    Object.assign(style, selectedPlaceholder?.style || pendingPlaceholder?.style || {});
  }
  if (/\d/.test(c) && mathfield.options.smartSuperscript && atom.parentBranch === "superscript" && atom.parent!.type !== "mop" && atom.parent!.type !== "operator" && atom.parent!.type !== "extensible-symbol" && atom.hasNoSiblings) {
    if (!ModeEditor.insert(model, c, {
      style,
      insertionMode: "replaceSelection",
      selectionMode: wasPlaceholderSelected ? "after" : "placeholder"
    })) {
      mathfield.undoManager.pop();
      return;
    }
    mathfield.snapshot("insert-mord");
    moveAfterParent(model);
    return;
  }
  let input = c;
  if (input === "{") input = "\\lbrace";
  else if (input === "}") input = "\\rbrace";
  else if (input === "&") input = "\\&";
  else if (input === "#") input = "\\#";
  else if (input === "$") input = "\\$";
  else if (input === "%") input = "\\%";
  else if (input === "~") input = "\\~";
  else if (input === "\\") input = "\\backslash";
  if (!ModeEditor.insert(model, input, {
    style,
    insertionMode: "replaceSelection",
    selectionMode: wasPlaceholderSelected ? "after" : "placeholder"
  }))
    return;
  // = before a template's own = (\sum_{i|=□}): past it, into the next slot (template-relations.ts)
  if (visualTexTypeOverTemplateRelation(model)) {
    mathfield.flushInlineShortcutBuffer();
    mathfield.snapshot("insert-mrel");
    return;
  }
  const visualTexInsertedAtom = model.at(model.position);
  if (visualTexInsertedAtom && (pendingPlaceholder?.slot || visualTexInheritedStructuralSlot)) {
    visualTexInsertedAtom.visualTexStructuralSlot = pendingPlaceholder?.slot || visualTexInheritedStructuralSlot;
  }
  mathfield.snapshot(`insert-${visualTexInsertedAtom.type}`);
  visualTexAutoExitAfterSymbol(mathfield, visualTexInsertedAtom);
  if (/\d/.test(c)) {
    const timeoutValue = mathfield.options.inlineShortcutTimeout > 0 ? mathfield.options.inlineShortcutTimeout : 1e3;
    clearTimeout(mathfield.scientificNotationTimer);
    mathfield.scientificNotationTimer = setTimeout(() => {
      formatScientificNotationIfApplicable(mathfield);
    }, timeoutValue);
  }
}

export function getSelectionStyle(model: _Model): Readonly<Style> {
  // When the selection is collapsed, we inherit the style from the
  // preceding atom
  if (model.selectionIsCollapsed) return model.at(model.position)?.style ?? {};

  // Otherwise pick the style of the first (leftmost) atom **in** the
  // selection. This is a behavior consistent with text editors such as
  // TextEdit
  const first = range(model.selection)[0];
  return model.at(first + 1)?.style ?? {};
}

/**
 * Insert a smart fence '(', '{', '[', etc...
 * If not handled (because `key` was not a fence), return false.
 */
function insertSmartFence(model: _Model, key: string, style?: Style): boolean {
  if (!key) return false;
  if (model.mode !== "math") return false;
  const atom = model.at(model.position);
  const { parent } = atom;
  // VisualTeX: "|" is not a fence key; it types one bar
  const fence = {
    "(": "(",
    ")": ")",
    "{": "\\lbrace",
    "}": "\\rbrace",
    "[": "\\lbrack",
    "]": "\\rbrack"
  }[key];
  if (!fence) return false;
  const lDelim = LEFT_DELIM[fence];
  const rDelim = RIGHT_DELIM[fence];
  if (!model.selectionIsCollapsed) {
    model.mathfield.snapshot();
    const [start, end] = range(model.selection);
    let body = model.extractAtoms([start, end]);
    body = body.filter((a) => a.type !== "first");
    const atom2 = parent!.addChildrenAfter(
      [
        new LeftRightAtom("left...right", body, {
          leftDelim: fence,
          rightDelim: rDelim
        })
      ],
      model.at(start)
    );
    model.setSelection(
      model.offsetOf(atom2.firstChild),
      model.offsetOf(atom2.lastChild)
    );
    model.mathfield.snapshot("insert-fence");
    model.contentDidChange({ data: fence, inputType: "insertText" });
    return true;
  }
  if (rDelim) {
    if (parent instanceof LeftRightAtom && parent.firstChild === atom && // At first child
    (parent.leftDelim === "?" || parent.leftDelim === ".")) {
      parent.leftDelim = fence;
      parent.isDirty = true;
      model.mathfield.snapshot();
      model.contentDidChange({ data: fence, inputType: "insertText" });
      model.mathfield.snapshot("insert-fence");
      return true;
    }
    if (!(parent instanceof LeftRightAtom)) {
      let sibling = atom;
      while (sibling) {
        if (sibling.type === "mclose" && sibling.value === rDelim) break;
        sibling = sibling.rightSibling;
      }
      if (sibling) {
        model.mathfield.snapshot();
        let body = model.extractAtoms([
          model.offsetOf(atom),
          model.offsetOf(sibling)
        ]);
        body.pop();
        body = body.filter((a) => a.type !== "first");
        const newLeftRight = new LeftRightAtom("left...right", body, {
          leftDelim: fence,
          rightDelim: rDelim
        });
        parent!.addChildrenAfter([newLeftRight], atom);
        model.position = model.offsetOf(newLeftRight.firstChild);
        model.contentDidChange({ data: fence, inputType: "insertText" });
        model.mathfield.snapshot("insert-fence");
        return true;
      }
    }
    const lastSibling = model.offsetOf(atom.lastSibling);
    let i;
    for (i = model.position; i <= lastSibling; i++) {
      const atom2 = model.at(i);
      if (atom2 instanceof LeftRightAtom && (atom2.leftDelim === "?" || atom2.leftDelim === ".") && isValidOpen(fence, atom2.rightDelim))
        break;
    }
    const match = model.at(i);
    if (i <= lastSibling && match instanceof LeftRightAtom) {
      match.leftDelim = fence;
      model.mathfield.snapshot();
      let extractedAtoms = model.extractAtoms([model.position, i - 1]);
      extractedAtoms = extractedAtoms.filter((value) => value.type !== "first");
      match.addChildren(extractedAtoms, match.parentBranch!);
      model.position += 1;
      model.contentDidChange({ data: fence, inputType: "insertText" });
      model.mathfield.snapshot("insert-fence");
      return true;
    }
    if (parent instanceof LeftRightAtom && (parent.leftDelim === "?" || parent.leftDelim === ".") && isValidOpen(fence, parent.rightDelim)) {
      parent.isDirty = true;
      parent.leftDelim = fence;
      model.mathfield.snapshot();
      const extractedAtoms = model.extractAtoms([
        model.offsetOf(atom.firstSibling),
        model.position
      ]);
      for (const extractedAtom of extractedAtoms)
        parent.parent!.addChildBefore(extractedAtom, parent);
      model.contentDidChange({ data: fence, inputType: "insertText" });
      model.mathfield.snapshot("insert-fence");
      return true;
    }
    if (!(parent instanceof LeftRightAtom && parent.leftDelim === "|")) {
      if (fence === "(") {
        let i2 = model.position - 1;
        let hasDecimalPoint = false;
        while (i2 >= 0) {
          const atom2 = model.at(i2);
          if (atom2.type === "first") break;
          if (atom2.type === "mord" && atom2.value && /^[\d]$/.test(atom2.value)) {
            i2 -= 1;
            continue;
          }
          if (atom2.type === "group" && (atom2.body?.length) === 2 && atom2.body[0].type === "first" && atom2.body[1].value === ",") {
            hasDecimalPoint = true;
            break;
          }
          if (atom2.type === "mord" && (atom2.value === "," || atom2.value === ".")) {
            hasDecimalPoint = true;
            break;
          }
          break;
        }
        if (hasDecimalPoint) return false;
      }
      model.mathfield.snapshot();
      ModeEditor.insert(model, `\\left${fence}\\right?`, {
        format: "latex",
        style
      });
      // The new fence closes right where it is typed, empty, the caret in it:
      // what follows the caret stays after it. (It took the rest of the slot,
      // so a bracket typed after the integrand of a\,\mathrm{d}x closed after
      // the dx, 2026-11-11.) Wrapping material is typing the bracket over a
      // selection, or before a closing bracket already there (above).
      const newFence = atom.rightSibling;
      // (setting the body, even to nothing, also drops the verbatim \right?)
      if (newFence instanceof LeftRightAtom) {
        newFence.body = [];
        model.position = model.offsetOf(newFence.firstChild);
      }
      model.mathfield.snapshot("insert-fence");
      return true;
    }
  }
  if (lDelim) {
    if (fence === ")") {
      let i2 = model.position - 1;
      let hasDigits = false;
      while (i2 >= 0) {
        const atom2 = model.at(i2);
        if (atom2.type === "first") break;
        if (atom2.type === "mord" && atom2.value && /^[\d]$/.test(atom2.value)) {
          hasDigits = true;
          i2 -= 1;
          continue;
        }
        break;
      }
      if (hasDigits && model.at(i2).type === "mopen" && model.at(i2).value === "(")
        return false;
    }
    let sibling = atom;
    while (sibling) {
      if (sibling.type === "mopen" && sibling.value === lDelim) {
        model.mathfield.snapshot();
        const insertAfter = sibling.leftSibling;
        let body = model.extractAtoms([
          model.offsetOf(sibling.leftSibling),
          model.offsetOf(atom)
        ]);
        [, ...body] = body;
        const result = new LeftRightAtom("left...right", body, {
          leftDelim: lDelim,
          rightDelim: fence
        });
        parent!.addChildrenAfter([result], insertAfter);
        model.position = model.offsetOf(result);
        model.contentDidChange({ data: fence, inputType: "insertText" });
        model.mathfield.snapshot("insert-fence");
        return true;
      }
      sibling = sibling.leftSibling;
    }
    if (parent instanceof LeftRightAtom && atom.isLastSibling && isValidClose(parent.leftDelim, fence)) {
      model.mathfield.snapshot();
      parent.isDirty = true;
      parent.rightDelim = fence;
      model.position += 1;
      model.contentDidChange({ data: fence, inputType: "insertText" });
      model.mathfield.snapshot("insert-fence");
      return true;
    }
    const firstSibling = model.offsetOf(atom.firstSibling);
    let i;
    for (i = model.position; i >= firstSibling; i--) {
      const atom2 = model.at(i);
      if (atom2 instanceof LeftRightAtom && (atom2.rightDelim === "?" || atom2.rightDelim === ".") && isValidClose(atom2.leftDelim, fence))
        break;
    }
    const match = model.at(i);
    if (i >= firstSibling && match instanceof LeftRightAtom) {
      model.mathfield.snapshot();
      match.rightDelim = fence;
      match.addChildren(
        model.extractAtoms([i, model.position]),
        match.parentBranch!
      );
      model.contentDidChange({ data: fence, inputType: "insertText" });
      model.mathfield.snapshot("insert-fence");
      return true;
    }
    if (parent instanceof LeftRightAtom && (parent.rightDelim === "?" || parent.rightDelim === ".") && isValidClose(parent.leftDelim, fence)) {
      model.mathfield.snapshot();
      parent.isDirty = true;
      parent.rightDelim = fence;
      parent.parent!.addChildren(
        model.extractAtoms([model.position, model.offsetOf(atom.lastSibling)]),
        parent.parentBranch!
      );
      model.position = model.offsetOf(parent);
      model.contentDidChange({ data: fence, inputType: "insertText" });
      model.mathfield.snapshot("insert-fence");
      return true;
    }
    const grandparent = parent!.parent;
    if (grandparent instanceof LeftRightAtom && (grandparent.rightDelim === "?" || grandparent.rightDelim === ".") && model.at(model.position).isLastSibling) {
      model.position = model.offsetOf(grandparent);
      return insertSmartFence(model, fence, style);
    }
    return false;
  }
  return false;
}

function isValidClose(open: string | undefined, close: string): boolean {
  if (!open) return true;

  if (
    ['(', '\\lparen', '{', '\\{', '\\lbrace', '[', '\\lbrack'].includes(open)
  ) {
    return [')', '\\rparen', '}', '\\}', '\\rbrace', ']', '\\rbrack'].includes(
      close
    );
  }
  return RIGHT_DELIM[open] === close;
}

function isValidOpen(open: string, close: string | undefined): boolean {
  if (!close) return true;

  if (
    [')', '\\rparen', '}', '\\}', '\\rbrace', ']', '\\rbrack'].includes(close)
  ) {
    return ['(', '\\lparen', '{', '\\{', '\\lbrace', '[', '\\lbrack'].includes(
      open
    );
  }
  return LEFT_DELIM[close] === open;
}

visualTexLateFunctions.visualTexMaybeAutoCommitSourceWrapper = visualTexMaybeAutoCommitSourceWrapper;
visualTexLateFunctions.visualTexCancelSourceWrapper = visualTexCancelSourceWrapper;
visualTexLateFunctions.visualTexSourceWrapperKind = visualTexSourceWrapperKind;
visualTexLateFunctions.visualTexCanonicalVariantInputCommand = visualTexCanonicalVariantInputCommand;
visualTexLateFunctions.visualTexStartSourceWrapper = visualTexStartSourceWrapper;
visualTexLateFunctions.visualTexSyncSourceWrapper = visualTexSyncSourceWrapper;
visualTexLateFunctions.visualTexAutoExitAfterSymbol = visualTexAutoExitAfterSymbol;
visualTexLateFunctions.visualTexHoldTextMode = visualTexHoldTextMode;
