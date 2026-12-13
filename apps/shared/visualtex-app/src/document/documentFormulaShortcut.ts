// The formula input method's shortcuts (the app's own global hotkeys, anywhere/hotkey.rs) pressed while VisualTeX's own
// window has the keyboard: the backend opens no input method over the app's page (anywhere/mod.rs toggle) and hands
// the press to the main window, whose document makes the formula itself: an inline formula (the inline shortcut) or a
// display formula (the display shortcut) at the caret, opened for typing, as typing "$$" or "$$$$" there would.
// When no system-wide shortcut takes the keys first (none is registered without the Windows input method, or the
// system refused the chord), the window sees them as key presses and does the same.
import { invoke, isTauri } from "@tauri-apps/api/core";
import { listen } from "@tauri-apps/api/event";
import { useAnywhereHotkeyStore } from "../stores/anywhereHotkeyStore";
import { formulaHotkeyChordFromEvent, formulaHotkeyChordId } from "../shortcuts/formulaHotkeys";

/** The backend's event (anywhere/mod.rs OWN_FORMULA_SHORTCUT_EVENT); payload { display }. */
export const FORMULA_SHORTCUT_EVENT = "visualtex-formula-shortcut";

/** Which shortcut the key press is: false the inline one, true the display one, null neither. */
function formulaShortcutOf(event: KeyboardEvent): boolean | null {
  const chord = formulaHotkeyChordFromEvent(event);
  if (!chord) return null;
  const id = formulaHotkeyChordId(chord);
  const { bindings } = useAnywhereHotkeyStore.getState();
  const inline = bindings["anywhere-toggle"];
  const display = bindings["anywhere-open-display"];
  if (inline && formulaHotkeyChordId(inline) === id) return false;
  if (display && formulaHotkeyChordId(display) === id) return true;
  return null;
}

/** Calls `handle(display, keyPress)` for each press (`keyPress`: the window saw the keys, not the backend); a press
 *  `handle` takes (true) goes no further. Returns the undoing. Nothing outside the desktop app. */
export function watchFormulaShortcut(handle: (display: boolean, keyPress?: KeyboardEvent) => boolean): () => void {
  if (!isTauri()) return () => undefined;
  let stop: (() => void) | null = null;
  let stopped = false;
  void listen<{ display?: boolean }>(FORMULA_SHORTCUT_EVENT, (event) => handle(Boolean(event.payload?.display))).then(
    (unlisten) => {
      if (stopped) unlisten();
      else stop = unlisten;
    },
    () => undefined,
  );
  // (capture: before the document's own key handling, as a system-wide shortcut would come)
  const onKeyDown = (event: KeyboardEvent) => {
    if (event.defaultPrevented || event.repeat || event.isComposing) return;
    const display = formulaShortcutOf(event);
    if (display === null || !handle(display, event)) return;
    event.preventDefault();
    event.stopPropagation();
  };
  window.addEventListener("keydown", onKeyDown, true);
  return () => {
    stopped = true;
    stop?.();
    window.removeEventListener("keydown", onKeyDown, true);
  };
}

/** How often the caret's place is looked at. */
const PLACE_CHECK_MS = 100;

/** Where the document's caret is for the input method: in a formula, in the body text, or neither (the window or the
 *  document does not have the keyboard). */
export type InputPlace = "formula" | "body" | null;

/**
 * Settings > Keyboard shortcuts > Formula input method, "Switch to English input in formulas", in VisualTeX's own
 * document: the input method follows the caret. Going into a formula (opened by the shortcut, by "$$", a click or an
 * arrow) switches it to English, going back to the body text to the Chinese input method used there
 * (anywhere_own_formula_input english true / false; the backend does nothing when the setting is off). Only going
 * somewhere switches: in between, the user's own switching stands. The document or the window getting the keyboard
 * back counts as going to where the caret is. Returns the undoing.
 */
export function followFormulaInputMethod(place: () => InputPlace): () => void {
  if (!isTauri()) return () => undefined;
  let last: InputPlace = null;
  const check = () => {
    const now = window.document.hasFocus() ? place() : null;
    if (now === last) return;
    last = now;
    if (now) void invoke<boolean>("anywhere_own_formula_input", { english: now === "formula" }).catch(() => undefined);
  };
  const timer = window.setInterval(check, PLACE_CHECK_MS);
  window.addEventListener("focus", check);
  window.addEventListener("blur", check);
  return () => {
    window.clearInterval(timer);
    window.removeEventListener("focus", check);
    window.removeEventListener("blur", check);
  };
}

/** Another text field of the window has the keyboard (the source panel, a search box, a dialog's input). */
export function typingOutside(documentRoot: HTMLElement | null | undefined): boolean {
  const active = window.document.activeElement as HTMLElement | null;
  if (!active || active === window.document.body || (documentRoot && documentRoot.contains(active))) return false;
  return active.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(active.tagName);
}
