// Raw LaTeX being typed in a formula field: a command name ("\alpha" before it is taken), the LaTeX box after Esc, the
// source of an open \hat{} or \mathcal{} box. One copy for the formula rows, document formulas and Anywhere (each had
// its own).

/** Whether raw LaTeX is being typed in the field. */
export function hasRawLatexInput(field: HTMLElement): boolean {
  return Boolean(field.shadowRoot?.querySelector(".ML__raw-latex"));
}

/** The raw LaTeX being typed, as typed (the suggestion shown after it left out); "" when none. */
export function rawLatexInput(field: HTMLElement): string {
  return Array.from(field.shadowRoot?.querySelectorAll<HTMLElement>(".ML__raw-latex") ?? [])
    .filter((node) => !node.classList.contains("ML__suggestion"))
    .map((node) => node.textContent ?? "")
    .join("");
}

/**
 * Whether a symbol shortcut (the Greek letter hotkey) may insert now: not while a command or LaTeX is typed, but in an
 * open \hat{} or \mathcal{} box, where the symbol goes into the box as a typed letter does (it was not taken there,
 * 2026-11-26).
 */
export function symbolShortcutAvailable(field: HTMLElement): boolean {
  return !hasRawLatexInput(field) || Boolean(field.dataset.visualtexSourceWrapperCommand);
}
