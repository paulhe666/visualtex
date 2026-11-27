// The font color button's glyph: an "A" over a bar in the colour (--formula-format-color), as word processors draw it.
export function FontColorIcon() {
  return (
    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path d="m6 15 6-12 6 12" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" />
      <path d="M8.2 11h7.6" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" />
      <rect x="3" y="18.5" width="18" height="3.5" rx="1" fill="var(--formula-format-color, currentColor)" />
    </svg>
  );
}
