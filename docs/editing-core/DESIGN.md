# VisualTeX editing core — design and change process

Date: 2026-10-21. Status: design accepted for implementation; phases below are executed in order. Progress: Phases
0–5 done (2026-10-21; Phase 5 split into 5a–5d from the inventory in `audit/phase5-inventory.md`, VPS clone).
Phase 6 step 1 (6a) done: the build-time patch chain is folded into the kernel source (`vendor/mathlive/kernel-parts`);
generated tables fill named data slots at load (`vite.visualtexKernelData.ts`); the built app is byte-identical.
Phase 6 is split into 6a–6f (table in §10). 6b: the kernel is TypeScript source in
`apps/shared/visualtex-core/src/kernel/`; the fragments, the loader and the text slots are gone (verification
below). 6c: the parts VisualTeX never runs are deleted from that source (about 30% of it; list in §10). 6d: the
kernel is strict-clean and part of the app's own type check; the npm `mathlive` package is gone from the Windows app
(Node scripts run the kernel through `apps/shared/visualtex-app/testing/kernel-node.mts`).
Audit this design answers: `~/claude/visualtex-render-profiles/audit/caret-movement-placeholder-audit.md`
(every caret, movement and placeholder behaviour is decided in two to six places today).

## 1. Goal

One module of our own owns everything about where the caret can be, how it moves, what an empty slot is and how
the caret and empty slots are drawn. Every key, click and command goes through it. Nothing else decides these
things: no build-time text patches, no app key interception, no DOM measurement.

The module grows phase by phase until it is the whole editing core (model, parsing, serialising, input); the forked
kernel shrinks to nothing. The saved LaTeX format does not change.

## 2. Ownership after the refactor

| Concern | Owner | Today (removed) |
|---|---|---|
| Caret stops (where the caret may be) | core `stops` | kernel offsets + `isValidPosition` macro rules + click paths that ignore them |
| Order of a structure's parts | core `structures` (one table) | ≥6 orders: NAMED_BRANCHES, VISUALTEX_NAVIGATION_BRANCHES, per-class overrides, hard-coded lists |
| Arrows, word moves, Home/End, Tab, Shift+Tab, Up/Down, Space-exit | core `navigation` | MathLive move/leap/moveToNextGroup/moveUp/Down, visualTexTab, visualTexMoveVertical, BF/SC patches, 6 app layers |
| Empty slots (placeholders): show, enter, type, delete, restore, first slot after insert | core `slots` | 5× "placeholder selected", 5× "replace on typing", restore rules, BF/SC/EK patches, app reselection |
| Backspace/Delete at structure edges | core `editing` | kernel onDelete + VT rules, EK/BF patches, app takeover + second-delete heuristic |
| Selection (keyboard and mouse, one rule) | core `selection` | setSelection vs extendSelectionTo vs SEL patches vs app |
| Click → caret, drag, double/triple click | core `pointer` | 4 point→offset versions, SEL/BF/RS patches, app host handler |
| Caret, empty-slot marker, selection and "inside" cue geometry | engine snapshot + core `geometry` | engine region guesses + kernel DOM measuring (getAtomBounds, getCaretPoint, slot stretch) + app CSS marker |
| Text vs math mode at a text run's edge | core `mode` (one rule) | 4 kernel rules + paste/Space using another |
| Key dispatch | core `input` (one listener) | 7 listener stages, capture/bubble races |
| Focus + caret restore after an app rewrite | core `restore` (one function) | 8 focus sequences, 4 restore heuristics |
| Scrolling the caret into view | core (one scroller) | 2 kernel scrollers |
| Colours of caret, marker, selection | CSS variables only | 4 theme sheets + injected overrides |

The app keeps document-level work (formula rows, toolbar, Office) and talks to the core through commands and events.

## 3. Concepts

**Slot** — an editable list inside a structure (numerator, superscript, radicand, matrix cell, macro argument) or the
formula's top level. Items in a slot are atoms.

**Stop** — a caret position: `(slot, i)`, between item `i-1` and item `i`, `0 ≤ i ≤ length`. During migration a stop
is stored as the kernel offset it maps to (offset of the slot's `first` atom for `i = 0`, otherwise the offset of item
`i-1`); every stop maps to exactly one offset. A stop is **allowed** unless its slot lies inside an atomic structure's
internals (see `atomic`) or it is a transparent wrapper's own (see the table). Arrows, Tab, clicks, insertions and
restores only ever produce allowed stops.

**Structure spec** — one entry per structure kind, the only place its behaviour is described:
- `slots`: slot names in navigation order (used identically by arrows, Tab, Shift+Tab, Backspace order and hit-testing);
- `vertical`: which slot is above/below which, for Up/Down;
- `atomic`: the structure's own internals have no stops; only its declared argument slots do (macros such as
  `\ket`, `\bra`, `\braket`);
- `empty`: what an empty slot is — `marker` (keeps the slot, shows a marker) or `drop` (an empty optional script or
  index disappears when the caret leaves it);
- `backspaceAtStart` / `deleteAtEnd` per slot: `exit`, `dissolve` (replace the structure by its other content),
  `remove-if-empty`, `select-structure`;
- `exit`: where the caret goes after the last slot (after the structure, or the next empty slot of the enclosing
  structure for Tab).

**Empty slot** — a slot with no items, or whose only item is a `\placeholder{}` atom. While the kernel model is still
used, the placeholder atom is the persistence form of an empty slot; the core treats "caret in an empty slot" as one
state, whether the kernel holds it as a collapsed caret or as the placeholder atom selected. Saved LaTeX keeps
`\placeholder{}` exactly as today.

**Caret state** — `{stop, anchor, mode}`; mode is math, text or latex (command being typed).

## 4. Structure table (initial)

Order is reading order, the same for every key. Decisions marked ★ change today's behaviour (§9).

| Kind | Slots in order | Vertical | Empty slot | Notes |
|---|---|---|---|---|
| fraction, binom, genfrac, cfrac | numerator, denominator (or the user's fraction-order setting) | num above den | marker | setting applies to arrows, Tab and Backspace alike ★ |
| scripts on a nucleus / subsup | subscript, superscript | sup above sub | drop | ArrowDown in a lone superscript returns to the baseline; it never creates a subscript ★ |
| big operator with limits (∑ ∫ lim) | lower, upper, then its operand (below) | upper above lower | marker for inserted templates, else drop | the operand is a region of its own, derived from the row (the formula's LaTeX has no slot for it) |
| root `\sqrt[n]{x}` | index, radicand | — | index: drop; radicand: marker | one order for arrows and Tab ★ |
| `\left…\right` | body | — | marker | |
| accents, over/under (`\hat`, `\overline`, `\overset`, `\underbrace`, `\underarc`), `\mathop` | body, then above/below | above/below body | marker | the body is a slot with all its stops, filled or empty (2026-11-15: `\hat{a}` could be typed but never edited again) ★ |
| array, matrix, cases, aligned | cells row by row | rows | marker | Tab from the last cell leaves the array like any structure's last slot; Enter adds a row to a table (cases, a matrix, an array of columns), Shift+Enter a line to a block of lines (user 2026-11-30: Tab added a row there, as Enter does, and never left) ★; Backspace after it goes to the end of its last filled cell, Delete before it to the start of its first cell, as other structures are entered first (user 2026-11-29: a system of equations went in one press) ★ |
| transparent wrapper: bare group `{…}`, style switch (`\displaystyle`, `\textstyle`, `\scriptstyle`, `\scriptscriptstyle`) | — (its items count as the slot's) | — | — | no stops of its own (none after it, none at its start unless it is empty); Backspace/Delete reach through it to the character beside it and remove a wrapper they empty; saving writes no extra braces. OCR and MathType write rows as `{{\displaystyle …}}`, and the wrappers' stops looked like an invisible place where Backspace deleted the whole row (user 2026-11-29) ★. `{,}` is not a wrapper: it stays one item |
| macro (`\ket`, `\bra`, `\braket`, …) | its arguments | — | marker | atomic: one Tab from an argument leaves the macro; no stops inside its expansion, but every argument is reachable whatever the expansion wraps it in (`\mel`'s `\smash`, `\va`'s `\vec`) ★ |
| text run (`\text{…}`) | — (items are characters) | — | — | caret inside the run is text mode; at either edge math (§6.6) |
| top level | — | — | — | |

**A big operator's operand** (∫ ∮ ∑ ∏ ∐ ⋃ ⋂ ⨀ ⨁ ⨂ ⨄ ⨆ and the other extensible symbols; user 2026-11-16, screenshots of AxMath's caret: the
underline inside the integral's operand covers only the operand, outside it the whole row; the same for ∑ and ∏): the items
after the operator that it applies to. LaTeX writes them loose in the operator's row, so the extent is a rule
(`tex-layout/src/operand-scope.ts`), the one the Word writers use for the body of their native n-ary object
(`WordOmmlFromMathMl.NaryLooseOperand`, its Rust port `omml_write::prep`; the shared MathML export wraps the operand in an
mrow, `export/operandMathMl.ts`, and PowerPoint's OMML, `office/omml/latexToOmml.ts`, uses the function itself): the operand
runs up to a relation or a separator, to a fence that closes something opened before the operator, and to the row's end; a
sum also ends at a top-level sign (`∑ aᵢ + b` is (∑ aᵢ) + b), an integral only at one that comes after its differential
(`∫ x + 1 dx` holds the plus, `∫ f dx + c` does not). An operator inside another's operand cannot reach past its end.
Stops: the stop right after the operator and its limits is the operand's start (AxMath: the bar alone, as tall as the
operand; no stop of the row stands between the sign and its operand); the stops after the items are inside it. The end of
an operand is one kernel offset that is also the end of every operand that ends there and a place of the row: the caret has
one **level** for each of them (`CaretGeometry.levels`, the core's `caretLevel`): the first inside the innermost operand
(the underline under it only), then inside the next one, the last outside them all (under the whole row, or under the
operand that goes on). The levels are set a little apart (the stops' separation at a structure's end) and Right steps
through them before it moves on, Left (and End) comes in from the outside; typing, clicks and every other move put the
caret at the first. AxMath's operand is a slot the user typed into; here the text stays flat and the rule decides.

New kinds are added to this table, not to handlers.

## 5. Geometry and drawing

The engine already places every glyph in TeX's layout. It additionally returns a **layout snapshot** for the editor:

- `atomBox(atom)` — the atom's own box (its glyphs and the italic correction TeX added after it), never a wrapper
  shared with other atoms (fixes text, colour and font runs whose first character was given the whole run);
- `slotBox(slot)` — union of the slot's item boxes, or the empty-slot marker box;
- `caret(stop)` — `{x, top, bottom}` in formula units (sp, y down from the formula top):
  - `x`: start of slot → left edge of the first item's box; after item → right edge of its box (includes italic
    correction, so the bar never cuts a slanted letter); after a binary operator or relation → left edge of the next
    item (past the operator's space); empty slot → left edge of the marker; neighbouring stops that would share one
    place at a structure boundary (the end of a radicand and after the radical) are set 0.1em apart, the outer one
    outside the structure, so every key press shows the caret moving;
  - `top/bottom`: the stop's own band: 0.76em tall, foot 0.05em below the baseline, scaled with the size TeX sets the
    atom beside the caret in (1 text, 0.7 script, 0.5 script's script; the typesetter records it); the empty-slot
    marker spans the same band, so the caret keeps its size and place when the first character is typed. Popovers and
    the IME anchor to it (`caretReach` for the whole drawn caret). The drawn caret is the L of `region` below;
  - `region` — the box of the content of the slot the stop is in: x from the first item's left edge to the last item's
    right edge, y from the top of the tallest item (a nested structure, an accent, scripts included) to the foot of the
    deepest, a line's strut (0.75em up, 0.25em down, at the slot's size) as the least. None for an empty slot (its
    marker is its box) and for a formula set on several lines. On formula rows aligned at explicit alignment markers
    each end of the line moves with the material above it, as the bar does (painter `caretShifts`). `underline` — the
    stop is after an item of its slot, not at its start;
  - the baseline used is the item's own line (a script's caret on the script, the caret after `\int_0^1` on the
    main baseline);
- `marker(slot)` — empty-slot marker rectangle (0.40em of the slot's size wide, the caret bar's band high, centred on
  the slot's x-box), drawn by the engine itself; the caret in that slot touches its left edge and spans its height;
- `selectionRects(range)`, `insideCue(stop)` — rectangles for the selection highlight; the delimiters/sign of the
  structure holding the caret are tinted with the caret colour (as the old build did);
- `hitTest(point)` — page point → allowed stop, after AxMath's rule (research: `claude-work/axmath-mouse-reverse`,
  `selection-caret.md` §2; `rectHit.ts`): no nearest-point search and no glyph outlines, but rectangles per atom in
  device pixels (truncated as Windows does; left and top edges in, right and bottom out). An atom's box runs across
  from the caret before it to the caret after it (its advance: the space around an operator is the operator's; a base
  ends where its scripts begin) and up and down over its own box, at the top level of the formula over the whole row
  (the field's box); its reach is that box 1 px wider each side, 3 px on the left of a slot's start (a slot's start
  has only a reach: an empty slot's is its marker), and 0.2em higher and lower (`HIT_VERTICAL_MARGIN_EM`, a choice:
  AxMath reads this margin from its style profile). One rule decides between neighbours: a box holding the point wins
  over a reach — along a slot's atoms and among an atom's slots. (AxMath takes the first rectangle in order, so a base
  took the pixel or two where its scripts start and a subscript's margin the foot of the superscript above it; with
  scripts drawn 3 px wide in a document fit to the window that was half a letter, user 2026-11-29.) In an atom its
  slots come first, in their order; when no slot holds the point the middle of the atom's own box decides: the stop
  after it (right half) or before it (left half). A stop the caret may not take (a macro's expansion, a phantom)
  becomes the nearest enclosing atom's stop before or after it. In an array each cell's box is its row's band times
  its column's band (neighbouring bands meet halfway between their items, the outer ones reach the array's edges), so
  a point beside a short row lands at that row's end, not after the array; an atom with no box of its own (a group,
  an array) spans the boxes of what it holds. Nothing in the row: the formula's first stop if the
  point is left of it, else its last. The formula's page frame (scale and baseline) is read from what is drawn — the
  root's font size and its strut, whose bottom is the baseline — not from the geometry's height: a document draws its
  formulas without the caret's room (the size of their pictures), and the geometry's height includes it.

**The L-shaped caret** (user, 2026-11-16: "when the cursor is inside an accent the underline covers only the characters
inside the accent; the same for everything else", learnt from AxMath: its caret walked through ~14 formulas with
scripted key messages and window captures, `claude-work/axmath-ui` on the Windows PC; measured: 1 px bar, 1 px line, the
bar's last pixel row is the line's row, the line's right end is where the bar stands at the region's end, both blink
together): the bar is as tall as the region; once the caret is after an item of its region, a line runs along the foot of
the whole region, just below its box (0.05em thick, the bar 0.08em; the bar reaches down to the line's lower edge, the
line's ends stand a half bar width out so the bar is flush on it). So inside `\hat{BC}` only BC is underlined, in a
numerator only the numerator, at the top level the whole row, whatever the structures inside it. At the start of a region
the bar stands alone (as in AxMath), in an empty slot only the marker bar. The bar and the line are one element (they
blink together, and the caret's colour is the theme's). This replaces the 2026-10-21 rule that the bar never stretches to
its slot (too tall in scripts and nested structures when it stood alone; with the line, its height says which region it
is). Regions are the slots of the structure table (§4): the row, numerator, denominator, radicand and index, scripts,
limits, operands, bracket content, matrix cells, an accent's content. Test: `caret_underline_regression.mjs`; the operand's
region and levels (§4): `caret_operand_regression.mjs`.

The painter draws the caret, markers, selection and tint from these numbers. The kernel and the app never measure the
page: anything that needs a position (popovers, IME candidate window, scrolling, the app's row layout) asks the core,
which converts formula units to page pixels with the field's origin, zoom and scroll.

CSS keeps only colours (`--formula-caret`, `--formula-placeholder`, `--formula-placeholder-selected`, selection) and
the blink animation.

## 6. Behaviour rules

### 6.1 Left/Right
Move to the next/previous allowed stop in document order (slot order from §4, depth-first). A range selection
collapses to its edge first. Word moves (Ctrl+Left/Right on Windows, Option+Left/Right on macOS, where Ctrl+Left/Right
go to the slot's ends) skip runs of letters/digits within a slot; Ctrl+Backspace/Delete (Option on macOS) delete them
(issue #51, 2026-12-14). At the end of a big
operator's operand (§4) Right first steps through the caret's levels there (inside the operand, outside it), Left comes
in from the outside; End goes outside every operand that ends at the row's end. Test: `caret_operand_regression.mjs`.

### 6.2 Home/End
Start/end of the current slot; pressed again, of the top level.

### 6.3 Tab / Shift+Tab
Within the structure holding the caret: next empty slot ahead in the current slot's subtree, else the next slot of the
structure, else out of the structure (after it). Atomic structures are left in one press. In a big operator's operand
(§4) Tab looks for empty slots in the operand only, then leaves it at its end, outside it (the caret's next level
there): out of the integral or sum, one operand per press, before the row's own rules (the host leaves the formula only
from outside every operand). Test: `caret_operand_regression.mjs`. Tab only moves: from an array's last cell it
leaves the array as from any structure's last slot; rows are Enter's (§6.11). While a command is being typed, Tab accepts the suggestion (handled by the completion, which
reports back to the core). Tab never moves focus out of the field; Esc-then-Tab leaves the formula as today.

### 6.4 Up/Down
Inside a structure with a vertical relation (§4): move to the slot above/below, keeping x as close as possible
(geometry from the snapshot). Lone superscript/subscript: back to the baseline. Otherwise the request goes to the app
(previous/next formula row). Never creates branches.

### 6.5 Space
Input-conversion hook first (upright/escapes). Then, inside a structure whose spec says so, exit after it; at the top
level insert a visible space `\ `. One place, one judgment.

### 6.6 Text/math mode at text runs
Text mode iff the items on both sides of the caret are text (between two characters of one run); at either edge of a
run the caret is in math. The mode after a caret move, `setValue`, paste, IME composition and mode display all use
this rule (core `text.ts`). Space beside a run (at its start or end) adds one word space to that run. An explicit mode
switch (typing `\text`, the menu) holds until the caret moves.

### 6.7 Empty slots
- Entering an empty slot (any way: keys, click, insertion, restore) gives the single "caret in empty slot" state.
- Typing, IME commit, paste or a command in that state fills the slot; the slot's style (bold, colour) carries over.
- Backspace in an empty slot follows the slot's `backspaceAtStart`; deleting the last item of a `marker` slot leaves
  the empty slot; of a `drop` slot removes it when the caret leaves.
- After inserting a template, the caret goes to its first empty slot in slot order (one function for typed commands,
  toolbar tiles, suggestion acceptance and input conversion).
- A relation the template put beside a slot (`\sum_{□=□}`, `\lim_{□\to□}`) is typed over once: typing the same
  relation right before it (`i=`, `x->`) moves past it into the next slot instead of writing a second one. A relation
  the user typed is never typed over (core `template-relations.ts`; issue #52, 2026-12-14). `\sum`, `\prod` and `\lim`
  first offer their template without a fixed `=`, `1` or `\infty`.
- A command typed over a selection (`ab` selected, `\sqrt` Enter) wraps it when the chosen candidate is a structure,
  with the template its toolbar button uses (`templateForSelection`); Escape leaves the selection's content as it was,
  a symbol goes after it, and selected text alone is not wrapped (issue #53, 2026-12-14).

### 6.8 Backspace/Delete
At a slot's start/end, per the structure spec (enter the script first, dissolve an emptied fraction, remove an empty
script, select a filled big operator before deleting it). Inside a slot, delete one item. Multi-row deletion and row
merging stay app commands invoked by the core when the caret is at the top level's edge.

### 6.9 Selection and pointer
A selection is a run of siblings in one slot: between an anchor stop and a focus stop it is the run of the innermost
slot holding both, each end widened to the item that holds it; two slots of one structure (numerator and denominator)
select the structure; matrix cells select a run of cells; a macro's expansion selects the macro; a base takes its
scripts along, while the scripts alone can be selected (to format an exponent). The selection remembers the stop it started from, so a selection widened to a whole structure shrinks back
into the slot it started in. Shift+Left/Right move the focus to the next stop that changes the selection (no dead
presses); Shift+Up/Down, Shift+Home/End, Ctrl+Shift+Left/Right, Alt+Shift+Left/Right, Shift+click and mouse drags
extend from the anchor with the same rule. Click = `hitTest`; double-click selects the item under the pointer (a run
of text letters, a number, a math letter, or a structure when its own ink is hit); triple-click selects the slot.
One pointer handler (the kernel's, deciding nothing itself); the app only forwards clicks in a row's space beside the
field. The mouse follows AxMath (`selection-caret.md` §3–4): a press places the caret at `hitTest` and anchors there;
a move selects from the anchor to the stop under the pointer, again only when that stop changes, and only while the
left button is held (a move without it ends any tracking or drag whose release never arrived, so a free mouse never
drags a selection along); letting go keeps the selection. A touch keeps a 20 px / 500 ms tap zone; a mouse has none.
A caret the app places (a click in a row's space beside its formula) is drawn at once, also in a field that already
has the focus.

Formula rows (the formula editor, `rowPointer.ts`): the row a point means is the first one whose bottom is at or below
it (there is no top check: the space above a row is that row's; below the last row there is none and a drag there
changes nothing). While the pointer stays in the pressed row the formula selects (pressed in the row beside the
formula, which the formula never sees, the editor selects within the row too); once it reaches another row the
editor takes the gesture over (the formula stops tracking) and selects across rows: each end at the top level of its
formula — an end inside a structure takes the whole structure, the first row from before it, the last row up to after
it — the first row's end, the rows between, the last row's start. Back in the pressed row it is the formula's own
selection again. Shift+click selects from the caret (or the anchor of a selection across rows) to the point, across
rows too; in the caret's own row the formula extends its selection. Delete, cut and copy take what the rows show.

Bold (the toolbar, Ctrl+B in documents, the bold typing style) is symbol-wide bold, bm.sty's `\bm` (user,
2026-11-01: "bold is not applied to math symbols at all"): every glyph keeps its slant and class and takes its bold
font (letters and Greek bold italic, digits and operators bold upright, symbols from the bold symbol font, large
operators in poor man's bold); spacing and widths match LaTeX with bm.sty. Only a letter set against its own slant
uses the alphabets (`\mathbf` upright, `\mathbfit` italic). `\bm`, `\boldsymbol` and `\bold` parse to it (no
letters-only alias), and the MathML the Office conversions read carries it (`mathvariant` bold / bold-italic).

Deliberate differences from AxMath: Shift+drag keeps the anchor (AxMath anchors again at the press); matrix cells keep
the cell runs above (AxMath selects the whole matrix); a click on a selection places the caret (§6.12).

### 6.10 Restore after an app rewrite
When the formula is replaced (an input conversion, its Backspace revert, contextual upright normalisation), the
caret is carried through an alignment of the old and new atoms (core `restore.ts`: longest common subsequence of
atom descriptions — type, value, command, branch, depth): if the atom before the caret survived, the caret follows
it; if it was rewritten, the caret goes after its replacement; the result snaps to an allowed stop. Not by distance
from the end, which put the caret in the wrong place as soon as something after it changed too (typing before an
unconverted `cos` converted it and the caret jumped back two atoms; old build too). A reparse of the same LaTeX
with new macro definitions (custom symbols) keeps anchoring by the LaTeX text before each end, which is exact there.
Moving to another row (Up/Down past the formula's edge) focuses it through the editor's one guarded focus routine
(`focusLine`): its delayed repairs never replay over input that arrived meanwhile (the old unguarded re-applications
at 0 ms, next frame and 80 ms reversed fast typing — ArrowUp, x, y gave "yx" — in the old build too).

### 6.11 Enter and Escape
Enter: Shift+Enter (no other modifier, not composing, no LaTeX typed in the box) breaks the line inside the formula
(it becomes aligned or gathered); in the LaTeX box Enter completes the command; in a table (`cases`, a matrix, an array of columns; the innermost array
holding the caret, not a block of lines) it adds a row after the caret's;
elsewhere, with or without modifiers (after the editor's row hotkeys), it splits the formula row at the caret — a new
row after it when the caret is at its end or inside a structure. Escape with a selection collapses it to its end
(the kernel would turn it into a raw LaTeX group whose text the saved value drops); otherwise it opens the LaTeX box,
or completes it when open. Row-level states take Escape first (a multi-row selection, a pending Greek-letter prefix,
the context menu). The core (`keys.ts`) decides; the editor performs row commands and the kernel the LaTeX box.

### 6.12 Dragging a selection
AxMath's drag (`drag-drop.md`; kernel `selection-drag.ts`, rows in `MathEditor`): a press on the selection's highlight
(its boxes, merged where they share a top and bottom, across gaps too) drags it — this comes before Shift is looked
at; a double or triple click selects as anywhere else. The drag starts when the pointer leaves the pixel it was
pressed in, or after 200 ms (MFC's drag delay). While it lasts the selection stays highlighted and a drop caret (a
caret bar; no line under the slot, user 2026-11-01) shows where `hitTest` puts it; in the formula editor any row is a
target (the row rule of §6.9; below the last row the last place stays). Near the editor's edges it scrolls: a 50
device-pixel band, a counter per axis in [-20, 20] stepping each 50 ms tick, scrolling 20 px from 5 on. Letting go:
outside the editor nothing is dropped; on the selection itself or its edges (a move there changes nothing) it is a
click there (AxMath does nothing; VisualTeX places the caret, as Word does); otherwise the selection is moved there,
or copied when Ctrl is held at the release, and the dropped part is selected. Esc or the right button cancel (the
right button opens no menu then). Within one formula the move is one edit of the formula (one undo step, one input
event); between rows, and for a selection across rows, the editor makes it one replace-document step. A selection
across rows dropped at the top level of a row stays rows (the first part joins the row before the stop, the last part
the row after it, the rows between come along); dropped inside a structure its parts go in as one. Moved, the rows it
leaves are joined as Delete joins them.

### 6.13 Braces in scripts
Braces typed around a script are LaTeX's grouping: `{` in an empty script types nothing and keeps the caret there (no
exit after one character) until `}` at the script's end, which leaves it. A second `{` is the sign (`2^{{a,b}}` gives
2^{\{a,b\}}), as are braces typed outside scripts and a `}` that closes such a brace. The mark sits on the script's first
atom; `restore.ts` carries it through a rewrite (§6.10) and the kernel's saved states keep it.
Test: the `script-braces` editor scenario.

## 7. Input and app boundary

One keydown/beforeinput/composition listener on the field, owned by the core. A keymap maps keys to core commands.
The app registers its own commands (rows, hotkeys, Office) with the core instead of listening to keys; the core calls
them for keys it does not consume (Up/Down at the top level, Enter outside arrays, Ctrl+Z/Y → app history).
The app may: send commands (`insert`, `select`, `focus`, `setValue(latex, {restore})`), read state and geometry, set
colours. The app may not: intercept movement or editing keys, set positions by offset arithmetic, measure the field's
DOM, style geometry.

## 8. Removed at the end

- Build-time patches touching these concerns (BF, SEL, SC, EK, RS pointer/caret/placeholder/navigation patches; AR is
  already dead) — eventually the whole patch chain (done in Phase 6 step 1: no build-time patch remains).
- Kernel-direct VisualTeX code for these concerns and the MathLive functions they replace (move, leap,
  moveToNextGroup, moveUp/Down, visualTexTab, visualTexMoveVertical, offsetFromPoint, getAtomBounds, getCaretPoint,
  visualTexRenderCaretSlot, getSelectionBounds, placeholder replacement paths).
- App: window/field key handlers for movement and editing, pointer gap correction, placeholder reselection and CSS
  marker, the dead raw-command anchor subsystem, unimported files.

## 9. Decisions taken (defaults; say if you want otherwise)

1. `\ket`-type macros are one structure: one Tab from an argument leaves the macro; arrows, Tab and clicks never stop
   inside its expansion (today typing there is silently lost on save).
2. Caret height: the standard bar scaled with the script size at every position, the empty-slot marker on the same
   band (user, 2026-10-21; replaces "slot-height bar inside structures").
3. `\sqrt[n]{x}`: index then radicand for arrows and Tab (today Tab goes radicand → index and skips the radicand from
   the index).
4. ArrowDown in a lone superscript goes back to the baseline instead of creating an empty subscript (`_` still
   creates one).
5. The fraction-order setting applies to Tab as well.
6. An accent's body (and `\mathop`'s, an over/under's) is a slot like any other: reachable by keys and clicks, filled or empty (2026-11-15).
7. Tab only moves; rows are Enter's: from the last cell of a matrix or `cases` Tab leaves it (it used to add a row, user 2026-11-30).
8. Space is a visible space `\ ` everywhere (a word space beside text); it never moves the caret. Besides that it only
   chooses a candidate, confirms a quick escape and finishes a function name. Leaving a structure is Tab, Right or its
   closing character. (2026-11-11: Space used to leave the structure it was typed in: "(n mod p)" lost its parentheses
   at the first space.) An opening bracket typed with material after the caret closes right there, empty; it does not
   take the rest of the slot.
9. The start of a macro argument (before ψ in `\ket{ψ}`) is a stop; the engine draws it apart from "before the macro".
10. Backspace right after a script always enters it first (caret after its last character); the next Backspace
    deletes. The old build sometimes deleted in one press, depending on whether the script was written with braces.
11. `\overset{A}{B}`, `\underset`, `\stackrel`, `\overunderset`: slots in argument order (A first) for arrows, Tab,
    Backspace and the first slot after insertion (before, insertion selected A but Tab then skipped B).

## 10. Change process

Every phase follows the same steps, and nothing is removed before its replacement passes:

1. **Tests first** — extend the harness (Phase 0) with the phase's behaviours: expected results are today's behaviour
   except the §9 decisions, which get explicit tests.
2. **Build in the core** — new code only in `apps/shared/visualtex-core` (and the engine snapshot in
   `apps/shared/tex-layout`).
3. **Switch callers** — kernel, plugins and app call the core.
4. **Delete** the old paths and patches for that concern in the same phase; the kernel build's exact-anchor checks
   and the patch tracer (`audit/patch-trace`) confirm the remaining patches still apply.
5. **Verify** — harness old-vs-new on the dev servers (old build 78bf2884, new build), invariants (§11), the existing
   regression suites against the 78bf2884 baseline, `build-windows`, `build-windows-office`.
6. **Windows** — port to the Windows workspace with hash checks (stop and merge if anything changed there), build
   the NSIS installer (`npm run tauri:build`), and with your OK install it and check the real main window and Office
   editor with screenshots.
7. **Checkpoint** — patch snapshot in `~/claude/visualtex-render-profiles/checkpoints/`; I ask whether to commit.

### Phases

| Phase | Scope | Done when |
|---|---|---|
| 0 Harness | Keystroke/click harness and invariants; baseline from the old and current builds | harness runs on both builds; current violations listed |
| 1 Geometry | Core skeleton (structures, stops, geometry API); engine snapshot (own atom boxes, caret rects, markers, hit regions); engine draws caret/marker/selection/tint; kernel geometry functions and slot stretch answer from the core; app marker CSS and placeholder sync removed | caret invariants pass; placeholder caret touches the marker; no backward jumps in runs; old-look caret heights |
| 2 Navigation | Arrows, words, Home/End, Tab, Up/Down, Space-exit from the core; macro atomicity; one order table | navigation tests and §9 decisions pass; old movement code, patches and app key layers gone |
| 3 Empty slots and editing | Empty-slot rules, first slot after insert, Backspace/Delete at edges | slot tests pass; 5× duplicates, related patches and app Backspace takeover gone |
| 4 Selection and pointer | One hit-test, one extension rule, double/triple click, drag | pointer tests pass; pointer patches and app pointer duplicates gone |
| 5a Text runs and dead code | One "inside a text run" rule in the core, replacing the kernel's five (mode after a selection change, setValue, paste, composition, Space beside text); app code left dead by Phases 1–4 removed (placeholder and vertical-structure helpers, the raw-command anchor subsystem, no-op state) and unimported editing files | one text-run rule; text-run tests pass; dead code gone |
| 5b Enter and Escape | One decision for Enter (array row, cases row, formula-row split, aligned row break) and Escape (collapse a selection, multi-row selection, Greek prefix, LaTeX box); the app registers its row commands with the core instead of listening for the keys | Enter/Escape tests pass; app and kernel duplicates gone |
| 5c Restore | `setValue(latex, {restore})` maps the caret by structure path (§6.10) for conversions, symbol re-rendering, reparse and Office reload; one focus routine replaces the timer and retry sequences | restore tests pass; distance-from-end and length heuristics gone |
| 5d Scrolling and anchors | One scroller (caret visible in the row horizontally and in the editor pane vertically; `preventScroll` honoured); the suggestion list positioned once, from the core; the IME candidate window anchored at the caret | caret stays visible in long rows; IME window beside the caret; duplicates gone |
| 6 Own core | Model, parser, serialiser, mode editors, IME and undo move into the core's source; patch chain deleted; macOS adopts the shared core | kernel fragments and patches removed |
| 6a Patch chain | The build-time patches are written into the kernel source; generated tables fill named data slots | built app byte-identical (done) |
| 6b Kernel as core source | The kernel becomes TypeScript in `apps/shared/visualtex-core/src/kernel/`: MathLive 0.109.2's TypeScript (its own build of it reproduces the published bundle byte for byte) with every VisualTeX change of the fragments carried over; the generated tables and the input judgment come from a host module each app provides (`virtual:visualtex-kernel-host`) instead of text slots; the fragments and the loader go | the TypeScript compiled like the published bundle equals the current kernel module for module (data sites aside); it type-checks; harness, suites and targeted scenarios unchanged (done) |
| 6c Unused parts | Parts VisualTeX never runs are deleted from the core source (as found by the usage inventory: virtual keyboard, MathLive's menus and toggles, scrim, environment popover, keystroke caption, speech output, sounds and haptics, static rendering and `<math-span>`/`<math-div>`, the Typst, MathJSON and extra SSR conversions, the Compute Engine hooks, the UI string tables, deprecated-option shims, the unused font lookup and render hooks, and every exported helper nothing references) | type check passes (also with unused-locals checking); module evaluation order unchanged; tests unchanged (done) |
| 6d One type check | The kernel source compiles under the app's strict settings; the app's types come from the core; the copy service validates with the kernel's parser instead of the npm package's (`mathlive/ssr`), the Node tests use the core, and the npm `mathlive` package is dropped | `tsc` of the app covers the core; no `mathlive` dependency (done: 525 strict errors fixed with the compiled kernel byte-identical; Node scripts that reach the kernel run with `tsx --import ../shared/visualtex-app/testing/kernel-node.mts`) |
| 6e One input listener | Key, beforeinput and composition dispatch and the keymap move into the core (§7); the app registers its commands | key, IME and shortcut tests unchanged (in progress: the field has one key entry, owned by the kernel, offering each keydown to the app's key commands kept by the editing core's host; & is decided by the core like Enter and Escape; next: the IME/Backslash guards and the auto-exit after composed input, owned twice today, move into the kernel's composition handling) |
| 6f macOS | macOS uses the shared core instead of its own kernel copy | macOS suites pass on the Mac |

## 11. Invariants checked on every formula of the corpus

1. Right-walk and left-walk visit the same allowed stops, in exactly opposite order; every stop is visited once.
2. Within one slot, caret x never decreases on Right and never increases on Left.
3. Each press moves the caret visibly (no two consecutive stops with the same caret rectangle), except where the
   spec allows it.
4. Tab visits slots in the structure table's order.
5. Typing a character at every allowed stop changes the saved LaTeX (no input lost).
6. Clicking the centre of each stop's caret bar returns that stop; where two carets coincide (the end of a radicand and
   the end of the radical), a click just beside the bar, on the item next to it, does.
7. The caret bar never overlaps a glyph's ink box of the item before it.
8. The empty-slot caret touches the marker's left edge and spans its height.
