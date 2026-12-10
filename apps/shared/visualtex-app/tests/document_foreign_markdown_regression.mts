// Markdown written elsewhere (GitHub READMEs, Obsidian notes, markdown-it's demo) as the document's lines read it
// (shared/visualtex-document cm5Markdown.ts, sourceMarkdown.ts): emphasis only where the line closes it, front matter
// only around YAML, pictures shown in place of their text (in a link too), reference links and their definitions,
// internal links by their text, comments hidden. Run from an app folder:
// tsx --import ../shared/visualtex-app/testing/node-loader.mjs ../shared/visualtex-app/tests/document_foreign_markdown_regression.mts
import { test } from "node:test";
import assert from "node:assert/strict";
import { EditorState } from "prosemirror-state";
import { documentSchema as S, readDocumentFile, sourceLivePlugin, sourceLines } from "../../visualtex-document/src/index.ts";
import { frontMatterEnd, startState, tokenizeLine } from "../../visualtex-document/src/cm5Markdown.ts";

/** The text of a line the tokenizer styles `kind` (strong, em, strikethrough, highlight), its markers aside. */
function styled(line: string, kind: string): string {
  return tokenizeLine(line, startState())
    .tokens.filter((t) => t.type.split(" ").includes(kind) && !t.type.split(" ").includes("formatting"))
    .map((t) => line.slice(t.from, t.to))
    .join("");
}

/** A file's lines as the document reads them. */
function linesOf(markdown: string) {
  const { doc } = readDocumentFile(S, markdown, null);
  return sourceLines(EditorState.create({ doc, plugins: [sourceLivePlugin()] }));
}

test("a mark the line does not close is text", () => {
  assert.equal(styled("***、---、___可以显示横线效果", "em"), "");
  assert.equal(styled("***、---、___可以显示横线效果", "strong"), "");
  assert.equal(styled("(<kbd>-</kbd> or <kbd>*</kbd>) lies directly below", "em"), "");
  assert.equal(styled("a lone ~~ and a lone == here", "strikethrough"), "");
  assert.equal(styled("a lone ~~ and a lone == here", "highlight"), "");
  // closed marks still format, the unclosed one before them as well as after
  assert.equal(styled("**bold** and *it* and *open", "strong"), "bold");
  assert.equal(styled("**bold** and *it* and *open", "em"), "it");
  assert.equal(styled("a * b and *c*", "em"), "c");
  assert.equal(styled("~~gone~~ ok", "strikethrough"), "gone");
});

test("front matter is YAML between the first two rules", () => {
  assert.equal(frontMatterEnd(["---", "title: Basic writing", "redirect_from:", "  - /a", "---", "Text"]), 4);
  assert.equal(frontMatterEnd(["---", "aliases:", "- Markdown", "# a comment", "---"]), 4);
  assert.equal(frontMatterEnd(["---", "---", "Text"]), 1);
  // markdown-it's demo begins with a rule, not with front matter
  assert.equal(frontMatterEnd(["---", "__Advertisement :)__", "", "- __[pica](https://x)__ - fast", "", "---", "# h1"]), -1);
  assert.equal(frontMatterEnd(["Text", "---", "a: b", "---"]), -1);
  assert.equal(frontMatterEnd(["---", "title: x"]), -1);
  const [first] = linesOf("---\n__Advertisement :)__\n\n---\n\n# Heading\n");
  assert.ok(!first.syntax.facts.frontMatter);
  assert.ok(first.syntax.facts.hr);
});

test("a picture is shown in place of its text, in a link too", () => {
  const [picture, , badge] = linesOf("![Minion](https://octodex.github.com/images/minion.png)\n\n[![LICENSE](https://img.shields.io/badge/l-MIT-green.svg)](https://github.com/x)\n");
  const image = picture.syntax.units.find((u) => u.kind === "image")!;
  assert.deepEqual(image.widget, { kind: "image", src: "https://octodex.github.com/images/minion.png", alt: "Minion" });
  assert.ok(image.plain?.some(([from, to]) => from === 2 && to === 8), "the text is hidden with the markers");
  const inner = badge.syntax.units.find((u) => u.kind === "image")!;
  const outer = badge.syntax.units.find((u) => u.kind === "link")!;
  assert.equal(inner.widget?.kind, "image");
  assert.equal(outer.href, "https://github.com/x");
  assert.ok(outer.from < inner.from && inner.to < outer.to);
});

test("reference links and pictures take their definitions' addresses; the definitions are drawn as nothing", () => {
  const lines = linesOf(
    "Full [text][id], collapsed [Pica][], shortcut [pica], picture ![Dojo][dojo], badge [![shield]][site], plain [word].\n\n" +
      '[id]: https://example.com/id "Title"\n[pica]: https://nodeca.github.io/pica/\n[dojo]: https://img.shields.io/dojo.svg\n[shield]: https://img.shields.io/s.svg\n[site]: https://site.example\n',
  );
  const units = lines[0].syntax.units;
  const hrefs = units.filter((u) => u.href).map((u) => `${u.kind}:${u.href}`);
  assert.ok(hrefs.includes("link:https://example.com/id"));
  assert.ok(hrefs.includes("link:https://nodeca.github.io/pica/"), "[Pica][] is the label pica");
  assert.ok(hrefs.includes("reflink:https://nodeca.github.io/pica/"));
  assert.ok(hrefs.includes("image:https://img.shields.io/dojo.svg"));
  assert.ok(hrefs.includes("refimage:https://img.shields.io/s.svg"));
  assert.ok(hrefs.includes("link:https://site.example"));
  assert.ok(!hrefs.some((h) => h.includes("word")), "brackets that name nothing stay text");
  assert.equal(units.find((u) => u.kind === "image")?.widget?.kind, "image");
  for (const line of lines.slice(2, 7)) assert.ok(line.syntax.facts.definition, line.syntax.text);
});

test("internal links show their text; comments are hidden", () => {
  const [line] = linesOf("See [[Views and editing mode#Reading view|Reading view]] and [[Note]], not ![[embed.png]]. a <!-- hidden --> b %% too %% c\n");
  const text = line.syntax.text;
  const links = line.syntax.units.filter((u) => u.kind === "wikilink");
  assert.equal(links.length, 2);
  const shown = links.map((u) => text.slice(u.marks[0][1], u.marks[1][0]));
  assert.deepEqual(shown, ["Reading view", "Note"]);
  assert.equal(links[0].href, "Views and editing mode#Reading view");
  const comments = line.syntax.units.filter((u) => u.kind === "comment").map((u) => text.slice(u.from, u.to));
  assert.deepEqual(comments, ["<!-- hidden -->", "%% too %%"]);
});
