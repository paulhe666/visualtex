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
import { tableColumns } from "../../visualtex-document/src/tableColumns.ts";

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

test("Obsidian's rules across lines: setext headings, code indented four spaces, lazy quote lines", () => {
  const facts = linesOf(
    "README\n======\n\nSecond\n---\n\nText:\n\n    code one\n        code two\n\n\tA tab-indented line\n\n- item\n\n    item text\n\n> quoted,\nlazy line\n",
  ).map((l) => l.syntax.facts);
  assert.equal(facts[0].setext, 1);
  assert.ok(facts[1].setextUnderline && !facts[1].hr);
  assert.equal(facts[3].setext, 2);
  assert.ok(facts[4].setextUnderline);
  assert.ok(facts[8].indentedCode && facts[8].codeTop && !facts[8].codeBottom);
  assert.ok(facts[9].indentedCode && facts[9].codeBottom);
  assert.ok(!facts[11].indentedCode, "a tab is the document's indent, never code");
  assert.ok(!facts[15].indentedCode, "four spaces under a list item go on with the item");
  assert.equal(facts[18].lazyQuote, 1);
});

test("a numbered list counts from its first number", () => {
  const facts = linesOf("1. a\n1. b\n1. c\n\nText\n\n57. foo\n1. bar\n\t1. nested\n\t1. nested\n1. baz\n\n> 1. one\n> 1. two\n").map((l) => l.syntax.facts);
  assert.deepEqual([facts[0].listNumber, facts[1].listNumber, facts[2].listNumber], [undefined, 2, 3]);
  assert.deepEqual([facts[6].listNumber, facts[7].listNumber, facts[8].listNumber, facts[9].listNumber, facts[10].listNumber], [undefined, 58, undefined, 2, 59]);
  assert.equal(facts[13].listNumber, 2, "in a quote too");
});

test("HTML blocks of the usual kinds", () => {
  const lines = linesOf(
    '<h1>Title</h1>\n<details>\n<summary>More</summary>\n\ntext\n</details>\n<div align="center">\ncentred\n</div>\n<pre>\n  code\n</pre>\n<p align="right"><img src="https://x.io/b.svg" width="120"></p>\n<div>\nunclosed\n',
  );
  const f = lines.map((l) => l.syntax.facts);
  assert.equal(f[0].htmlHeading, 1);
  assert.ok(f[1].htmlTag && f[5].htmlTag && f[6].htmlTag && f[8].htmlTag && f[9].htmlTag && f[11].htmlTag);
  assert.ok(f[2].htmlSummary);
  assert.equal(f[7].htmlAlign, "center");
  assert.ok(f[10].htmlPre);
  assert.equal(f[12].htmlAlign, "right");
  assert.deepEqual(lines[12].syntax.units.find((u) => u.kind === "htmlimage")?.widget, { kind: "image", src: "https://x.io/b.svg", alt: "", width: "120" });
  assert.ok(!f[13].htmlTag && !f[14].htmlAlign, "an unclosed <div> is text");
});

test("lists, headings and code fences in quotes and callouts; emoji; footnotes defined mid-file", () => {
  const lines = linesOf("> [!tip]\n> ```md\n> - [x] in code\n> ```\n> - [x] Milk\n> ## Heading\n\nSmile :smile: not `:smile:`.\n\nNote[^a].\n\n[^a]: The note.\n\nMore text.\n");
  const f = lines.map((l) => l.syntax.facts);
  assert.ok(f[1].quoteFence && f[2].quoteCode && f[3].quoteFence);
  assert.ok(f[4].list && f[4].quote, "> - item is a list item in the quote");
  assert.equal(f[5].header, 2);
  assert.deepEqual(lines[7].syntax.units.filter((u) => u.kind === "emoji").map((u) => u.widget), [{ kind: "text", text: "😄" }]);
  assert.equal(lines[9].syntax.units.find((u) => u.kind === "noteref")?.widget?.kind, "text");
  assert.equal(f[11].noteDefinition, 1);
  assert.equal(lines[11].syntax.text.slice(lines[11].syntax.units.find((u) => u.kind === "notedef")!.to), "The note.");
});

test("a table wider than the line wraps its long columns; a narrow one does not", () => {
  const table = (md: string) => {
    let found: import("prosemirror-model").Node | null = null;
    readDocumentFile(S, md, null).doc.descendants((n) => {
      if (n.type.name === "table" && !found) found = n;
      return !found;
    });
    return tableColumns(found!);
  };
  const wide = table("| Style | Shortcut | Example |\n| --- | --- | --- |\n| Bold | Command+B (Mac) or Ctrl+B (Windows/Linux), as in every editor | `**This is bold text**` |\n");
  assert.equal(wide[0].share, undefined, "a short column keeps its width");
  assert.ok(wide[1].share! > 0 && wide[2].share! > 0);
  assert.ok(wide.reduce((s, c) => s + (c.share ?? 0), 0) < 1);
  assert.ok(table("| a | b |\n| --- | --- |\n| 1 | 2 |\n").every((c) => c.share === undefined));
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
