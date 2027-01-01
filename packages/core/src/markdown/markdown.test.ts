// Feature coverage for the DOCX-document → Markdown export (eigenpal #595 port).
// Asserts the markdown subset skills rely on (headings, paragraphs, bold/italic,
// bullet + ordered lists, GFM tables, inline code, blockquotes, links) plus the
// clean-markdown preset (strip annotations/comments, flatten tracked changes,
// strip footnotes). The MD↔Document round-trip stability test lives with the
// skills bridge fixtures.

import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import { compileMarkdownToContent } from "@stll/docx-core";
import { paragraphNumberingReference } from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type {
  BlockContent,
  Document,
  Hyperlink,
  ListRendering,
  Paragraph,
  ParagraphContent,
  Run,
  StyleDefinitions,
  TableCell,
  TextFormatting,
} from "../types/document";
import { escapeInline, inlineBreaksToHtml } from "./escape";
import { fromMarkdown, toMarkdown } from "./index";
import { applyMarks } from "./renderRuns";
import type { MarkdownOptions } from "./types";

const run = (text: string, formatting?: TextFormatting): Run => ({
  type: "run",
  content: [{ type: "text", text }],
  ...(formatting ? { formatting } : {}),
});

const para = (
  content: Run[],
  extra?: { styleId?: string; listRendering?: ListRendering; paraId?: string },
): Paragraph => ({
  type: "paragraph",
  content,
  ...(extra?.styleId || extra?.listRendering
    ? {
        formatting: {
          ...(extra.styleId ? { styleId: extra.styleId } : {}),
          ...(extra.listRendering
            ? {
                numPr: paragraphNumberingReference({
                  numId: extra.listRendering.numId,
                  ilvl: extra.listRendering.level,
                }),
              }
            : {}),
        },
      }
    : {}),
  ...(extra?.listRendering ? { listRendering: extra.listRendering } : {}),
  ...(extra?.paraId ? { paraId: extra.paraId } : {}),
});

/**
 * The built-in styles the fixtures reference, defined the way a package
 * defines them: the id is arbitrary, `w:name` is what identifies the built-in.
 * The exporter classifies on the name and the outline level, never the id, so
 * a fixture that only set `styleId` would assert nothing about a real
 * document.
 */
const STYLES: StyleDefinitions = {
  styles: [
    {
      styleId: "Heading1",
      type: "paragraph",
      name: "heading 1",
      pPr: { outlineLevel: { kind: "heading", level: 0 } },
    },
    {
      styleId: "Heading2",
      type: "paragraph",
      name: "heading 2",
      pPr: { outlineLevel: { kind: "heading", level: 1 } },
    },
    {
      styleId: "Heading3",
      type: "paragraph",
      name: "heading 3",
      pPr: { outlineLevel: { kind: "heading", level: 2 } },
    },
    { styleId: "Quote", type: "paragraph", name: "Quote" },
    { styleId: "IntenseQuote", type: "paragraph", name: "Intense Quote" },
  ],
};

const doc = (
  content: BlockContent[],
  styles: StyleDefinitions = STYLES,
): Document => ({
  package: { document: { content }, styles },
});

const md = (content: BlockContent[], opts?: MarkdownOptions): string => {
  const document = doc(content);
  const renderings = content.flatMap((block) =>
    block.type === "paragraph" && block.listRendering
      ? [block.listRendering]
      : [],
  );
  if (renderings.length > 0) {
    const levels = [...new Set(renderings.map(({ level }) => level))].map(
      (level) => {
        const rendering = renderings.find(
          (candidate) => candidate.level === level,
        )!;
        const resolvedLevel = {
          ilvl: level,
          numFmt: rendering.isBullet
            ? ("bullet" as const)
            : ("decimal" as const),
          lvlText: /^\d{1,9}([.)])$/u.test(rendering.marker)
            ? `%${level + 1}${rendering.marker.slice(-1)}`
            : rendering.marker,
        };
        if (rendering.markerHidden) {
          return {
            ilvl: resolvedLevel.ilvl,
            numFmt: resolvedLevel.numFmt,
            lvlText: resolvedLevel.lvlText,
            rPr: { hidden: true },
          };
        }
        return resolvedLevel;
      },
    );
    document.package.numbering = {
      abstractNums: [{ abstractNumId: 1, levels }],
      nums: [{ numId: 1, abstractNumId: 1 }],
    };
  }
  return toMarkdown(document, opts);
};

const list = (
  level: number,
  isBullet: boolean,
  marker: string,
): ListRendering => ({
  marker,
  level,
  numId: 1,
  isBullet,
});

const parsedCharacters = (markdown: string) => {
  const characters: {
    char: string;
    bold: boolean;
    italic: boolean;
    strike: boolean;
    code: boolean;
    href?: string;
  }[] = [];
  const visit = (content: Paragraph["content"], href?: string): void => {
    for (const item of content) {
      if (item.type === "hyperlink") {
        visit(item.children, item.href);
        continue;
      }
      expect(item.type).toBe("run");
      if (item.type !== "run")
        throw new Error(`Unexpected parsed inline ${item.type}`);
      for (const part of item.content) {
        let text = "";
        if (part.type === "text") text = part.text;
        else if (part.type === "break") text = "\n";
        else if (part.type === "tab") text = "\t";
        else throw new Error(`Unexpected parsed run content ${part.type}`);
        for (const char of text) {
          characters.push({
            char,
            bold: item.formatting?.bold === true,
            italic: item.formatting?.italic === true,
            strike: item.formatting?.strike === true,
            code: item.formatting?.fontFamily?.ascii === "Courier New",
            ...(href === undefined ? {} : { href }),
          });
        }
      }
    }
  };
  for (const block of compileMarkdownToContent(markdown).content) {
    expect(block.type).toBe("paragraph");
    if (block.type !== "paragraph")
      throw new Error(`Unexpected parsed block ${block.type}`);
    visit(block.content);
  }
  return characters;
};

test(
  "mark delimiters preserve parsed text and formatting with generated edge whitespace",
  async () => {
    const href = "https://example.com/";
    const marks = {
      bold: { mark: "bold", formatting: { bold: true } },
      italic: { mark: "italic", formatting: { italic: true } },
      strike: { mark: "strike", formatting: { strike: true } },
      code: { mark: "code", formatting: { fontFamily: { ascii: "Consolas" } } },
    } as const satisfies Record<
      Parameters<typeof applyMarks>[1][number],
      {
        mark: Parameters<typeof applyMarks>[1][number];
        formatting: TextFormatting;
      }
    >;
    const whitespace = fc
      .array(fc.constantFrom(" ", "\t", "\u00a0", "\u2003"), { maxLength: 4 })
      .map((parts) => parts.join(""));
    await assertProperty(
      fc.property(whitespace, whitespace, (leading, trailing) => {
        const variants = Object.values(marks);
        for (let mask = 0; mask < 2 ** variants.length; mask++) {
          const active = variants.filter(
            (_, index) => (mask & (1 << index)) !== 0,
          );
          const selected = active.map(({ mark }) => mark);
          const expectedMarks = {
            bold: selected.includes("bold") && !selected.includes("code"),
            italic: selected.includes("italic") && !selected.includes("code"),
            strike: selected.includes("strike") && !selected.includes("code"),
            code: selected.includes("code"),
          };
          const inner = `${leading}First Second${trailing}`;
          const marked = applyMarks(escapeInline(inner), selected);
          const parsed = parsedCharacters(`Prefix ${marked} Suffix`);
          expect(parsed.map(({ char }) => char).join("")).toBe(
            parsedCharacters(`Prefix ${inner} Suffix`)
              .map(({ char }) => char)
              .join(""),
          );
          const from = "Prefix ".length + Array.from(leading).length;
          expect(parsed.slice(from, from + "First Second".length)).toEqual(
            Array.from("First Second", (char) => ({ char, ...expectedMarks })),
          );
          const formatting: TextFormatting = {};
          for (const { formatting: value } of active)
            Object.assign(formatting, value);
          for (const linked of [false, true]) {
            const formatted: Run = {
              type: "run",
              formatting,
              content: [
                { type: "text", text: "First" },
                { type: "break" },
                { type: "text", text: `${leading}Second${trailing}` },
              ],
            };
            const content: Paragraph["content"] = [run("Prefix ")];
            if (linked)
              content.push({
                type: "hyperlink",
                href,
                children: [formatted],
              });
            else content.push(formatted);
            content.push(run(" Suffix"));
            const rendered = toMarkdown(doc([{ type: "paragraph", content }]));
            const read = parsedCharacters(rendered);
            // The blanks after the break are text, and read back with it.
            expect(read.map(({ char }) => char).join("")).toBe(
              `Prefix First\n${leading}Second${trailing} Suffix`,
            );
            const plainMarks = {
              bold: false,
              italic: false,
              strike: false,
              code: false,
            };
            expect(read.filter(({ char }) => !/\s/u.test(char))).toEqual([
              ...Array.from("Prefix", (char) => ({ char, ...plainMarks })),
              ...Array.from("FirstSecond", (char) => ({
                char,
                ...expectedMarks,
                ...(linked ? { href } : {}),
              })),
              ...Array.from("Suffix", (char) => ({ char, ...plainMarks })),
            ]);
          }
        }
      }),
      {
        seed: 1634001732,
        numRuns: 40,
        id: "mark delimiters preserve parsed text and formatting with generated edge whitespace",
      },
    );
  },
  propertyTestTimeout(30_000),
);

test(
  "inline break encoding preserves generated line boundaries and unfinished whitespace",
  async () => {
    const core = fc.constantFrom("", "word", "\t", "文\t件", "\u00a0");
    await assertProperty(
      fc.property(
        fc.array(
          fc.record({
            core,
            spaces: fc.integer({ min: 0, max: 32 }),
            ending: fc.constantFrom("\n", "\r\n"),
          }),
          { maxLength: 12 },
        ),
        core,
        fc.integer({ min: 0, max: 32 }),
        (lines, tail, spaces) => {
          const unfinished = tail + " ".repeat(spaces);
          const text =
            lines
              .map((line) => line.core + " ".repeat(line.spaces) + line.ending)
              .join("") + unfinished;
          const expected =
            lines.map((line) => line.core + "<br>").join("") + unfinished;
          expect(inlineBreaksToHtml(text)).toBe(expected);
          expect(inlineBreaksToHtml(expected)).toBe(expected);
        },
      ),
      {
        seed: 1634001732,
        numRuns: 60,
        id: "inline break encoding preserves generated line boundaries and unfinished whitespace",
      },
    );
  },
  propertyTestTimeout(30_000),
);

describe("toMarkdown — block structure", () => {
  test("heading style → ATX heading at the matching level", () => {
    expect(md([para([run("Title")], { styleId: "Heading1" })])).toBe("# Title");
    expect(md([para([run("Sub")], { styleId: "Heading3" })])).toBe("### Sub");
  });

  test(
    "generated whitespace-only headings do not emit extra Markdown blocks",
    async () => {
      await assertProperty(
        fc.property(
          fc.array(fc.constantFrom(" ", "\t", "\n", "\u00a0", "\u2003"), {
            minLength: 1,
            maxLength: 12,
          }),
          fc.integer({ min: 1, max: 6 }),
          fc.record({
            bold: fc.boolean(),
            italic: fc.boolean(),
            strike: fc.boolean(),
          }),
          (whitespace, level, formatting) => {
            expect(
              md([
                para([run(whitespace.join(""), formatting)], {
                  styleId: `Heading${level}`,
                }),
                para([run("Tail.")]),
              ]),
            ).toBe("Tail.");
            expect(
              md([para([run("Title")], { styleId: `Heading${level}` })]),
            ).toBe(`${"#".repeat(level)} Title`);
          },
        ),
        {
          seed: 717860451,
          numRuns: 100,
          id: "generated whitespace-only headings do not emit extra Markdown blocks",
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "generated heading breaks preserve one Markdown block",
    async () => {
      await assertProperty(
        fc.property(
          fc.array(
            fc.constantFrom("line", "page", "column", "tab", "softHyphen"),
            {
              minLength: 1,
              maxLength: 8,
            },
          ),
          fc.integer({ min: 1, max: 6 }),
          fc.boolean(),
          fc.record({
            bold: fc.boolean(),
            italic: fc.boolean(),
            strike: fc.boolean(),
          }),
          (breaks, level, numbered, formatting) => {
            const content: Run["content"] = [{ type: "text", text: "First" }];
            for (const kind of breaks) {
              switch (kind) {
                case "line":
                case "page":
                case "column":
                  content.push({
                    type: "break",
                    breakType: kind === "line" ? "textWrapping" : kind,
                  });
                  break;
                case "tab":
                case "softHyphen":
                  content.push({ type: kind });
                  break;
                default: {
                  const unhandled: never = kind;
                  throw new Error(`Unhandled break ${unhandled}`);
                }
              }
              content.push({ type: "text", text: "Next" });
            }
            for (const code of [false, true]) {
              const rendered = md([
                para(
                  [
                    {
                      type: "run",
                      content,
                      formatting: code
                        ? { fontFamily: { ascii: "Consolas" } }
                        : formatting,
                    },
                  ],
                  {
                    styleId: `Heading${level}`,
                    ...(numbered
                      ? { listRendering: list(0, false, "1.") }
                      : {}),
                  },
                ),
                para([run("Tail.")]),
              ]);
              expect(rendered.split("\n\n")).toHaveLength(2);
              expect(rendered.split("\n\n").at(0)).not.toContain("\n");
              expect(rendered.match(/<br>/gu)?.length ?? 0).toBe(
                breaks.reduce(
                  (count, kind) =>
                    count +
                    {
                      line: 1,
                      page: 0,
                      column: 1,
                      tab: 0,
                      softHyphen: 0,
                    }[kind],
                  0,
                ),
              );
            }
          },
        ),
        {
          seed: 1634001732,
          numRuns: 60,
          id: "generated heading breaks preserve one Markdown block",
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("a whitespace heading keeps its visible list label", () => {
    expect(
      md([
        para([run(" ")], {
          styleId: "Heading1",
          listRendering: list(0, false, "1."),
        }),
      ]),
    ).toBe("# 1.  ");
  });

  test("an empty heading keeps its visible list label", () => {
    expect(
      md([
        para([], {
          styleId: "Heading1",
          listRendering: list(0, false, "1."),
        }),
        para([run("Scope")], { styleId: "Heading1" }),
      ]),
    ).toBe("# 1.\n\n# Scope");
    // Without a label it carries no text block.
    expect(md([para([], { styleId: "Heading1" }), para([run("Scope")])])).toBe(
      "Scope",
    );
  });

  test("plain paragraphs join with a blank line", () => {
    expect(md([para([run("One")]), para([run("Two")])])).toBe("One\n\nTwo");
  });

  test("Quote style becomes a blockquote", () => {
    expect(md([para([run("Cited")], { styleId: "Quote" })])).toBe("> Cited");
  });

  test("a localized Word's heading and quote styles export the same", () => {
    // What a Czech, German and French Word write: the style id is the UI name
    // stripped of spaces and accents, and only `w:name` identifies the
    // built-in. None of these ids contain "heading".
    const localized: StyleDefinitions = {
      styles: [
        {
          styleId: "Nadpis1",
          type: "paragraph",
          name: "heading 1",
          pPr: { outlineLevel: { kind: "heading", level: 0 } },
        },
        { styleId: "berschrift2", type: "paragraph", name: "heading 2" },
        { styleId: "Titre3", type: "paragraph", name: "heading 3" },
        { styleId: "Zitat", type: "paragraph", name: "Quote" },
      ],
    };
    const content = [
      para([run("Smlouva")], { styleId: "Nadpis1" }),
      para([run("Vertrag")], { styleId: "berschrift2" }),
      para([run("Contrat")], { styleId: "Titre3" }),
      para([run("Zitiert")], { styleId: "Zitat" }),
    ];
    expect(toMarkdown(doc(content, localized))).toBe(
      "# Smlouva\n\n## Vertrag\n\n### Contrat\n\n> Zitiert",
    );
  });

  test('a style id containing "heading" is not a heading on its own', () => {
    // `ClauseHeading1` is a custom style with no outline level and no built-in
    // name: matching the id would turn every clause into an ATX heading.
    const custom: StyleDefinitions = {
      styles: [
        {
          styleId: "ClauseHeading1",
          type: "paragraph",
          name: "Clause Heading",
        },
      ],
    };
    expect(
      toMarkdown(
        doc(
          [para([run("Definitions")], { styleId: "ClauseHeading1" })],
          custom,
        ),
      ),
    ).toBe("Definitions");
  });

  test("a custom style's outline level makes it a heading", () => {
    const custom: StyleDefinitions = {
      styles: [
        {
          styleId: "ClauseHeading1",
          type: "paragraph",
          name: "Clause Heading",
          pPr: { outlineLevel: { kind: "heading", level: 1 } },
        },
      ],
    };
    expect(
      toMarkdown(
        doc(
          [para([run("Definitions")], { styleId: "ClauseHeading1" })],
          custom,
        ),
      ),
    ).toBe("## Definitions");
  });

  test("block markers after an inline break are escaped", () => {
    const para1: Paragraph = {
      type: "paragraph",
      content: [
        {
          type: "run",
          content: [
            { type: "text", text: "Intro" },
            { type: "break" },
            { type: "text", text: "# Clause" },
          ],
        },
      ],
    };
    expect(md([para1])).toBe("Intro  \n\\# Clause");
  });

  test("a plain paragraph that begins with block syntax is escaped", () => {
    // Literal legal text must not be reclassified as a heading/list/quote.
    expect(md([para([run("# Not a heading")])])).toBe("\\# Not a heading");
    expect(md([para([run("- not a bullet")])])).toBe("\\- not a bullet");
    expect(md([para([run("1. not a list")])])).toBe("1\\. not a list");
    expect(md([para([run("> not a quote")])])).toBe("\\> not a quote");
  });

  test("bullet and ordered lists keep Word's exact marker", () => {
    const out = md([
      para([run("first")], { listRendering: list(0, true, "•") }),
      para([run("second")], { listRendering: list(0, true, "•") }),
    ]);
    expect(out).toBe("- first\n- second");

    const ordered = md([
      para([run("a")], { listRendering: list(0, false, "1.") }),
      para([run("b")], { listRendering: list(0, false, "2.") }),
    ]);
    expect(ordered).toBe("1. a\n2. b");
  });

  test.each([list(0, true, "•"), list(0, false, "1.")])(
    "prose keeps leading blanks after a $marker list item",
    (listRendering) => {
      for (let indent = 1; indent <= 8; indent++) {
        const text = `${" ".repeat(indent)}Following prose`;
        const markdown = md([
          para([run("List item")], { listRendering }),
          para([run(text)]),
        ]);
        const blocks = compileMarkdownToContent(markdown).content;
        expect(blocks).toHaveLength(2);
        const following = blocks.at(1);
        expect(following?.type).toBe("paragraph");
        if (following?.type !== "paragraph") return;
        expect(following.formatting?.numPr).toBeUndefined();
        expect(following.content).toEqual([run(text, {})]);
      }
    },
  );

  test("valid numbering renders a list item without a cached projection", () => {
    const document = doc([
      {
        type: "paragraph",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
        },
        content: [run("first")],
      },
    ]);
    document.package.numbering = {
      abstractNums: [
        {
          abstractNumId: 1,
          levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "%1." }],
        },
      ],
      nums: [{ numId: 1, abstractNumId: 1 }],
    };

    expect(toMarkdown(document)).toBe("1. first");
  });

  test("a stale cached projection without paragraph or style numbering exports as plain prose", () => {
    const document = doc([
      {
        type: "paragraph",
        content: [run("text")],
        listRendering: list(0, false, "1."),
      },
    ]);
    document.package.numbering = {
      abstractNums: [
        {
          abstractNumId: 1,
          levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "%1." }],
        },
      ],
      nums: [{ numId: 1, abstractNumId: 1 }],
    };

    expect(toMarkdown(document)).toBe("text");
  });

  test("a package-free paragraph carrying only its list projection exports as a list", () => {
    expect(
      toMarkdown(
        doc([
          {
            type: "paragraph",
            content: [run("text")],
            listRendering: list(0, false, "1."),
          },
        ]),
      ),
    ).toBe("1. text");
  });

  test("a hidden list marker (w:vanish) exports as plain prose", () => {
    const hidden: ListRendering = { ...list(0, true, "•"), markerHidden: true };
    expect(md([para([run("text")], { listRendering: hidden })])).toBe("text");
  });

  // A numbered heading is how most numbered contracts number their clauses;
  // the heading used to return before its list rendering was looked at.
  test("a numbered heading keeps its number, counted with the list items around it", () => {
    const numbered = (level: number, template: string): ListRendering => ({
      ...list(level, false, template),
      levelNumFmts: Array.from({ length: level + 1 }, () => "decimal" as const),
    });
    const out = md([
      para([run("Scope")], {
        styleId: "Heading2",
        listRendering: numbered(0, "%1."),
      }),
      para([run("Definitions")], {
        styleId: "Heading3",
        listRendering: numbered(1, "%1.%2."),
      }),
      para([run("an item")], { listRendering: numbered(1, "%1.%2.") }),
      para([run("another")], { listRendering: numbered(1, "%1.%2.") }),
      para([run("Payment")], {
        styleId: "Heading2",
        listRendering: numbered(0, "%1."),
      }),
    ]);
    // Headings and custom-label prose each occupy their own Markdown block.
    // A single newline between custom labels merges two authored paragraphs.
    expect(out).toBe(
      "## 1. Scope\n\n### 1.1. Definitions\n\n1.2. an item\n\n1.3. another\n\n## 2. Payment",
    );
    const imported = compileMarkdownToContent(out).content;
    expect(imported).toHaveLength(5);
    const prose = imported.filter(
      (block) =>
        block.type === "paragraph" &&
        block.formatting?.outlineLevel === undefined,
    );
    expect(
      prose.map((block) => {
        expect(block.type).toBe("paragraph");
        if (block.type !== "paragraph")
          throw new Error(`Unexpected block ${block.type}`);
        expect(block.listRendering).toBeUndefined();
        return {
          kind: block.type,
          text: block.content
            .flatMap((item) =>
              item.type === "run"
                ? item.content.flatMap((part) =>
                    part.type === "text" ? [part.text] : [],
                  )
                : [],
            )
            .join(""),
        };
      }),
    ).toEqual([
      { kind: "paragraph", text: "1.2. an item" },
      { kind: "paragraph", text: "1.3. another" },
    ]);
    const oldOutput = out.replace("an item\n\n1.3.", "an item\n1.3.");
    expect(compileMarkdownToContent(oldOutput).content).toHaveLength(4);
  });

  test("a numbered heading whose level hides its marker (w:vanish) stays unnumbered", () => {
    const hidden: ListRendering = {
      ...list(0, false, "%1."),
      markerHidden: true,
    };
    expect(
      md([
        para([run("Scope")], { styleId: "Heading2", listRendering: hidden }),
      ]),
    ).toBe("## Scope");
  });

  test("a bulleted heading shows its glyph", () => {
    expect(
      md([
        para([run("Note")], {
          styleId: "Heading2",
          listRendering: list(0, true, "•"),
        }),
      ]),
    ).toBe("## • Note");
  });
});

describe("toMarkdown — inline marks", () => {
  test("bold, italic, and combined", () => {
    expect(md([para([run("x", { bold: true })])])).toBe("**x**");
    expect(md([para([run("x", { italic: true })])])).toBe("*x*");
    expect(md([para([run("x", { bold: true, italic: true })])])).toBe(
      "***x***",
    );
  });

  test("hidden runs (w:vanish) are dropped", () => {
    expect(md([para([run("Keep"), run("Hidden", { hidden: true })])])).toBe(
      "Keep",
    );
  });

  test("strikethrough", () => {
    expect(md([para([run("x", { strike: true })])])).toBe("~~x~~");
  });

  test("inline code is inferred from a monospace font", () => {
    expect(
      md([para([run("code()", { fontFamily: { ascii: "Consolas" } })])]),
    ).toBe("`code()`");
  });

  test("inline code with backticks uses a longer fence", () => {
    const mono = { fontFamily: { ascii: "Consolas" } };
    expect(md([para([run("a``b", mono)])])).toBe("```a``b```");
    // Content beginning with a backtick gets an inner space.
    expect(md([para([run("`x", mono)])])).toBe("`` `x ``");
  });

  test("a math equation exports its plain-text fallback", () => {
    const out = toMarkdown({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                run("E="),
                {
                  type: "mathEquation",
                  display: "inline",
                  ommlXml: "<m/>",
                  plainText: "mc^2",
                },
              ],
            },
          ],
        },
      },
    });
    expect(out).toBe("E=mc^2");
  });

  test("a hyperlink renders inline", () => {
    const link: Hyperlink = {
      type: "hyperlink",
      href: "https://example.com",
      children: [run("here")],
    };
    expect(toMarkdown(doc([{ type: "paragraph", content: [link] }]))).toBe(
      "[here](https://example.com)",
    );
  });

  test("reference-mode link destinations are escaped", () => {
    const link: Hyperlink = {
      type: "hyperlink",
      href: "https://x.com/a b(c)",
      children: [run("t")],
    };
    const out = toMarkdown(doc([{ type: "paragraph", content: [link] }]), {
      hyperlinks: "reference",
    });
    expect(out).toBe("[t][1]\n\n[1]: https://x.com/a%20b%28c%29");
  });

  test("an unbalanced paren in an inline link destination is encoded", () => {
    const link: Hyperlink = {
      type: "hyperlink",
      href: "https://example.com/a)b",
      children: [run("x")],
    };
    // `encodeURIComponent` leaves parens untouched, so without explicit
    // encoding the `)` would close the `[x](…)` destination early.
    expect(toMarkdown(doc([{ type: "paragraph", content: [link] }]))).toBe(
      "[x](https://example.com/a%29b)",
    );
  });
});

describe("toMarkdown — tables", () => {
  test("a simple table renders as GFM", () => {
    const table: BlockContent = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            { type: "tableCell", content: [para([run("A")])] },
            { type: "tableCell", content: [para([run("B")])] },
          ],
        },
        {
          type: "tableRow",
          cells: [
            { type: "tableCell", content: [para([run("1")])] },
            { type: "tableCell", content: [para([run("2")])] },
          ],
        },
      ],
    };
    expect(md([table])).toBe("| A | B |\n| --- | --- |\n| 1 | 2 |");
  });

  test("a heading or quote in a cell writes its text, as a cell holds inline content", () => {
    // GFM reads `## ` and `> ` inside a cell as literal text, so the cell
    // would show words the readers that list the paragraph do not.
    for (const styleId of ["Heading1", "Heading2", "Heading3", "Quote"]) {
      const table: BlockContent = {
        type: "table",
        rows: [
          {
            type: "tableRow",
            cells: [
              {
                type: "tableCell",
                content: [para([run("Price")], { styleId })],
              },
              { type: "tableCell", content: [para([run("12 months")])] },
            ],
          },
        ],
      };
      expect(md([table])).toBe("| Price | 12 months |\n| --- | --- |");
      // The same paragraph outside the table keeps its block syntax.
      expect(md([para([run("Price")], { styleId })])).not.toBe("Price");
    }
  });

  test("a literal pipe in a cell is encoded so it is not a column break", () => {
    const table: BlockContent = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [{ type: "tableCell", content: [para([run("a|b")])] }],
        },
      ],
    };
    expect(md([table])).toBe("| a&#124;b |\n| --- |");
  });

  test("a merged cell falls back to inline HTML with colspan", () => {
    const table: BlockContent = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              formatting: { gridSpan: 2 },
              content: [para([run("Span")])],
            },
          ],
        },
        {
          type: "tableRow",
          cells: [
            { type: "tableCell", content: [para([run("L")])] },
            { type: "tableCell", content: [para([run("R")])] },
          ],
        },
      ],
    };
    expect(md([table])).toBe(
      '<table>\n  <tr>\n    <th colspan="2">Span</th>\n  </tr>\n  <tr>\n    <td>L</td>\n    <td>R</td>\n  </tr>\n</table>',
    );
  });

  test("numbered paragraphs in a merged cell keep their labels and advance the list", () => {
    const document = fromMarkdown("1. First\n2. Cleared\n3. Next");
    const blocks = document.package.document.content;
    const [first, cleared] = blocks;
    if (first?.type !== "paragraph" || cleared?.type !== "paragraph") {
      throw new Error("Expected list paragraphs");
    }
    cleared.content = [];
    blocks.splice(0, 2, {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              formatting: { gridSpan: 2 },
              content: [first, cleared],
            },
          ],
        },
      ],
    });
    expect(toMarkdown(document)).toBe(
      '<table>\n  <tr>\n    <th colspan="2">1. First<br>2.</th>\n  </tr>\n</table>\n\n3. Next',
    );
  });

  test("math in an HTML-fallback table cell exports its fallback", () => {
    const table: BlockContent = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              formatting: { gridSpan: 2 },
              content: [
                {
                  type: "paragraph",
                  content: [
                    run("E="),
                    {
                      type: "mathEquation",
                      display: "inline",
                      ommlXml: "<m/>",
                      plainText: "mc^2",
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
    };
    expect(md([table])).toContain("E=mc^2");
  });

  describe("vertical merges follow the readers' projection", () => {
    const cell = (
      text: string | undefined,
      vMerge?: "restart" | "continue",
    ): TableCell => ({
      type: "tableCell",
      ...(vMerge === undefined ? {} : { formatting: { vMerge } }),
      content: [para(text === undefined ? [] : [run(text)])],
    });
    const table = (rows: TableCell[][]): BlockContent => ({
      type: "table",
      rows: rows.map((cells) => ({ type: "tableRow", cells })),
    });

    test("a placeholder continuation joins its restart", () => {
      expect(
        md([
          table([
            [cell("A", "restart"), cell("B")],
            [cell(undefined, "continue"), cell("C")],
          ]),
        ]),
      ).toBe(
        '<table>\n  <tr>\n    <th rowspan="2">A</th>\n    <th>B</th>\n  </tr>\n  <tr>\n    <td>C</td>\n  </tr>\n</table>',
      );
    });

    test("a continuation with text keeps it in a cell of its own", () => {
      expect(
        md([
          table([
            [cell("A", "restart"), cell("B")],
            [cell("term", "continue"), cell("C")],
          ]),
        ]),
      ).toBe(
        "<table>\n  <tr>\n    <th>A</th>\n    <th>B</th>\n  </tr>\n  <tr>\n    <td>term</td>\n    <td>C</td>\n  </tr>\n</table>",
      );
    });

    test("a continuation with no restart above is a cell of its own", () => {
      expect(
        md([
          table([
            [cell(undefined), cell("B")],
            [cell(undefined, "continue"), cell("C")],
          ]),
        ]),
      ).toBe(
        "<table>\n  <tr>\n    <th></th>\n    <th>B</th>\n  </tr>\n  <tr>\n    <td></td>\n    <td>C</td>\n  </tr>\n</table>",
      );
    });
  });
});

describe("toMarkdown — a page break is no text", () => {
  // Readers show no text for a page break, and Markdown has no pages: the
  // block it sits in stays one block, with nothing written for it.
  const pageBreak: Run = {
    type: "run",
    content: [{ type: "break", breakType: "page" }],
  };

  test("inside a paragraph", () => {
    expect(md([para([run("Before"), pageBreak, run(" after")])])).toBe(
      "Before after",
    );
  });

  test("before a list item's text", () => {
    expect(
      md([
        para([run("Item")], { listRendering: list(0, true, "•") }),
        para([pageBreak, run("Next")], { listRendering: list(1, true, "o") }),
      ]),
    ).toBe("- Item\n  - Next");
  });

  test("in an HTML table cell", () => {
    const table: BlockContent = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              formatting: { gridSpan: 2 },
              content: [para([run("Before"), pageBreak, run(" after")])],
            },
          ],
        },
      ],
    };
    expect(md([table])).toBe(
      '<table>\n  <tr>\n    <th colspan="2">Before after</th>\n  </tr>\n</table>',
    );
  });
});

describe("toMarkdown — clean preset for skills", () => {
  const clean: MarkdownOptions = {
    annotations: "strip",
    trackedChanges: "clean",
    comments: "strip",
    hyperlinks: "inline",
    footnotes: "strip",
  };

  test("a footnote reference is dropped (no marker, no trailer)", () => {
    const content: Paragraph["content"] = [
      run("text"),
      { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
    ];
    const out = toMarkdown(
      {
        package: {
          document: { content: [{ type: "paragraph", content }] },
          footnotes: [
            { type: "footnote", id: 1, content: [para([run("note")])] },
          ],
        },
      },
      clean,
    );
    expect(out).toBe("text");
  });

  test("footnotes are kept by default", () => {
    const content: Paragraph["content"] = [
      run("text"),
      { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
    ];
    const out = toMarkdown({
      package: {
        document: { content: [{ type: "paragraph", content }] },
        footnotes: [
          { type: "footnote", id: 1, content: [para([run("note")])] },
        ],
      },
    });
    expect(out).toBe("text[^1]\n\n[^1]: note");
  });

  test.each([" ", "  ", "\t"])(
    "the blank %j between a note's number and its text is not written",
    (blank) => {
      const content: Paragraph["content"] = [
        run("text"),
        { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
      ];
      const out = toMarkdown({
        package: {
          document: { content: [{ type: "paragraph", content }] },
          footnotes: [
            {
              type: "footnote",
              id: 1,
              content: [para([run(`${blank}first`)]), para([run(" second")])],
            },
          ],
        },
      });
      expect(out).toBe("text[^1]\n\n[^1]: first second");
    },
  );

  test("a point comment (commentReference) is preserved in sidecar mode", () => {
    const content: Paragraph["content"] = [
      run("text"),
      { type: "commentReference", id: 5 },
    ];
    const out = toMarkdown(
      {
        package: {
          document: {
            content: [{ type: "paragraph", content }],
            comments: [{ id: 5, author: "R", content: [para([run("note")])] }],
          },
        },
      },
      { comments: "sidecar" },
    );
    expect(out).toBe("text[^c1]\n\n## Comments\n[^c1]: R: note");
  });

  test("a comment marker reads the same inside a revision wrapper or beside it", () => {
    const info = { id: 1, author: "R", date: "2026-01-01T00:00:00Z" };
    const render = (
      content: Paragraph["content"],
      trackedChanges: "clean" | "markup",
    ) =>
      toMarkdown(
        {
          package: {
            document: {
              content: [{ type: "paragraph", content }],
              comments: [
                { id: 5, author: "R", content: [para([run("note")])] },
              ],
            },
          },
        },
        { comments: "sidecar", trackedChanges },
      );
    const inside: Paragraph["content"] = [
      {
        type: "deletion",
        info,
        content: [{ type: "commentRangeStart", id: 5 }, run("gone")],
      },
      { type: "commentRangeEnd", id: 5 },
      run("kept"),
    ];
    const beside: Paragraph["content"] = [
      { type: "commentRangeStart", id: 5 },
      { type: "deletion", info, content: [run("gone")] },
      { type: "commentRangeEnd", id: 5 },
      run("kept"),
    ];
    for (const trackedChanges of ["clean", "markup"] as const) {
      expect(render(inside, trackedChanges)).toBe(
        render(beside, trackedChanges),
      );
      expect(render(inside, trackedChanges)).toContain("[^c1]");
    }
  });

  test("comment sidecar text includes hyperlink/field text, not just runs", () => {
    const commentPara: Paragraph = {
      type: "paragraph",
      content: [
        run("see "),
        {
          type: "hyperlink",
          href: "https://x",
          children: [run("link")],
        },
      ],
    };
    const content: Paragraph["content"] = [
      run("x"),
      { type: "commentReference", id: 7 },
    ];
    const out = toMarkdown(
      {
        package: {
          document: {
            content: [{ type: "paragraph", content }],
            comments: [{ id: 7, author: "A", content: [commentPara] }],
          },
        },
      },
      { comments: "sidecar" },
    );
    expect(out).toBe("x[^c1]\n\n## Comments\n[^c1]: A: see link");
  });

  // Each record carries its own revision id, as a package's records do.
  const delMark = (id = 1): Paragraph["pPrMark"] => ({
    kind: "del",
    info: { id, author: "A" },
  });

  test("a deleted paragraph mark merges into the next paragraph on accept", () => {
    const first: Paragraph = {
      type: "paragraph",
      content: [run("Hello")],
      pPrMark: delMark(),
    };
    // Word's join keeps the first paragraph's properties and concatenates the
    // runs; "annotate" mode (default) leaves both paragraphs intact.
    expect(md([first, para([run(" world")])], clean)).toBe("Hello world");
    expect(md([first, para([run(" world")])])).toBe("Hello\n\n&#32;world");
  });

  test("the merged paragraph is the next one, with its properties", () => {
    const heading: Paragraph = {
      type: "paragraph",
      content: [run("Title")],
      formatting: { styleId: "Heading1" },
      pPrMark: delMark(),
    };
    // The heading's mark goes: the paragraph left ends with the body's mark.
    expect(md([heading, para([run(" tail")])], clean)).toBe("Title tail");
    const body: Paragraph = { ...para([run("Body ")]), pPrMark: delMark() };
    const title: Paragraph = {
      type: "paragraph",
      content: [run("title")],
      formatting: { styleId: "Heading1" },
    };
    expect(md([body, title], clean)).toBe("# Body title");
  });

  test("a wholly deleted paragraph leaves the next paragraph's properties alone", () => {
    const deletedItem: Paragraph = {
      type: "paragraph",
      content: [
        { type: "bookmarkStart", id: 1, name: "item" },
        {
          type: "deletion",
          info: { id: 2, author: "A" },
          content: [run("Gone")],
        },
        { type: "bookmarkEnd", id: 1 },
      ],
      formatting: { styleId: "Heading1" },
      pPrMark: delMark(),
    };
    // Accepting removes the paragraph; the one below keeps its own style, as
    // the editor's accept does.
    expect(md([deletedItem, para([run("Body")])], clean)).toBe("Body");
  });

  test("a deleted paragraph whose insertion was deleted again counts as empty", () => {
    const deletedItem: Paragraph = {
      type: "paragraph",
      content: [
        {
          type: "insertion",
          info: { id: 3, author: "A" },
          content: [
            {
              type: "deletion",
              info: { id: 4, author: "B" },
              content: [run("Gone")],
            },
          ],
        },
      ],
      formatting: { styleId: "Heading1" },
      pPrMark: delMark(),
    };
    expect(md([deletedItem, para([run("Body")])], clean)).toBe("Body");
  });

  test("a chain of deleted marks collapses into one paragraph", () => {
    const a: Paragraph = {
      type: "paragraph",
      content: [run("A")],
      pPrMark: delMark(),
    };
    const b: Paragraph = {
      type: "paragraph",
      content: [run("B")],
      pPrMark: delMark(2),
    };
    expect(md([a, b, para([run("C")])], clean)).toBe("ABC");
  });

  test("a deleted mark before a table runs its words into the first cell", () => {
    const para1: Paragraph = {
      type: "paragraph",
      content: [run("Lead")],
      pPrMark: delMark(),
    };
    const table = (pending: boolean): BlockContent => ({
      type: "table",
      rows: [
        {
          type: "tableRow",
          ...(pending && {
            structuralChange: {
              type: "tableRowInsertion",
              info: { id: 5, author: "A" },
            },
          }),
          cells: [{ type: "tableCell", content: [para([run("X")])] }],
        },
      ],
    });
    expect(md([para1, table(false)], clean)).toBe("| LeadX |\n| --- |");
    // A pending row is accepted with the mark, so its cell receives them too.
    expect(md([para1, table(true)], clean)).toBe("| LeadX |\n| --- |");
    // Words before an emptied paragraph join it and run on with it; the
    // emptied one leaves nothing of its own.
    const emptied: Paragraph = {
      type: "paragraph",
      content: [
        {
          type: "deletion",
          info: { id: 2, author: "A" },
          content: [run("Gone")],
        },
      ],
      pPrMark: delMark(3),
    };
    expect(md([para1, emptied, table(false)], clean)).toBe(
      "| LeadX |\n| --- |",
    );
  });
});

describe("toMarkdown — a tag split across runs", () => {
  test.each([
    [["<", "Name of party>"]],
    [["<Name", " of party>"]],
    [["<Na", "me of party>"]],
  ])("%j stays text", (parts) => {
    const out = md([para(parts.map((part) => run(part, { bold: true })))]);
    const [block] = compileMarkdownToContent(out).content;
    const text =
      block?.type === "paragraph"
        ? block.content
            .flatMap((item) => (item.type === "run" ? item.content : []))
            .map((item) => (item.type === "text" ? item.text : ""))
            .join("")
        : "";
    expect(text).toBe(parts.join(""));
  });
});

describe("toMarkdown — tabs", () => {
  const tabbed = (...parts: (string | null)[]): Run => ({
    type: "run",
    content: parts.map((part) =>
      part === null ? { type: "tab" as const } : { type: "text", text: part },
    ),
  });

  test("a tab is written as a tab and read back as one", () => {
    const out = md([para([tabbed("Name:", null, "Jan")])]);
    expect(out).toBe("Name:\tJan");
    const [imported] = compileMarkdownToContent(out).content;
    expect(
      imported?.type === "paragraph"
        ? imported.content.flatMap((item) =>
            item.type === "run" ? item.content : [],
          )
        : [],
    ).toEqual([
      { type: "text", text: "Name:" },
      { type: "tab" },
      { type: "text", text: "Jan" },
    ]);
  });

  test("a paragraph that starts with a tab or wide blanks stays a paragraph", () => {
    const out = md([
      para([tabbed(null, "Indented")]),
      para([run("     Centred")]),
      para([run("Next")]),
    ]);
    expect(out).toBe(
      "&#9;Indented\n\n&#32;&#32;&#32;&#32;&#32;Centred\n\nNext",
    );
    expect(
      compileMarkdownToContent(out).content.map((block) => block.type),
    ).toEqual(["paragraph", "paragraph", "paragraph"]);
  });
});

describe("toMarkdown — a paragraph starting with a line break", () => {
  test("stays one paragraph with no stray backslash", () => {
    const broken: Run = {
      type: "run",
      content: [{ type: "break" }, { type: "text", text: "After" }],
    };
    const out = md([
      para([run("Before")]),
      para([broken]),
      para([run("Next")]),
    ]);
    const blocks = compileMarkdownToContent(out).content;
    expect(blocks.map((block) => block.type)).toEqual([
      "paragraph",
      "paragraph",
      "paragraph",
    ]);
    expect(out).not.toContain("\n\\\n");
  });
});

describe("toMarkdown — adjacent runs and links with equal formatting", () => {
  const inlinePara = (content: ParagraphContent[]): Paragraph => ({
    type: "paragraph",
    content,
  });
  const link = (href: string, children: Run[]): Hyperlink => ({
    type: "hyperlink",
    href,
    children,
  });
  const cellTable = (content: ParagraphContent[]): BlockContent => ({
    type: "table",
    rows: [
      {
        type: "tableRow",
        cells: [
          {
            type: "tableCell",
            formatting: { gridSpan: 2 },
            content: [para([run("Header")])],
          },
        ],
      },
      {
        type: "tableRow",
        cells: [
          { type: "tableCell", content: [inlinePara(content)] },
          { type: "tableCell", content: [para([run("tail")])] },
        ],
      },
    ],
  });

  test("joins adjacent equally formatted runs and keeps split links separate in a normal paragraph", () => {
    expect(
      md([
        para([
          run("Period", { italic: true }),
          run(" schedule", { italic: true }),
        ]),
      ]),
    ).toBe("*Period schedule*");
    expect(
      md([para([run("Bold", { bold: true }), run(" text", { bold: true })])]),
    ).toBe("**Bold text**");
    expect(
      md([
        para([
          run("Both", { bold: true, italic: true }),
          run(" marks", { bold: true, italic: true }),
        ]),
      ]),
    ).toBe("***Both marks***");
    expect(
      md([
        para([run("Old", { strike: true }), run(" words", { strike: true })]),
      ]),
    ).toBe("~~Old words~~");
    // Split links in normal paragraphs stay separate so differing inline marks
    // (such as monospace code spans or emphasis) do not collide in Markdown.
    expect(
      md([
        inlinePara([
          link("https://example.org", [run("Exam")]),
          link("https://example.org", [run("ple")]),
        ]),
      ]),
    ).toBe("[Exam](https://example.org)[ple](https://example.org)");
    expect(
      md([
        inlinePara([
          link("u:x", [run("foo", { fontFamily: { ascii: "Consolas" } })]),
          link("u:x", [
            run("bar", { fontFamily: { ascii: "Consolas" }, bold: true }),
          ]),
        ]),
      ]),
    ).toBe("[`foo`](u:x)[`bar`](u:x)");
    // Links with different targets stay separate.
    expect(
      md([
        inlinePara([
          link("https://a.example", [run("A")]),
          link("https://b.example", [run("B")]),
        ]),
      ]),
    ).toBe("[A](https://a.example)[B](https://b.example)");
  });

  test("joins adjacent equally formatted runs and split links in a table cell", () => {
    expect(
      md([
        cellTable([
          run("Period", { italic: true }),
          run(" schedule", { italic: true }),
        ]),
      ]),
    ).toContain("<td><em>Period schedule</em></td>");
    expect(
      md([
        cellTable([run("Bold", { bold: true }), run(" text", { bold: true })]),
      ]),
    ).toContain("<td><strong>Bold text</strong></td>");
    expect(
      md([
        cellTable([
          run("Both", { bold: true, italic: true }),
          run(" marks", { bold: true, italic: true }),
        ]),
      ]),
    ).toContain("<td><em><strong>Both marks</strong></em></td>");
    expect(
      md([
        cellTable([
          run("Old", { strike: true }),
          run(" words", { strike: true }),
        ]),
      ]),
    ).toContain("<td><s>Old words</s></td>");
    expect(
      md([
        cellTable([
          link("https://example.org", [run("Exam")]),
          link("https://example.org", [run("ple")]),
        ]),
      ]),
    ).toContain('<td><a href="https://example.org">Example</a></td>');
  });

  test("does not join across a tracked change, comment mark, or field", () => {
    // Tracked change boundary in a table cell.
    expect(
      md([
        cellTable([
          run("A", { italic: true }),
          {
            type: "insertion",
            info: { id: 1, author: "A" },
            content: [run("B", { italic: true })],
          },
          run("C", { italic: true }),
        ]),
      ]),
    ).toContain("<td><em>A</em><ins><em>B</em></ins><em>C</em></td>");

    // Comment marker boundary in a table cell.
    expect(
      md([
        cellTable([
          run("A", { italic: true }),
          { type: "commentRangeStart", id: 1 },
          run("B", { italic: true }),
          { type: "commentRangeEnd", id: 1 },
        ]),
      ]),
    ).toContain("<td><em>A</em><em>B</em></td>");

    // Field boundary in a table cell.
    expect(
      md([
        cellTable([
          run("A", { italic: true }),
          {
            type: "simpleField",
            instruction: "PAGE",
            fieldType: "PAGE",
            content: [run("1", { italic: true })],
          },
          run("B", { italic: true }),
        ]),
      ]),
    ).toContain("<td><em>A</em><em>1</em><em>B</em></td>");
  });
});
