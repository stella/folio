import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { BlockContent, Document, Run, TableCell } from "../types/document";
import { toMarkdown } from "./index";

const text = (value: string): Run => ({
  type: "run",
  content: [{ type: "text", text: value }],
});
const edge = fc
  .array(fc.constantFrom("a", "é", "😀", " ", ".", ")", "*", "_", "~"), {
    maxLength: 8,
  })
  .map((chars) => chars.join(""));

const cell = (
  content: TableCell["content"],
  formatting?: TableCell["formatting"],
): TableCell => ({
  type: "tableCell",
  ...(formatting === undefined ? {} : { formatting }),
  content,
});

/**
 * Where the exporter writes a paragraph: a line of Markdown, a pipe table, or
 * the HTML table a merged cell falls back to.
 */
const PLACES: Record<
  "paragraph" | "pipe table" | "HTML table",
  (content: TableCell["content"]) => BlockContent[]
> = {
  paragraph: (content) => content,
  "pipe table": (content) => [
    { type: "table", rows: [{ type: "tableRow", cells: [cell(content)] }] },
  ],
  "HTML table": (content) => [
    {
      type: "table",
      rows: [
        { type: "tableRow", cells: [cell(content, { gridSpan: 2 })] },
        { type: "tableRow", cells: [cell([]), cell([])] },
      ],
    },
  ],
};

// The emphasis generator previously emitted text only and stripped notes.
// Note-reference syntax must remain indivisible at every emphasis boundary.
test(
  "every emitted note reference survives all emphasis combinations and neighboring text",
  async () => {
    const law = (counts: { cases: number }) =>
      fc.property(
        fc.record({ before: edge, after: edge }),
        ({ before, after }) => {
          for (const [kind, place] of (
            ["footnote", "endnote"] as const
          ).flatMap((noteKind) =>
            Object.values(PLACES).map((placed) => [noteKind, placed] as const),
          )) {
            for (let mask = 0; mask < 8; mask++) {
              const marker = kind === "footnote" ? "[^1]" : "[^e1]";
              const document: Document = {
                package: {
                  document: {
                    content: place([
                      {
                        type: "paragraph",
                        content: [
                          text(`Start ${before}`),
                          {
                            type: "run",
                            formatting: {
                              bold: Boolean(mask & 1),
                              italic: Boolean(mask & 2),
                              strike: Boolean(mask & 4),
                            },
                            content: [
                              {
                                type:
                                  kind === "footnote"
                                    ? "footnoteRef"
                                    : "endnoteRef",
                                id: 17,
                              },
                            ],
                          },
                          text(`${after} end`),
                        ],
                      },
                    ]),
                  },
                  ...(kind === "footnote"
                    ? {
                        footnotes: [
                          {
                            type: "footnote",
                            id: 17,
                            content: [
                              {
                                type: "paragraph",
                                content: [text("Note text.")],
                              },
                            ],
                          },
                        ],
                      }
                    : {
                        endnotes: [
                          {
                            type: "endnote",
                            id: 17,
                            content: [
                              {
                                type: "paragraph",
                                content: [text("Note text.")],
                              },
                            ],
                          },
                        ],
                      }),
                },
              };
              const markdown = toMarkdown(document, {
                annotations: "strip",
                trackedChanges: "clean",
                comments: "strip",
                footnotes: "keep",
              });
              const boundary = markdown.lastIndexOf("\n\n");
              const body = markdown.slice(0, boundary);
              expect(body.match(/(?<!\\)\[\^e?\d+\]/gu)).toEqual([marker]);
              expect(markdown.slice(boundary + 2)).toBe(
                `${marker}: Note text.`,
              );
              counts.cases++;
            }
          }
        },
      );
    await assertProperty(law({ cases: 0 }), {
      numRuns: 50,
      id: "every emitted note reference survives all emphasis combinations and neighboring text",
    });
    // A fixed sample runs the check; one case is enough.
    const RUNS = 1;
    const counts = { cases: 0 };
    await checkCoverageSample(law(counts), RUNS);
    expect(counts.cases).toBeGreaterThan(0);
  },
  propertyTestTimeout(31_000),
);
