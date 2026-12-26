import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { BlockContent, Paragraph, Table } from "../types/content";
import type { Comment, Document, Footnote } from "../types/document";
import {
  createFindDocumentCache,
  findInDocument,
  type FindOptions,
} from "./findReplace";

setDefaultTimeout(propertyTestTimeout(30_000));

const makeParagraph = (text: string): Paragraph => ({
  type: "paragraph",
  content: [
    {
      type: "run",
      content: [{ type: "text", text }],
    },
  ],
});

const makeShapeParagraph = (text: string, shapeText: string): Paragraph => ({
  type: "paragraph",
  content: [
    {
      type: "run",
      content: [
        { type: "text", text },
        {
          type: "shape",
          shape: {
            type: "shape",
            shapeType: "textBox",
            size: { width: 914400, height: 914400 },
            textBody: {
              content: [makeParagraph(shapeText)],
            },
          },
        },
      ],
    },
  ],
});

const makeTable = (cells: readonly string[]): Table => ({
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: cells.map((text) => ({
        type: "tableCell",
        content: [makeParagraph(text)],
      })),
    },
  ],
});

const makeDocument = ({
  body,
  footnotes = [],
  comments = [],
}: {
  body: BlockContent[];
  footnotes?: Footnote[];
  comments?: Comment[];
}): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: body,
      ...(comments.length > 0 ? { comments } : {}),
    },
    ...(footnotes.length > 0 ? { footnotes } : {}),
  },
});

const trackParagraphReads = (
  paragraph: Paragraph,
  onRead: (paragraph: Paragraph) => void,
): Paragraph => {
  const originalContent = paragraph.content;
  const tracked: Paragraph = { type: "paragraph", content: originalContent };
  Object.defineProperty(tracked, "content", {
    enumerable: true,
    configurable: true,
    get: () => {
      onRead(tracked);
      return originalContent;
    },
  });
  return tracked;
};

describe("incremental findInDocument cache", () => {
  test("scans only the edited paragraph when typing while Find is open", () => {
    const touchedParagraphs = new Set<Paragraph>();
    const recordRead = (paragraph: Paragraph) => {
      touchedParagraphs.add(paragraph);
    };

    const body: BlockContent[] = [];
    for (let i = 0; i < 200; i++) {
      body.push(
        trackParagraphReads(
          makeParagraph(
            `Clause ${i}: Seller shall deliver all goods on schedule.`,
          ),
          recordRead,
        ),
      );
    }
    for (let t = 0; t < 10; t++) {
      body.push({
        type: "table",
        rows: [
          {
            type: "tableRow",
            cells: [
              {
                type: "tableCell",
                content: [
                  trackParagraphReads(
                    makeParagraph(`Table ${t} shall apply.`),
                    recordRead,
                  ),
                ],
              },
            ],
          },
        ],
      });
    }
    const footnotes: Footnote[] = [];
    for (let f = 1; f <= 20; f++) {
      footnotes.push({
        type: "footnote",
        id: f,
        noteType: "normal",
        content: [
          trackParagraphReads(
            makeParagraph(`Footnote ${f} shall govern.`),
            recordRead,
          ),
        ],
      });
    }
    const comments: Comment[] = [];
    for (let c = 1; c <= 20; c++) {
      comments.push({
        id: c,
        author: "Reviewer",
        content: [
          trackParagraphReads(
            makeParagraph(`Comment ${c} shall be reviewed.`),
            recordRead,
          ),
        ],
      });
    }

    const doc = makeDocument({ body, footnotes, comments });
    const options: FindOptions = {
      matchCase: false,
      matchWholeWord: false,
      includeComments: true,
    };
    const cache = createFindDocumentCache();

    // Cold search scans every paragraph across body, tables, footnotes, comments.
    const initial = findInDocument(doc, "shall", options, { cache });
    expect(initial.length).toBe(250);
    expect(touchedParagraphs.size).toBe(250);

    // Edit one body paragraph: only that paragraph is scanned.
    touchedParagraphs.clear();
    const nextBody = [...body];
    const editedParagraph = trackParagraphReads(
      makeParagraph("Clause 42: Seller shall deliver and shall insure."),
      recordRead,
    );
    nextBody[42] = editedParagraph;
    const editedDoc = makeDocument({ body: nextBody, footnotes, comments });
    const incremental = findInDocument(editedDoc, "shall", options, { cache });
    expect(touchedParagraphs.size).toBe(1);
    expect(touchedParagraphs.has(editedParagraph)).toBe(true);

    const fresh = findInDocument(editedDoc, "shall", options);
    expect(incremental).toEqual(fresh);
  });

  test("matches fresh findInDocument in order and count across random edits", async () => {
    const words = ["alpha", "Beta", "shall", "clause", "term", "alpha-beta"];
    const textArb = fc
      .array(fc.constantFrom(...words), { minLength: 0, maxLength: 6 })
      .map((parts) => parts.join(" "));

    const blockArb: fc.Arbitrary<BlockContent> = fc.oneof(
      textArb.map((t) => makeParagraph(t)),
      fc
        .tuple(textArb, textArb)
        .map(([bodyText, shapeText]) =>
          makeShapeParagraph(bodyText, shapeText),
        ),
      fc
        .array(textArb, { minLength: 1, maxLength: 3 })
        .map((cells) => makeTable(cells)),
    );

    const optionsArb: fc.Arbitrary<FindOptions> = fc.record({
      matchCase: fc.boolean(),
      matchWholeWord: fc.boolean(),
      useRegex: fc.constant(false),
      displayMode: fc.constantFrom("all-markup", "no-markup", "original"),
      includeComments: fc.boolean(),
    });

    type EditOp =
      | { kind: "replace-body"; index: number; block: BlockContent }
      | { kind: "insert-body"; index: number; block: BlockContent }
      | { kind: "delete-body"; index: number }
      | { kind: "split-body"; index: number; first: string; second: string }
      | { kind: "edit-footnote"; index: number; text: string }
      | { kind: "edit-comment"; index: number; text: string }
      | { kind: "change-query"; query: string; options: FindOptions };

    const editArb: fc.Arbitrary<EditOp> = fc.oneof(
      fc.record({
        kind: fc.constant("replace-body" as const),
        index: fc.nat(20),
        block: blockArb,
      }),
      fc.record({
        kind: fc.constant("insert-body" as const),
        index: fc.nat(20),
        block: blockArb,
      }),
      fc.record({
        kind: fc.constant("delete-body" as const),
        index: fc.nat(20),
      }),
      fc.record({
        kind: fc.constant("split-body" as const),
        index: fc.nat(20),
        first: textArb,
        second: textArb,
      }),
      fc.record({
        kind: fc.constant("edit-footnote" as const),
        index: fc.nat(5),
        text: textArb,
      }),
      fc.record({
        kind: fc.constant("edit-comment" as const),
        index: fc.nat(5),
        text: textArb,
      }),
      fc.record({
        kind: fc.constant("change-query" as const),
        query: fc.constantFrom("alpha", "beta", "shall", "clause", ""),
        options: optionsArb,
      }),
    );

    await assertProperty(
      fc.property(
        fc.array(blockArb, { minLength: 1, maxLength: 12 }),
        fc.array(textArb, { minLength: 0, maxLength: 4 }),
        fc.array(textArb, { minLength: 0, maxLength: 4 }),
        fc.constantFrom("alpha", "beta", "shall", "clause"),
        optionsArb,
        fc.array(editArb, { minLength: 1, maxLength: 8 }),
        (
          initialBody,
          initialFnTexts,
          initialCommentTexts,
          initialQuery,
          initialOptions,
          edits,
        ) => {
          let body = [...initialBody];
          let footnotes: Footnote[] = initialFnTexts.map((text, idx) => ({
            type: "footnote",
            id: idx + 1,
            noteType: "normal",
            content: [makeParagraph(text)],
          }));
          let comments: Comment[] = initialCommentTexts.map((text, idx) => ({
            id: idx + 1,
            author: "Tester",
            content: [makeParagraph(text)],
          }));
          let query: string = initialQuery;
          let options = initialOptions;
          const cache = createFindDocumentCache();

          const check = () => {
            const doc = makeDocument({ body, footnotes, comments });
            const cached = findInDocument(doc, query, options, { cache });
            const fresh = findInDocument(doc, query, options);
            expect(cached).toEqual(fresh);
          };

          check();
          for (const edit of edits) {
            switch (edit.kind) {
              case "replace-body":
                if (body.length > 0) {
                  body = body.with(edit.index % body.length, edit.block);
                }
                break;
              case "insert-body": {
                const pos = edit.index % (body.length + 1);
                body = body.toSpliced(pos, 0, edit.block);
                break;
              }
              case "delete-body":
                if (body.length > 0) {
                  const pos = edit.index % body.length;
                  body = body.toSpliced(pos, 1);
                }
                break;
              case "split-body":
                if (body.length > 0) {
                  const pos = edit.index % body.length;
                  body = body.toSpliced(
                    pos,
                    1,
                    makeParagraph(edit.first),
                    makeParagraph(edit.second),
                  );
                }
                break;
              case "edit-footnote":
                if (footnotes.length > 0) {
                  const pos = edit.index % footnotes.length;
                  const prev = footnotes[pos];
                  if (prev) {
                    footnotes = footnotes.with(pos, {
                      ...prev,
                      content: [makeParagraph(edit.text)],
                    });
                  }
                }
                break;
              case "edit-comment":
                if (comments.length > 0) {
                  const pos = edit.index % comments.length;
                  const prev = comments[pos];
                  if (prev) {
                    comments = comments.with(pos, {
                      ...prev,
                      content: [makeParagraph(edit.text)],
                    });
                  }
                }
                break;
              case "change-query":
                query = edit.query;
                options = edit.options;
                break;
              default: {
                const exhaustive: never = edit;
                return exhaustive;
              }
            }
            check();
          }
        },
      ),
      { id: "incremental-find-matches-fresh", numRuns: 75 },
    );
  });
});
