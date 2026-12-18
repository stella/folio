import { describe, expect, test } from "bun:test";

import { RESERVED_NOTE_REFERENCE_IDS } from "../model/content";
import type {
  BlockContent,
  Comment,
  Document,
  Paragraph,
  ParagraphContent,
  Run,
} from "../model/document";
import { paragraphNumberingReference } from "../model/paragraphNumbering";
import { assertValidDocumentModel, validateDocumentModel } from "./docx";

const textRun = (text = "Text"): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const paragraph = (content: ParagraphContent[] = [textRun()]): Paragraph => ({
  type: "paragraph",
  content,
});

type CreateDocumentOptions = {
  content?: BlockContent[];
  comments?: Comment[];
  endnotes?: Document["package"]["endnotes"];
  footnotes?: Document["package"]["footnotes"];
  headers?: Document["package"]["headers"];
  numbering?: Document["package"]["numbering"];
};

const createDocument = ({
  content = [paragraph()],
  comments,
  endnotes,
  footnotes,
  headers,
  numbering,
}: CreateDocumentOptions = {}): Document => ({
  package: {
    document: {
      content,
      ...(comments !== undefined ? { comments } : {}),
    },
    ...(endnotes !== undefined ? { endnotes } : {}),
    ...(footnotes !== undefined ? { footnotes } : {}),
    ...(headers !== undefined ? { headers } : {}),
    ...(numbering !== undefined ? { numbering } : {}),
  },
});

describe("canonical DOCX document model validation", () => {
  test("accepts a document with balanced comments and numbering", () => {
    const doc = createDocument({
      content: [
        paragraph([
          { type: "commentRangeStart", id: 1 },
          textRun("Reviewed clause"),
          { type: "commentRangeEnd", id: 1 },
          { type: "commentReference", id: 1 },
        ]),
        {
          type: "paragraph",
          formatting: {
            numPr: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
          },
          content: [textRun("Numbered clause")],
        },
      ],
      comments: [
        {
          id: 1,
          author: "Reviewer",
          content: [paragraph([textRun("Looks good")])],
        },
      ],
      numbering: {
        abstractNums: [
          {
            abstractNumId: 3,
            levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "%1." }],
          },
        ],
        nums: [{ numId: 7, abstractNumId: 3 }],
      },
    });

    const result = validateDocumentModel(doc);
    expect(result.valid).toBe(true);
    expect(result.issues).toEqual([]);
    expect(() => assertValidDocumentModel(doc)).not.toThrow();
  });

  test("accepts an explicitly empty comment author", () => {
    const result = validateDocumentModel(
      createDocument({
        comments: [{ id: 1, author: "", content: [paragraph()] }],
      }),
    );

    expect(result.valid).toBe(true);
    expect(result.issues).toEqual([]);
  });

  test.each([
    { font: "Wingdings", char: "041" },
    { font: "Wingdings", char: "F0410" },
  ])("rejects a malformed symbol character: $char", ({ font, char }) => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          paragraph([
            {
              type: "run",
              content: [{ type: "symbol", font, char }],
            },
          ]),
        ],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues).toEqual([
      {
        path: "package.document.content[0].content[0].content[0].char",
        message: "Symbol character must be exactly four hexadecimal digits.",
        severity: "error",
      },
    ]);
  });

  // `CT_Sym` declares `w:font` optional and the parser records an absent
  // attribute as an empty string, so a blank font is absence, not an error.
  test.each([{ font: "" }, { font: "   " }])(
    "accepts a symbol that names no font: $font",
    ({ font }) => {
      const result = validateDocumentModel(
        createDocument({
          content: [
            paragraph([
              {
                type: "run",
                content: [{ type: "symbol", font, char: "F041" }],
              },
            ]),
          ],
        }),
      );

      expect(result.valid).toBe(true);
      expect(result.issues).toEqual([]);
    },
  );

  test("accepts a mixed-case four-digit symbol character", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          paragraph([
            {
              type: "run",
              content: [{ type: "symbol", font: "Wingdings", char: "aF4B" }],
            },
          ]),
        ],
      }),
    );

    expect(result.valid).toBe(true);
    expect(result.issues).toEqual([]);
  });

  test("rejects a whitespace-only comment author", () => {
    const result = validateDocumentModel(
      createDocument({
        comments: [{ id: 1, author: "   ", content: [paragraph()] }],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues).toContainEqual({
      path: "package.document.comments[0].author",
      message: "Comment author cannot be whitespace-only.",
      severity: "error",
    });
  });

  test("rejects comment anchors without a matching comment", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [paragraph([{ type: "commentReference", id: 42 }])],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues.map((issue) => issue.message)).toContain(
      "Comment 42 is referenced but not present in comments.xml.",
    );
  });

  test("rejects unbalanced comment ranges", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [paragraph([{ type: "commentRangeStart", id: 5 }, textRun()])],
        comments: [{ id: 5, author: "Reviewer", content: [paragraph()] }],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues.map((issue) => issue.message)).toContain(
      "Unbalanced comment range 5: commentRangeStart=1, commentRangeEnd=0.",
    );
  });

  describe("a comment range that closes between table rows or cells", () => {
    const tableClosing = (
      level: "table" | "row",
      ...endXml: string[]
    ): BlockContent => {
      const preserved = {
        children: endXml.map((xml) => ({ index: 1, xml })),
      };
      return {
        type: "table",
        rows: [
          {
            type: "tableRow",
            cells: [
              {
                type: "tableCell",
                content: [
                  paragraph([{ type: "commentRangeStart", id: 5 }, textRun()]),
                ],
              },
            ],
            ...(level === "row" && { preserved }),
          },
        ],
        ...(level === "table" && { preserved }),
      } as BlockContent;
    };
    const comments = [{ id: 5, author: "Reviewer", content: [paragraph()] }];
    const namespace =
      "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const end = `<x:commentRangeEnd xmlns:x="${namespace}" x:id="5"/>`;

    for (const level of ["table", "row"] as const) {
      test(`pairs a cell's start with the ${level}'s end`, () => {
        const result = validateDocumentModel(
          createDocument({
            content: [tableClosing(level, end), paragraph()],
            comments,
          }),
        );
        expect(result.issues).toEqual([]);
      });
    }

    test("recognizes Strict range ends by namespace", () => {
      const result = validateDocumentModel(
        createDocument({
          content: [
            tableClosing(
              "table",
              '<x:commentRangeEnd xmlns:x="http://purl.oclc.org/ooxml/wordprocessingml/main" x:id="5"/>',
            ),
          ],
          comments,
        }),
      );
      expect(result.issues).toEqual([]);
    });

    test("does not pair a foreign element with the same local name", () => {
      const result = validateDocumentModel(
        createDocument({
          content: [
            tableClosing(
              "table",
              '<x:commentRangeEnd xmlns:x="urn:test" x:id="5"/>',
            ),
          ],
          comments,
        }),
      );
      expect(result.issues.map((issue) => issue.message)).toContain(
        "Unbalanced comment range 5: commentRangeStart=1, commentRangeEnd=0.",
      );
    });

    test("counts no positioned marker that completes no range", () => {
      const result = validateDocumentModel(
        createDocument({
          content: [
            tableClosing(
              "table",
              end,
              `<x:commentRangeStart xmlns:x="${namespace}" x:id="9"/>`,
            ),
            paragraph([{ type: "commentRangeEnd", id: 5 }, textRun()]),
          ],
          comments,
        }),
      );
      expect(result.issues.map((issue) => issue.message)).toEqual([
        "Unbalanced comment range 5: commentRangeStart=1, commentRangeEnd=2.",
      ]);
    });
  });

  test("warns but accepts unbalanced bookmarks from real-world DOCX files", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          paragraph([
            { type: "bookmarkStart", id: 1, name: "orphaned" },
            textRun(),
          ]),
        ],
      }),
    );

    expect(result.valid).toBe(true);
    expect(result.issues).toContainEqual({
      path: "package.document",
      message: "Unbalanced bookmark 1: bookmarkStart=1, bookmarkEnd=0.",
      severity: "warning",
    });
  });

  test("pairs a move range that starts between blocks and ends inside a paragraph", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          {
            type: "moveFromRangeStart",
            id: 4,
            name: "move4",
            author: "Reviewer",
          },
          paragraph([textRun(), { type: "moveFromRangeEnd", id: 4 }]),
        ],
      }),
    );

    expect(result.valid).toBe(true);
    expect(result.issues).toEqual([]);
  });

  test("rejects a move range start between blocks that nothing ends", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          {
            type: "moveToRangeStart",
            id: 6,
            name: "move6",
            author: "Reviewer",
          },
          paragraph(),
        ],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues.map((issue) => issue.message)).toContain(
      "Unbalanced move-to range 6: moveToRangeStart=1, moveToRangeEnd=0.",
    );
  });

  test("counts bookmark boundaries inside tracked run changes", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          paragraph([
            {
              type: "insertion",
              info: { id: 7, author: "Reviewer" },
              content: [
                { type: "bookmarkStart", id: 9, name: "inserted" },
                textRun("Inserted term"),
                { type: "bookmarkEnd", id: 9 },
              ],
            },
          ]),
        ],
      }),
    );

    expect(result).toEqual({ valid: true, issues: [] });
  });

  test("rejects invalid table shape", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          {
            type: "table",
            rows: [
              {
                type: "tableRow",
                cells: [{ type: "tableCell", content: [] }],
              },
            ],
          },
        ],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues.map((issue) => issue.message)).toContain(
      "Table cell must contain block content.",
    );
  });

  test("validates tables nested inside shape text", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          paragraph([
            {
              type: "run",
              content: [
                {
                  type: "shape",
                  shape: {
                    type: "shape",
                    shapeType: "textBox",
                    size: { width: 914_400, height: 457_200 },
                    textBody: {
                      content: [
                        {
                          type: "table",
                          rows: [
                            {
                              type: "tableRow",
                              cells: [{ type: "tableCell", content: [] }],
                            },
                          ],
                        },
                      ],
                    },
                  },
                },
              ],
            },
          ]),
        ],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues).toContainEqual({
      path: "package.document.content[0].content[0].content[0].shape.textBody.content[0].rows[0].cells[0].content",
      message: "Table cell must contain block content.",
      severity: "error",
    });
  });

  test("rejects missing numbering definitions", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          {
            type: "paragraph",
            formatting: {
              numPr: paragraphNumberingReference({ numId: 9, ilvl: 0 }),
            },
            content: [textRun()],
          },
        ],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues.map((issue) => issue.message)).toContain(
      "Numbering definition 9 is missing.",
    );
  });

  test("warns but accepts numbering levels beyond Word's standard range", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          {
            type: "paragraph",
            formatting: { numPr: { kind: "levelOnly", ilvl: 9 } },
            content: [textRun()],
          },
        ],
      }),
    );

    expect(result.valid).toBe(true);
    expect(result.issues).toContainEqual({
      path: "package.document.content[0].formatting.numPr.ilvl",
      message: "List level is outside Word's standard 0-8 range.",
      severity: "warning",
    });
  });

  test("rejects negative numbering levels", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          {
            type: "paragraph",
            formatting: { numPr: { kind: "levelOnly", ilvl: -1 } },
            content: [textRun()],
          },
        ],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues).toContainEqual({
      path: "package.document.content[0].formatting.numPr.ilvl",
      message: "List level must be zero or greater.",
      severity: "error",
    });
  });

  test("rejects missing footnote packages", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          paragraph([
            { type: "run", content: [{ type: "footnoteRef", id: 12 }] },
          ]),
        ],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues.map((issue) => issue.message)).toContain(
      "Footnote 12 is referenced but not present in the package.",
    );
  });

  test.each(
    (["footnote", "endnote"] as const).flatMap((kind) =>
      RESERVED_NOTE_REFERENCE_IDS.map((id) => [kind, id] as const),
    ),
  )("rejects a body %s reference to reserved separator id %i", (kind, id) => {
    const referenceType = kind === "footnote" ? "footnoteRef" : "endnoteRef";
    const result = validateDocumentModel(
      createDocument({
        content: [
          paragraph([{ type: "run", content: [{ type: referenceType, id }] }]),
        ],
        ...(kind === "footnote"
          ? { footnotes: [{ type: "footnote", id, content: [paragraph()] }] }
          : { endnotes: [{ type: "endnote", id, content: [paragraph()] }] }),
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues).toContainEqual({
      path: "package.document.content[0].content[0].content[0]",
      message: `${kind === "footnote" ? "Footnote" : "Endnote"} id ${id} is reserved for a note-part separator and cannot be referenced.`,
      severity: "error",
    });
  });

  test("accepts opaque drawing XML placeholders without image relationships", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          paragraph([
            {
              type: "run",
              content: [
                {
                  type: "drawing",
                  rawXml: "<mc:AlternateContent />",
                  image: {
                    type: "image",
                    src: "",
                    size: { width: 9525, height: 9525 },
                    wrap: { type: "inline" },
                  },
                },
              ],
            },
          ]),
        ],
      }),
    );

    expect(result.valid).toBe(true);
    expect(result.issues).toEqual([]);
  });

  test("warns but accepts zero-size drawings from real-world DOCX files", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          paragraph([
            {
              type: "run",
              content: [
                {
                  type: "drawing",
                  image: {
                    type: "image",
                    src: "data:image/png;base64,",
                    size: { width: 9525, height: 0 },
                    wrap: { type: "inline" },
                  },
                },
              ],
            },
          ]),
        ],
      }),
    );

    expect(result.valid).toBe(true);
    expect(result.issues).toContainEqual({
      path: "package.document.content[0].content[0].content[0].image.size.height",
      message: "Size is zero; the drawing may be invisible.",
      severity: "warning",
    });
  });

  test("rejects section header references without a matching header part", () => {
    const result = validateDocumentModel(
      createDocument({
        content: [
          {
            type: "paragraph",
            content: [textRun()],
            sectionProperties: {
              headerReferences: [{ type: "default", rId: "rIdHeader1" }],
            },
          },
        ],
      }),
    );

    expect(result.valid).toBe(false);
    expect(result.issues.map((issue) => issue.message)).toContain(
      "Section references missing header rIdHeader1.",
    );
  });
});
