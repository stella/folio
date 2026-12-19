import { describe, expect, test } from "bun:test";

import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type {
  BlockContent,
  Comment,
  DocumentBody,
  HeaderFooter,
} from "../types/document";
import { visitCommentMarkers } from "./commentAnchorIndex";
import { normalizeCommentReferences } from "./commentReferenceNormalization";

describe("comment reference normalization", () => {
  for (const level of ["table", "row"] as const) {
    test(`keeps a ${level} comment end after its last remaining child`, () => {
      const preserved = {
        children: [{ index: 2, xml: '<w:commentRangeEnd w:id="5"/>' }],
      };
      const documentBody: DocumentBody = {
        content: [
          {
            type: "table",
            rows: [
              {
                type: "tableRow",
                cells: [
                  {
                    type: "tableCell",
                    content: [
                      {
                        type: "paragraph",
                        content: [
                          { type: "commentRangeStart", id: 5 },
                          {
                            type: "run",
                            content: [{ type: "text", text: "Covered" }],
                          },
                          { type: "commentReference", id: 5 },
                        ],
                      },
                    ],
                  },
                ],
                ...(level === "row" && { preserved }),
              },
            ],
            ...(level === "table" && { preserved }),
          },
          {
            type: "paragraph",
            content: [
              { type: "run", content: [{ type: "text", text: "Outside" }] },
            ],
          },
        ],
      };
      const comments: Comment[] = [{ id: 5, author: "Reviewer", content: [] }];
      expect(
        normalizeCommentReferences({ documentBody, comments })
          .reanchoredUnbalancedRanges,
      ).toBe(0);
      const markers: string[] = [];
      visitCommentMarkers(documentBody.content, ({ item }) =>
        markers.push(item.type),
      );
      expect(markers).toEqual([
        "commentRangeStart",
        "commentReference",
        "commentRangeEnd",
      ]);

      const covered: string[] = [];
      toProseDoc({
        package: { document: { ...documentBody, comments } },
      }).descendants((node) => {
        if (
          node.isText &&
          node.marks.some(({ type }) => type.name === "comment")
        )
          covered.push(node.textContent);
      });
      expect(covered).toEqual(["Covered"]);
    });
  }

  test("removes markers whose comments.xml entries are missing", () => {
    const documentBody: DocumentBody = {
      content: [
        {
          type: "paragraph",
          content: [
            { type: "commentRangeStart", id: 0 },
            {
              type: "run",
              content: [{ type: "text", text: "Visible" }],
            },
            { type: "commentRangeEnd", id: 0 },
            { type: "commentReference", id: 1 },
          ],
        },
      ],
    };
    const comments: Comment[] = [
      {
        id: 1,
        author: "Reviewer",
        content: [
          {
            type: "paragraph",
            content: [
              { type: "commentReference", id: 404 },
              {
                type: "run",
                content: [{ type: "text", text: "Comment body" }],
              },
            ],
          },
        ],
      },
    ];
    const headers = new Map<string, HeaderFooter>([
      [
        "rIdHeader",
        {
          type: "header",
          hdrFtrType: "default",
          content: [
            {
              type: "paragraph",
              content: [{ type: "commentReference", id: 404 }],
            },
          ],
        },
      ],
    ]);

    const result = normalizeCommentReferences({
      documentBody,
      comments,
      headers,
    });

    expect(result).toEqual({
      removedDanglingReferences: 4,
      reanchoredUnbalancedRanges: 0,
      droppedUnpairedBoundaries: 0,
      droppedDuplicateReferences: 0,
      completedReferences: 0,
      droppedRanges: [],
    });
    const paragraph = documentBody.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    expect(paragraph.content.map((content) => content.type)).toEqual([
      "run",
      "commentReference",
    ]);
    expect(
      comments[0]?.content[0]?.content.map((content) => content.type),
    ).toEqual(["run"]);
    const headerBlock = headers.get("rIdHeader")?.content.at(0);
    expect(headerBlock?.type).toBe("paragraph");
    expect(
      headerBlock?.type === "paragraph"
        ? headerBlock.content.map((content) => content.type)
        : undefined,
    ).toEqual([]);
  });

  test("re-anchors unbalanced valid ranges as point comments", () => {
    const documentBody: DocumentBody = {
      comments: [
        {
          id: 0,
          author: "Reviewer",
          content: [{ type: "paragraph", content: [] }],
        },
      ],
      content: [
        {
          type: "paragraph",
          content: [
            { type: "commentRangeStart", id: 0 },
            {
              type: "run",
              content: [{ type: "text", text: "Text" }],
            },
          ],
        },
      ],
    };

    const result = normalizeCommentReferences({
      documentBody,
      comments: documentBody.comments ?? [],
    });

    expect(result).toEqual({
      removedDanglingReferences: 0,
      reanchoredUnbalancedRanges: 1,
      droppedUnpairedBoundaries: 0,
      droppedDuplicateReferences: 0,
      completedReferences: 0,
      droppedRanges: [],
    });
    const paragraph = documentBody.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    expect(paragraph.content.at(0)).toEqual({
      type: "commentReference",
      id: 0,
    });
  });

  test("re-anchors out-of-order valid range markers as one point comment", () => {
    const documentBody: DocumentBody = {
      comments: [
        {
          id: 0,
          author: "Reviewer",
          content: [{ type: "paragraph", content: [] }],
        },
      ],
      content: [
        {
          type: "paragraph",
          content: [
            { type: "commentRangeEnd", id: 0 },
            {
              type: "run",
              content: [{ type: "text", text: "Text" }],
            },
            { type: "commentRangeStart", id: 0 },
          ],
        },
      ],
    };

    const result = normalizeCommentReferences({
      documentBody,
      comments: documentBody.comments ?? [],
    });

    expect(result).toEqual({
      removedDanglingReferences: 0,
      reanchoredUnbalancedRanges: 1,
      droppedUnpairedBoundaries: 1,
      droppedDuplicateReferences: 0,
      completedReferences: 0,
      droppedRanges: [],
    });
    const paragraph = documentBody.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    expect(paragraph.content.map((content) => content.type)).toEqual([
      "commentReference",
      "run",
    ]);
  });

  test("reports at most a bounded sample of a dropped range's text", () => {
    const comments: Comment[] = [{ id: 3, author: "Reviewer", content: [] }];
    const long = "word ".repeat(200);
    const documentBody: DocumentBody = {
      comments,
      content: [
        {
          type: "paragraph",
          content: [
            { type: "commentRangeStart", id: 3 },
            { type: "run", content: [{ type: "text", text: "Kept" }] },
            { type: "commentRangeEnd", id: 3 },
            { type: "commentReference", id: 3 },
            { type: "commentRangeStart", id: 3 },
            { type: "run", content: [{ type: "text", text: "" }] },
            { type: "run", content: [{ type: "text", text: long }] },
            { type: "commentRangeEnd", id: 3 },
          ],
        },
      ],
    };

    const { droppedRanges } = normalizeCommentReferences({
      documentBody,
      comments,
    });

    expect(droppedRanges).toEqual([{ id: 3, text: long.trim().slice(0, 200) }]);
  });

  test("drops a lone boundary of a comment its reference anchors", () => {
    const comments: Comment[] = [{ id: 7, author: "Reviewer", content: [] }];
    const documentBody: DocumentBody = {
      comments,
      content: [
        { type: "commentRangeStart", id: 7 },
        {
          type: "paragraph",
          content: [
            { type: "run", content: [{ type: "text", text: "Text" }] },
            { type: "commentRangeEnd", id: 7 },
            { type: "commentRangeEnd", id: 7 },
            { type: "commentReference", id: 7 },
          ],
        },
        { type: "commentRangeEnd", id: 7 },
      ],
    };

    const result = normalizeCommentReferences({ documentBody, comments });

    expect(result).toEqual({
      removedDanglingReferences: 0,
      reanchoredUnbalancedRanges: 0,
      droppedUnpairedBoundaries: 2,
      droppedDuplicateReferences: 0,
      completedReferences: 0,
      droppedRanges: [],
    });
    expect(documentBody.content.map(({ type }) => type)).toEqual([
      "commentRangeStart",
      "paragraph",
    ]);
    const paragraph = documentBody.content.at(1);
    if (paragraph?.type !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.content.map((content) => content.type)).toEqual([
      "run",
      "commentRangeEnd",
      "commentReference",
    ]);
  });

  test("drops a lone boundary closing the body after a section-ending paragraph", () => {
    const comments: Comment[] = [{ id: 7, author: "Reviewer", content: [] }];
    const ending: BlockContent = {
      type: "paragraph",
      sectionProperties: { pageWidth: 11906 },
      content: [{ type: "commentReference", id: 7 }],
    };
    const lone: BlockContent = { type: "commentRangeEnd", id: 7 };
    const documentBody: DocumentBody = {
      comments,
      content: [ending, lone],
      finalSectionProperties: { pageWidth: 12240 },
      sections: [
        { properties: { pageWidth: 11906 }, content: [ending] },
        { properties: { pageWidth: 12240 }, content: [lone] },
      ],
    };

    const result = normalizeCommentReferences({ documentBody, comments });

    expect(result.droppedUnpairedBoundaries).toBe(1);
    expect(documentBody.content).toEqual([ending]);
    expect(documentBody.sections).toEqual([
      { properties: { pageWidth: 11906 }, content: [ending] },
    ]);
  });

  test("boundaries in different stories are no range", () => {
    const comments: Comment[] = [{ id: 7, author: "Reviewer", content: [] }];
    const documentBody: DocumentBody = {
      comments,
      content: [
        {
          type: "paragraph",
          content: [
            { type: "commentRangeStart", id: 7 },
            { type: "run", content: [{ type: "text", text: "Body" }] },
            { type: "commentReference", id: 7 },
          ],
        },
      ],
    };
    const headers = new Map<string, HeaderFooter>([
      [
        "rIdHeader",
        {
          type: "header",
          hdrFtrType: "default",
          content: [
            {
              type: "paragraph",
              content: [{ type: "commentRangeEnd", id: 7 }],
            },
          ],
        },
      ],
    ]);

    const result = normalizeCommentReferences({
      documentBody,
      comments,
      headers,
    });

    expect(result.droppedUnpairedBoundaries).toBe(2);
    expect(documentBody.content).toEqual([
      {
        type: "paragraph",
        content: [
          { type: "run", content: [{ type: "text", text: "Body" }] },
          { type: "commentReference", id: 7 },
        ],
      },
    ]);
    expect(headers.get("rIdHeader")?.content).toEqual([
      { type: "paragraph", content: [] },
    ]);
  });

  test("a lone start before overlapping ranges stays out of them", () => {
    const comments: Comment[] = [{ id: 7, author: "Reviewer", content: [] }];
    const run = (text: string) => ({
      type: "run" as const,
      content: [{ type: "text" as const, text }],
    });
    const start = { type: "commentRangeStart" as const, id: 7 };
    const end = { type: "commentRangeEnd" as const, id: 7 };
    const reference = { type: "commentReference" as const, id: 7 };
    const documentBody: DocumentBody = {
      comments,
      content: [
        { type: "paragraph", content: [start, run("a")] },
        { type: "paragraph", content: [start, run("b")] },
        { type: "paragraph", content: [start, run("c"), end, reference] },
        { type: "paragraph", content: [run("d"), end] },
      ],
    };

    const result = normalizeCommentReferences({ documentBody, comments });

    expect(result.droppedUnpairedBoundaries).toBe(1);
    expect(result.droppedRanges).toEqual([{ id: 7, text: "c\nd" }]);
    expect(documentBody.content).toEqual([
      { type: "paragraph", content: [run("a")] },
      { type: "paragraph", content: [start, run("b")] },
      { type: "paragraph", content: [run("c"), end, reference] },
      { type: "paragraph", content: [run("d")] },
    ]);
  });

  test("reporting dropped ranges reads only their own story's text", () => {
    const COUNT = 100_000;
    const comments: Comment[] = [{ id: 7, author: "Reviewer", content: [] }];
    const run = (text: string) => ({
      type: "run" as const,
      content: [{ type: "text" as const, text }],
    });
    const repeated = <Item extends object>(make: () => Item): Item[] =>
      Array.from({ length: COUNT }, make);
    const documentBody: DocumentBody = {
      comments,
      content: [
        {
          type: "paragraph",
          content: [
            ...repeated(() => ({ type: "commentRangeStart" as const, id: 7 })),
            {
              type: "run",
              content: [
                {
                  type: "shape",
                  shape: {
                    type: "shape",
                    shapeType: "rect",
                    size: { width: 914400, height: 914400 },
                    textBody: {
                      content: [
                        {
                          type: "paragraph",
                          content: repeated(() => run("boxed")),
                        },
                      ],
                    },
                  },
                },
              ],
            },
            run("body"),
            ...repeated(() => ({ type: "commentRangeEnd" as const, id: 7 })),
          ],
        },
      ],
    };

    const started = performance.now();
    const { droppedRanges } = normalizeCommentReferences({
      documentBody,
      comments,
    });

    expect(droppedRanges.length).toBe(COUNT - 1);
    expect(droppedRanges.every(({ text }) => text === "body")).toBe(true);
    // Work on the order of ranges times boxed runs takes far longer than this.
    expect(performance.now() - started).toBeLessThan(5000);
  }, 120_000);

  test("drops a later range between blocks and reports its runs' text as written", () => {
    const comments: Comment[] = [{ id: 7, author: "Reviewer", content: [] }];
    const run = (text: string) => ({
      type: "run" as const,
      content: [{ type: "text" as const, text }],
    });
    const documentBody: DocumentBody = {
      comments,
      content: [
        { type: "commentRangeStart", id: 7 },
        { type: "paragraph", content: [run("First")] },
        { type: "commentRangeEnd", id: 7 },
        { type: "commentRangeStart", id: 7 },
        { type: "paragraph", content: [run("  Total ")] },
        { type: "paragraph", content: [] },
        { type: "paragraph", content: [run(" ")] },
        { type: "paragraph", content: [] },
        { type: "commentRangeEnd", id: 7 },
        {
          type: "paragraph",
          content: [{ type: "commentReference", id: 7 }],
        },
      ],
    };

    const result = normalizeCommentReferences({ documentBody, comments });

    expect(result.droppedRanges).toEqual([{ id: 7, text: "  Total \n\n " }]);
    expect(documentBody.content.map(({ type }) => type)).toEqual([
      "commentRangeStart",
      "paragraph",
      "commentRangeEnd",
      "paragraph",
      "paragraph",
      "paragraph",
      "paragraph",
      "paragraph",
    ]);
  });
});
