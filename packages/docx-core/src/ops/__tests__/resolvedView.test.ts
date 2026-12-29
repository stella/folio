import { expect, test } from "bun:test";

import {
  type BlockContent,
  type Document,
  type Paragraph,
  type ParagraphContent,
  type ParagraphMarkChange,
  REVIEW_CARRIERS,
  type Table,
  type TrackedRunContent,
} from "../../model/document";
import { validateOpsDocument } from "../contract";
import {
  type ResolvedDocumentView,
  resolvedDocumentView,
  resolvedMarkupDocumentView,
} from "../resolvedView";

const info = { id: 3, author: "Reviewer", date: "2026-11-18" };
const text = (paraId: string, value: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text: value }] }],
});
// A host model writes an inserted paragraph's mark and words under one id.
const inserted: Paragraph = {
  type: "paragraph",
  paraId: "00000002",
  content: [
    {
      type: "insertion",
      info,
      content: [{ type: "run", content: [{ type: "text", text: "Added" }] }],
    },
  ],
  pPrMark: { kind: "ins", info },
};
const document: Document = {
  package: {
    document: {
      content: [text("00000001", "Kept"), inserted, text("00000003", "Tail")],
    },
  },
};

for (const decision of ["accept", "reject"] as const)
  test(`records sharing a revision id resolve together (${decision})`, () => {
    const view = resolvedDocumentView(document, decision);
    expect(view.unresolved).toEqual([]);
    const texts = view.document.package.document.content.map((block) =>
      JSON.stringify(block).includes("Added") ? "Added" : "other",
    );
    expect(texts).toEqual(
      decision === "accept" ? ["other", "Added", "other"] : ["other", "other"],
    );
    // The host's model is read, never changed.
    expect(document.package.document.content[1]).toBe(inserted);
  });

for (const decision of ["accept", "reject"] as const)
  test(`a validated view resolves a structural revision with the same output (${decision})`, () => {
    const source: Document = {
      package: {
        document: {
          content: [
            text("00000001", "Kept"),
            { ...inserted, pPrMark: { kind: "ins", info: { ...info, id: 4 } } },
            text("00000003", "Tail"),
          ],
        },
      },
    };
    const fromModel = resolvedMarkupDocumentView(
      structuredClone(source),
      decision,
    );
    expect(validateOpsDocument(source).isOk()).toBe(true);
    const view = resolvedMarkupDocumentView(source, decision);
    expect(view).toEqual(fromModel);
    expect(view.unresolved).toEqual([]);
  });

for (const decision of ["accept", "reject"] as const)
  test(`independent text paragraphs match normal story resolution (${decision})`, () => {
    const standing = text("00000001", "Kept");
    const { pPrMark: _mark, ...inline } = inserted;
    const source: Document = {
      package: { document: { content: [standing, inline] } },
    };
    const independent = resolvedMarkupDocumentView(source, decision);
    const sequential = resolvedDocumentView(source, decision);
    expect(independent.unresolved).toEqual([]);
    expect(sequential.unresolved).toEqual([]);
    expect(independent.independentInline).toHaveLength(1);
    expect(independent.document.package.document).toEqual(
      sequential.document.package.document,
    );
    expect(independent.document.package.document.content[0]).toBe(standing);
  });

test("a validated document only resolves illegal XML text when removing it", () => {
  const invalidInsertion: Paragraph = {
    type: "paragraph",
    paraId: "00000002",
    content: [
      {
        type: "insertion",
        info,
        content: [
          { type: "run", content: [{ type: "text", text: "bad\u0000text" }] },
        ],
      },
    ],
  };
  const source: Document = {
    package: {
      document: { content: [text("00000001", "Kept"), invalidInsertion] },
    },
  };
  expect(validateOpsDocument(source).isOk()).toBe(true);
  for (const decision of ["accept", "reject"] as const) {
    const view = resolvedMarkupDocumentView(source, decision);
    const ordinary = resolvedDocumentView(source, decision);
    expect(view.unresolved).toEqual(ordinary.unresolved);
    expect(view.document.package.document).toEqual(
      ordinary.document.package.document,
    );
    expect(view.unresolved).toEqual(decision === "accept" ? ["main"] : []);
    expect(view.document.package.document.content.at(1)).toEqual(
      decision === "accept"
        ? invalidInsertion
        : { ...invalidInsertion, content: [] },
    );
  }
});

test("one mark object shared by several paragraphs resolves as a record in each", () => {
  const deletedMark = { kind: "del" as const, info: { id: 91, author: "A" } };
  const shared: Document = {
    package: {
      document: {
        content: [
          { ...text("00000001", "One "), pPrMark: deletedMark },
          { ...text("00000002", "One "), pPrMark: deletedMark },
          text("00000003", "Tail"),
        ],
      },
    },
  };
  const view = resolvedDocumentView(shared, "accept");
  expect(view.unresolved).toEqual([]);
  expect(view.document.package.document.content).toHaveLength(1);
  expect(JSON.stringify(view.document)).toContain("One One Tail");
});

for (const decision of ["accept", "reject"] as const)
  test(`a paragraph id repeated across stories resolves in each and keeps its id (${decision})`, () => {
    const story = (): Paragraph[] => [
      text("0000000A", "Kept"),
      {
        type: "paragraph",
        paraId: "0000000B",
        content: [
          {
            type: "insertion",
            info,
            content: [
              { type: "run", content: [{ type: "text", text: "Added" }] },
            ],
          },
        ],
      },
    ];
    const repeated: Document = {
      package: {
        document: { content: story() },
        headers: new Map([
          ["rId1", { type: "header", hdrFtrType: "default", content: story() }],
        ]),
      },
    };
    const view = resolvedDocumentView(repeated, decision);
    const protectedSource: Document = {
      ...repeated,
      editorProtection: "password",
    };
    const before = structuredClone(protectedSource);
    for (const project of [resolvedDocumentView, resolvedMarkupDocumentView]) {
      const result = project(protectedSource, decision);
      expect(result.unresolved).toEqual([]);
      expect(result.document.editorProtection).toBe("password");
      expect(result.document.package).toEqual(view.document.package);
      expect(protectedSource).toEqual(before);
    }
    expect(view.unresolved).toEqual([]);
    const read = (blocks: readonly unknown[]) =>
      blocks.map((block) => {
        const { paraId, content } = block as Paragraph;
        return { paraId, added: JSON.stringify(content).includes("Added") };
      });
    const expected = [
      { paraId: "0000000A", added: false },
      { paraId: "0000000B", added: decision === "accept" },
    ];
    expect(read(view.document.package.document.content)).toEqual(expected);
    expect(
      read(view.document.package.headers?.get("rId1")?.content ?? []),
    ).toEqual(expected);
  });

const table = (paraId: string, deleted: boolean): Table => ({
  type: "table",
  rows: [
    {
      type: "tableRow",
      ...(deleted
        ? { structuralChange: { type: "tableRowDeletion" as const, info } }
        : {}),
      cells: [{ type: "tableCell", content: [text(paraId, "Cell")] }],
    },
  ],
});
const bodyOf = (content: BlockContent[]): Document => ({
  package: { document: { content } },
});
/** Each body block: a paragraph's id and what it holds, or its type. */
const shape = (view: ResolvedDocumentView): string[] =>
  view.document.package.document.content.map((block) => {
    if (block.type !== "paragraph") return block.type;
    const held = JSON.stringify(block.content).includes("Added")
      ? "Added"
      : String(block.content.length);
    return `${block.paraId ?? "unnamed"}:${held}`;
  });

for (const decision of ["accept", "reject"] as const)
  test(`a body that ends in a table keeps that ending where resolution leaves its table (${decision})`, () => {
    const view = resolvedDocumentView(
      bodyOf([inserted, table("00000005", false)]),
      decision,
    );
    expect(view.unresolved).toEqual([]);
    expect(shape(view)).toEqual(
      decision === "accept" ? ["00000002:Added", "table"] : ["table"],
    );
  });

test("a body that is one deleted table resolves to the paragraph it closes with", () => {
  const view = resolvedDocumentView(
    bodyOf([table("00000005", true)]),
    "accept",
  );
  expect(view.unresolved).toEqual([]);
  // The closing paragraph's id is the view's own: no package names it.
  expect(shape(view)).toEqual(["unnamed:0"]);
});

test("a deleted table after a paragraph resolves to that paragraph", () => {
  const view = resolvedDocumentView(
    bodyOf([text("00000001", "Kept"), table("00000005", true)]),
    "accept",
  );
  expect(view.unresolved).toEqual([]);
  expect(shape(view)).toEqual(["00000001:1"]);
});

for (const decision of ["accept", "reject"] as const)
  for (const held of ["bookmark", "words"] as const)
    for (const chained of [false, true])
      test(`a paragraph left with its ${held} stays before a table whose first row is pending (${decision}${chained ? ", through an emptied paragraph" : ""})`, () => {
        // Accepted, a deletion empties a paragraph; rejected, an insertion does.
        const removed = (id: number, words: string): ParagraphContent => {
          const content: TrackedRunContent[] = [
            { type: "run", content: [{ type: "text", text: words }] },
          ];
          const type = decision === "accept" ? "deletion" : "insertion";
          return { type, info: { ...info, id }, content };
        };
        const mark = (id: number): ParagraphMarkChange => ({
          kind: decision === "accept" ? "del" : "ins",
          info: { ...info, id },
        });
        const emptied: Paragraph = {
          type: "paragraph",
          paraId: "00000001",
          content:
            held === "bookmark"
              ? [
                  { type: "bookmarkStart", id: 1, name: "kept" },
                  removed(4, "Gone"),
                  { type: "bookmarkEnd", id: 1 },
                ]
              : [{ type: "run", content: [{ type: "text", text: "Words" }] }],
          pPrMark: mark(4),
        };
        const between: Paragraph = {
          type: "paragraph",
          paraId: "00000002",
          content: [removed(5, "Also gone")],
          pPrMark: mark(5),
        };
        const pending = table("00000005", decision === "accept");
        const first = pending.rows[0];
        if (first === undefined) throw new Error("The table has a row");
        if (decision === "reject")
          first.structuralChange = { type: "tableRowInsertion", info };
        pending.rows.push({
          type: "tableRow",
          cells: [{ type: "tableCell", content: [text("00000006", "Cell")] }],
        });
        const source = bodyOf([
          emptied,
          ...(chained ? [between] : []),
          pending,
          text("00000007", "Tail"),
        ]);
        const view = resolvedMarkupDocumentView(source, decision);
        expect(view.unresolved).toEqual([]);
        // The table's surviving row was not its receiver: what the paragraph
        // holds stays in a paragraph of its own instead of running in or
        // moving past the table.
        const [kept, ...rest] = view.document.package.document.content;
        expect(kept?.type).toBe("paragraph");
        expect(JSON.stringify(kept)).toContain(
          held === "bookmark" ? '"name":"kept"' : '"text":"Words"',
        );
        expect(rest.map((block) => block.type)).toEqual(["table", "paragraph"]);
      });

for (const decision of ["accept", "reject"] as const)
  test(`a terminal-table review carrier resolves as its table does (${decision})`, () => {
    const carrier: Paragraph = {
      ...inserted,
      paraId: "00000006",
      reviewCarrier: REVIEW_CARRIERS.TERMINAL_TABLE,
    };
    const view = resolvedDocumentView(
      bodyOf([text("00000001", "Kept"), table("00000005", true), carrier]),
      decision,
    );
    expect(view.unresolved).toEqual([]);
    // Accepted, the table goes and the carrier stays a plain paragraph;
    // rejected, the carrier goes and the body ends in its table again.
    expect(shape(view)).toEqual(
      decision === "accept"
        ? ["00000001:1", "00000006:Added"]
        : ["00000001:1", "table"],
    );
    expect(JSON.stringify(view.document)).not.toContain("reviewCarrier");
  });

for (const decision of ["accept", "reject"] as const)
  test(`a carrier that has become an inserted paragraph resolves as one (${decision})`, () => {
    const added = table("00000005", false);
    const view = resolvedDocumentView(
      bodyOf([
        text("00000001", "Kept"),
        {
          ...added,
          rows: added.rows.map((row) =>
            Object.assign(row, {
              structuralChange: { type: "tableRowInsertion" as const, info },
            }),
          ),
        },
        {
          ...structuredClone(inserted),
          reviewCarrier: REVIEW_CARRIERS.TERMINAL_TABLE,
        },
      ]),
      decision,
    );
    expect(view.unresolved).toEqual([]);
    expect(shape(view)).toEqual(
      decision === "accept"
        ? ["00000001:1", "table", "00000002:Added"]
        : ["00000001:1"],
    );
    expect(JSON.stringify(view.document)).not.toContain("reviewCarrier");
  });

test("a refused story keeps the blocks it was read with, shared revision ids included", () => {
  // One paragraph object two stories hold keeps one id in both, which the
  // resolution refuses.
  const content = (): Paragraph[] => [
    text("00000001", "Kept"),
    inserted,
    text("00000003", "Tail"),
  ];
  const source: Document = {
    package: {
      document: { content: content() },
      headers: new Map([
        ["rId1", { type: "header", hdrFtrType: "default", content: content() }],
      ]),
    },
  };
  const view = resolvedDocumentView(source, "accept");
  expect(view.unresolved).toContainEqual({ kind: "header", rId: "rId1" });
  expect(view.document.package.headers?.get("rId1")?.content).toEqual(
    content(),
  );
});
