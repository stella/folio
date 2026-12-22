import { describe, expect, spyOn, test } from "bun:test";

import type { Document, Paragraph, Run } from "../../model/document";
import {
  applyDocumentBatches,
  applyDocumentOp,
  applyDocumentOps,
} from "../apply";
import { validateOpsDocument } from "../contract";
import * as combination from "../edits";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  EMPTY_PROPERTY_SETS,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  SPLIT_HALVES,
} from "../types";

const RSID = [{ name: "rsidR", value: "00A1B2C3" }];

const run = (text: string, bold?: boolean): Run =>
  bold === undefined
    ? {
        type: "run",
        content: [{ type: "text", text }],
        preservedAttributes: RSID,
      }
    : {
        type: "run",
        formatting: { bold },
        content: [{ type: "text", text }],
        preservedAttributes: RSID,
      };

const documentOf = (...content: Paragraph[]): Document => ({
  package: { document: { content } },
});

const paragraphs = (document: Document): Paragraph[] =>
  document.package.document.content.flatMap((block) =>
    block.type === "paragraph" ? [block] : [],
  );

const at = (blockId: string, offset: number, zeroWidthBefore?: number) =>
  zeroWidthBefore === undefined
    ? { story: OP_STORIES.MAIN, blockId, offset }
    : { story: OP_STORIES.MAIN, blockId, offset, zeroWidthBefore };

const applied = (document: Document, op: DocumentOp) => {
  const result = applyDocumentOp(document, op);
  if (result.isErr()) {
    throw result.error;
  }
  return result.value;
};

const refusalOf = (document: Document, op: DocumentOp): string | undefined => {
  const result = applyDocumentOp(document, op);
  return result.isErr() ? result.error.reason : undefined;
};

const undone = (
  document: Document,
  inverse: readonly DocumentOp[],
): Document => {
  const result = applyDocumentOps(document, inverse);
  if (result.isErr()) {
    throw result.error;
  }
  return result.value.document;
};

describe("tracked note lifecycle", () => {
  const revision = { id: 41, author: "Reviewer", date: "2026-10-15T00:00:00Z" };

  for (const kind of ["footnote", "endnote"] as const) {
    test(`${kind} insertion and removal resolve to their direct edits`, () => {
      const original = documentOf({
        type: "paragraph",
        paraId: "00000001",
        content: [run("abcd")],
      });
      const note = {
        type: kind,
        id: 1,
        content: [
          {
            type: "paragraph" as const,
            paraId: "00000002",
            content: [run("note")],
          },
        ],
      };
      const add = {
        type: DOCUMENT_OP_TYPES.ADD_NOTE,
        at: at("00000001", 2),
        note,
      } as const;
      const directAdd = applied(original, add).document;
      const trackedAdd = applied(original, { ...add, revision });
      expect(undone(trackedAdd.document, trackedAdd.inverse)).toStrictEqual(
        original,
      );
      expect(
        applied(trackedAdd.document, {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [revision.id],
          decision: "reject",
        }).document,
      ).toStrictEqual(original);
      expect(
        applied(trackedAdd.document, {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [revision.id],
          decision: "accept",
        }).document,
      ).toStrictEqual(directAdd);

      const remove = {
        type: DOCUMENT_OP_TYPES.REMOVE_NOTE,
        at: at("00000001", 2),
        story: { kind, id: 1 },
      } as const;
      const directRemove = applied(directAdd, remove).document;
      const trackedRemove = applied(directAdd, { ...remove, revision });
      expect(
        undone(trackedRemove.document, trackedRemove.inverse),
      ).toStrictEqual(directAdd);
      expect(
        applied(trackedRemove.document, {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [revision.id],
          decision: "reject",
        }).document,
      ).toStrictEqual(directAdd);
      expect(
        applied(trackedRemove.document, {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [revision.id],
          decision: "accept",
        }).document,
      ).toStrictEqual(directRemove);
    });
  }
});

describe("insertText", () => {
  test("inherited text joins the run before it and is undone by a deletion", () => {
    const first = run("ab", true);
    const second = run("cd");
    const document = documentOf({
      type: "paragraph",
      paraId: "00000001",
      content: [first, second],
    });
    const { document: next, inverse } = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 2),
      text: "X",
      runProps: INHERIT_RUN_PROPS,
    });
    const [paragraph] = paragraphs(next);
    expect(paragraph?.content).toEqual([
      { ...first, content: [{ type: "text", text: "abX" }] },
      second,
    ]);
    expect(paragraph?.content[1]).toBe(second);
    expect(inverse.map(({ type }) => type)).toEqual([
      DOCUMENT_OP_TYPES.DELETE_RANGE,
    ]);
    expect(undone(next, inverse)).toEqual(document);
  });

  test("text with other properties splits its host, and the undo merges it back", () => {
    const document = documentOf({
      type: "paragraph",
      paraId: "00000001",
      content: [run("abcd")],
    });
    const { document: next, inverse } = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 2),
      text: "X",
      runProps: { italic: true },
    });
    expect(paragraphs(next)[0]?.content).toEqual([
      run("ab"),
      {
        type: "run",
        formatting: { italic: true },
        content: [{ type: "text", text: "X" }],
      },
      run("cd"),
    ]);
    expect(inverse).toEqual([
      {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: at("00000001", 2, 0),
        to: at("00000001", 3, 0),
        expected: {
          content: [
            {
              type: "run",
              formatting: { italic: true },
              content: [{ type: "text", text: "X" }],
            },
          ],
          openStart: 0,
          openEnd: 0,
        },
        join: 2,
      },
    ]);
    expect(undone(next, inverse)).toEqual(document);
  });
});

describe("deleteRange", () => {
  const document = documentOf({
    type: "paragraph",
    paraId: "00000001",
    content: [
      run("a"),
      { type: "bookmarkStart", id: 1, name: "_Ref1" },
      run("bc"),
      { type: "commentRangeStart", id: 4 },
      run("d"),
      { type: "bookmarkEnd", id: 1 },
      run("e"),
    ],
  });

  test("removes what lies strictly inside and keeps the markers at its ends", () => {
    const { document: next } = applied(document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 1),
      to: at("00000001", 4),
    });
    expect(paragraphs(next)[0]?.content).toEqual([
      run("a"),
      { type: "bookmarkStart", id: 1, name: "_Ref1" },
      { type: "bookmarkEnd", id: 1 },
      run("e"),
    ]);
  });

  test("is undone by inserting the removed slice, markers and all", () => {
    const { document: next, inverse } = applied(document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 1),
      to: at("00000001", 4),
    });
    expect(inverse).toEqual([
      {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: at("00000001", 1, 1),
        slice: {
          content: [run("bc"), { type: "commentRangeStart", id: 4 }, run("d")],
          openStart: 0,
          openEnd: 0,
        },
      },
    ]);
    expect(undone(next, inverse)).toEqual(document);
  });

  test("a deletion through a run keeps its ends as one run and puts the middle back", () => {
    const original = documentOf({
      type: "paragraph",
      paraId: "00000001",
      content: [run("abcd")],
    });
    const { document: next, inverse } = applied(original, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 1),
      to: at("00000001", 3),
    });
    expect(paragraphs(next)[0]?.content).toEqual([run("ad")]);
    expect(inverse).toEqual([
      {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: at("00000001", 1, 0),
        slice: { content: [run("bc")], openStart: 2, openEnd: 2 },
      },
    ]);
    expect(undone(next, inverse)).toEqual(original);
  });
});

describe("setRunProps", () => {
  test("is undone by restoring the prior values over the range and merging the cut run", () => {
    const original = documentOf({
      type: "paragraph",
      paraId: "00000001",
      content: [{ ...run("abcd"), formatting: {} }],
    });
    const { document: next, inverse } = applied(original, {
      type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
      from: at("00000001", 1),
      to: at("00000001", 3),
      patch: { bold: true },
    });
    expect(paragraphs(next)[0]?.content).toEqual([
      { ...run("a"), formatting: {} },
      { ...run("bc"), formatting: { bold: true } },
      { ...run("d"), formatting: {} },
    ]);
    expect(inverse).toEqual([
      {
        type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
        from: at("00000001", 1, 0),
        to: at("00000001", 3, 0),
        patch: { bold: null },
        whenEmpty: EMPTY_PROPERTY_SETS.KEEP,
        expected: { bold: true },
        joinStart: 2,
        joinEnd: 2,
      },
    ]);
    expect(undone(next, inverse)).toStrictEqual(original);
  });
});

describe("joinInline", () => {
  test("a seam join merges alike runs and leaves runs that differ, or one run, as they are", () => {
    const seam = {
      type: DOCUMENT_OP_TYPES.JOIN_INLINE,
      at: at("00000001", 2),
      depth: 1,
      ifAlike: true,
    } as const;
    const alike = documentOf({
      type: "paragraph",
      paraId: "00000001",
      content: [run("ab"), run("cd")],
    });
    const joined = applied(alike, seam);
    expect(paragraphs(joined.document)[0]?.content).toHaveLength(1);
    expect(undone(joined.document, joined.inverse)).toStrictEqual(alike);
    // Within one run nothing meets at the seam.
    const again = applied(joined.document, seam);
    expect(again.document).toStrictEqual(joined.document);
    expect(again.inverse).toEqual([]);
    const unlike = documentOf({
      type: "paragraph",
      paraId: "00000001",
      content: [run("ab"), run("cd", true)],
    });
    const kept = applied(unlike, seam);
    expect(kept.document).toStrictEqual(unlike);
    expect(kept.inverse).toEqual([]);
    // Without `ifAlike` the same join refuses.
    expect(
      refusalOf(unlike, {
        type: DOCUMENT_OP_TYPES.JOIN_INLINE,
        at: at("00000001", 2),
        depth: 1,
      }),
    ).toBeDefined();
  });
});

describe("setParagraphProps", () => {
  test.each([
    {
      name: "an empty property set kept by request",
      patch: {},
      whenEmpty: EMPTY_PROPERTY_SETS.KEEP,
      revision: undefined,
    },
    {
      name: "source replay metadata only",
      patch: { sourceXml: "<w:pPr/>" },
      whenEmpty: undefined,
      revision: undefined,
    },
    {
      name: "a tracked source replay metadata patch",
      patch: { sourceXml: "<w:pPr/>" },
      whenEmpty: undefined,
      revision: { id: 1, author: "Reviewer" },
    },
  ])("treats $name as a canonical no-op", ({ patch, whenEmpty, revision }) => {
    const document = documentOf({
      type: "paragraph",
      paraId: "00000001",
      content: [],
    });
    const result = applied(document, {
      type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      patch,
      ...(whenEmpty === undefined ? {} : { whenEmpty }),
      ...(revision === undefined ? {} : { revision }),
    });

    expect(result.document).toBe(document);
    expect(result.inverse).toEqual([]);
    expect(paragraphs(result.document)[0]?.propertyChanges).toBeUndefined();
  });

  // Another author's pending change: "Reviewer" centred a paragraph that
  // stated no alignment.
  const pendingCentre: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    formatting: { alignment: "center" },
    propertyChanges: [
      {
        type: "paragraphPropertyChange",
        info: { id: 7, author: "Reviewer", date: "2026-01-01T00:00:00Z" },
        previousFormatting: {},
      },
    ],
    content: [run("ab")],
  };
  type ParagraphPatch = Extract<
    DocumentOp,
    { type: typeof DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS }
  >["patch"];
  const trackedPatch = (patch: ParagraphPatch): DocumentOp => ({
    type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    patch,
    revision: { id: 9, author: "Editor", date: "2026-02-02T00:00:00Z" },
  });

  test("a second author's change folds into the pending one, keeping where it started", () => {
    const document = documentOf(pendingCentre);
    const { document: next, inverse } = applied(
      document,
      trackedPatch({ spacing: { after: 360 } }),
    );
    const paragraph = paragraphs(next).at(0);
    expect(paragraph?.formatting).toEqual({
      alignment: "center",
      spacing: { after: 360 },
    });
    expect(paragraph?.propertyChanges).toEqual([
      {
        type: "paragraphPropertyChange",
        info: { id: 7, author: "Editor", date: "2026-02-02T00:00:00Z" },
        previousFormatting: {},
        currentFormatting: { alignment: "center", spacing: { after: 360 } },
      },
    ]);
    expect(undone(next, inverse)).toEqual(document);
  });

  test("a change back to where the pending change started leaves nothing pending", () => {
    const document = documentOf(pendingCentre);
    const { document: next, inverse } = applied(
      document,
      trackedPatch({ alignment: null }),
    );
    const paragraph = paragraphs(next).at(0);
    expect(paragraph?.propertyChanges).toBeUndefined();
    expect(paragraph?.formatting ?? {}).toEqual({});
    expect(undone(next, inverse)).toEqual(document);
  });
});

describe("splitBlock and joinBlocks", () => {
  const sectionProperties = { pageWidth: 11906 };
  const pPrMark = { kind: "ins" as const, info: { id: 5, author: "A" } };
  const original: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    textId: "77777777",
    formatting: { alignment: "center" },
    preservedAttributes: RSID,
    sectionProperties,
    pPrMark,
    content: [run("abcd")],
  };

  test("a split inside a paragraph moves the text before it to a new paragraph", () => {
    const { document: next, inverse } = applied(documentOf(original), {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at("00000001", 1),
      newBlockId: "0000ABCD",
    });
    expect(paragraphs(next)).toEqual([
      {
        type: "paragraph",
        paraId: "0000ABCD",
        formatting: { alignment: "center" },
        content: [run("a")],
      },
      { ...original, content: [run("bcd")] },
    ]);
    expect(inverse).toEqual([
      {
        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
        story: OP_STORIES.MAIN,
        blockId: "0000ABCD",
        nextBlockId: "00000001",
        depth: 2,
        survivor: SPLIT_HALVES.SECOND,
        expectedRetired: { formatting: { alignment: "center" } },
        expectedSurvivor: { formatting: { alignment: "center" }, pPrMark },
      },
    ]);
    expect(undone(next, inverse)).toEqual(documentOf(original));
  });

  test("a split at the end adds a paragraph after, which takes the mark", () => {
    const pending = {
      type: "paragraphPropertyChange" as const,
      info: { id: 6, author: "A" },
      previousFormatting: { alignment: "end" as const },
    };
    const source: Paragraph = { ...original, propertyChanges: [pending] };
    const { document: next, inverse } = applied(documentOf(source), {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at("00000001", 4),
      newBlockId: "0000ABCD",
    });
    expect(paragraphs(next)).toEqual([
      {
        type: "paragraph",
        paraId: "00000001",
        textId: "77777777",
        formatting: { alignment: "center" },
        preservedAttributes: RSID,
        content: [run("abcd")],
      },
      {
        type: "paragraph",
        paraId: "0000ABCD",
        formatting: { alignment: "center" },
        propertyChanges: [pending],
        sectionProperties,
        pPrMark,
        content: [],
      },
    ]);
    expect(undone(next, inverse)).toEqual(documentOf(source));
  });

  test("a join leaves the second paragraph with the first's properties", () => {
    const leading: Paragraph = {
      type: "paragraph",
      paraId: "00000001",
      formatting: { alignment: "center", runProperties: { bold: true } },
      pPrMark,
      content: [run("ab")],
    };
    const trailing: Paragraph = {
      type: "paragraph",
      paraId: "00000002",
      textId: "12345678",
      formatting: { alignment: "end", runProperties: { italic: true } },
      preservedAttributes: RSID,
      content: [run("cd")],
    };
    const document = documentOf(leading, trailing);
    const { document: next, inverse } = applied(document, {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      nextBlockId: "00000002",
      depth: 2,
    });
    expect(paragraphs(next)).toEqual([
      {
        ...trailing,
        formatting: { alignment: "center", runProperties: { italic: true } },
        content: [run("abcd")],
      },
    ]);
    expect(inverse).toEqual([
      {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: at("00000002", 2, 0),
        newBlockId: "00000001",
        newHalf: SPLIT_HALVES.FIRST,
        newParagraph: {
          formatting: { alignment: "center", runProperties: { bold: true } },
        },
        firstMark: pPrMark,
      },
      {
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
        story: OP_STORIES.MAIN,
        blockId: "00000002",
        expected: {
          formatting: { alignment: "center", runProperties: { italic: true } },
        },
        review: {
          formatting: { alignment: "end", runProperties: { italic: true } },
        },
      },
    ]);
    expect(undone(next, inverse)).toEqual(document);
    // Keeping the first instead is undone as exactly.
    const keptFirst = applied(document, {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      nextBlockId: "00000002",
      survivor: SPLIT_HALVES.FIRST,
    });
    expect(paragraphs(keptFirst.document)).toEqual([
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: { alignment: "center", runProperties: { italic: true } },
        content: [run("abcd")],
      },
    ]);
    expect(undone(keptFirst.document, keptFirst.inverse)).toEqual(document);
  });

  test("a join does not remove a section break", () => {
    const document = documentOf(original, {
      type: "paragraph",
      paraId: "00000002",
      content: [run("e")],
    });
    expect(
      refusalOf(document, {
        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
        story: OP_STORIES.MAIN,
        blockId: "00000001",
        nextBlockId: "00000002",
      }),
    ).toBe(DOCUMENT_OP_REFUSAL_REASONS.SECTION_BOUNDARY);
  });

  test("batched joins report the final survivor and undo in reverse order", () => {
    const [first, second, third] = [
      "00000001",
      "00000002",
      "00000003",
    ] as const;
    const document = documentOf(
      ...[first, second, third].map((paraId) => ({
        type: "paragraph" as const,
        paraId,
        content: [run(paraId)],
      })),
    );
    const joined = applyDocumentOps(document, [
      {
        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
        story: OP_STORIES.MAIN,
        blockId: first,
        nextBlockId: second,
        depth: 2,
      },
      {
        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
        story: OP_STORIES.MAIN,
        blockId: second,
        nextBlockId: third,
        depth: 2,
      },
    ]).unwrap();
    expect(joined.touched).toEqual({
      modified: [third],
      inserted: [],
      removed: [second, first],
      absorbed: [
        { absorbed: first, survivor: third },
        { absorbed: second, survivor: third },
      ],
    });
    expect(undone(joined.document, joined.inverse)).toEqual(document);
  });
});

describe("refusals", () => {
  const document = documentOf(
    { type: "paragraph", paraId: "0000ABCD", content: [run("a😀b")] },
    { type: "paragraph", paraId: "00000002", content: [run("c")] },
  );

  test.each([
    [
      "a new id that differs from a used one only in case",
      {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: at("0000ABCD", 1),
        newBlockId: "0000abcd",
      },
      DOCUMENT_OP_REFUSAL_REASONS.ID_COLLISION,
    ],
    [
      "the reserved zero id",
      {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: at("0000ABCD", 1),
        newBlockId: "00000000",
      },
      DOCUMENT_OP_REFUSAL_REASONS.INVALID_BLOCK_ID,
    ],
    [
      "a position between the halves of a surrogate pair",
      {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: at("0000ABCD", 2),
        text: "x",
        runProps: INHERIT_RUN_PROPS,
      },
      DOCUMENT_OP_REFUSAL_REASONS.SPLITS_SURROGATE_PAIR,
    ],
    [
      "a range across paragraphs",
      {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: at("0000ABCD", 0),
        to: at("00000002", 1),
      },
      DOCUMENT_OP_REFUSAL_REASONS.CROSS_BLOCK_RANGE,
    ],
    [
      "a tab in inserted text",
      {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: at("0000ABCD", 0),
        text: "\t",
        runProps: INHERIT_RUN_PROPS,
      },
      DOCUMENT_OP_REFUSAL_REASONS.INVALID_TEXT,
    ],
    [
      "a join of records that differ",
      { type: DOCUMENT_OP_TYPES.JOIN_INLINE, at: at("0000ABCD", 4), depth: 1 },
      DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
    ],
  ] satisfies [string, DocumentOp, string][])(
    "refuses %s",
    (_name, op, reason) => {
      expect(refusalOf(document, op)).toBe(reason);
    },
  );

  test.each([
    ["past the paraId range", "FFFFFFFF"],
    ["not hex", "hello123"],
    ["too short", "12"],
  ])("refuses a new paragraph id %s", (_name, newBlockId) => {
    expect(
      refusalOf(document, {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: at("0000ABCD", 1),
        newBlockId,
      }),
    ).toBe(DOCUMENT_OP_REFUSAL_REASONS.INVALID_BLOCK_ID);
  });

  test("a replacement's ids are compared as hex, whatever their case", () => {
    const second = paragraphs(document)[1];
    const replace = (paraId: string): DocumentOp => ({
      type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
      story: OP_STORIES.MAIN,
      expected: second === undefined ? [] : [second],
      blocks: [{ type: "paragraph", paraId, content: [] }],
    });
    expect(refusalOf(document, replace("0000abcd"))).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.ID_COLLISION,
    );
    expect(refusalOf(document, replace("0000abce"))).toBeUndefined();
  });

  test("paragraph id collision checks reuse the package census", () => {
    let untouchedReads = 0;
    const target = {
      type: "paragraph",
      paraId: "0000000A",
      content: [run("ab")],
    } satisfies Paragraph;
    const source = documentOf(target, {
      type: "paragraph",
      paraId: "0000000B",
      content: [],
      get preservedAttributes() {
        untouchedReads += 1;
        return RSID;
      },
    });
    const split = {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at(target.paraId, 1),
      newBlockId: "0000000b",
    } satisfies DocumentOp;
    expect(refusalOf(source, split)).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.ID_COLLISION,
    );
    expect(untouchedReads).toBeGreaterThan(0);
    untouchedReads = 0;

    const replace = (...ids: string[]): DocumentOp => ({
      type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
      story: OP_STORIES.MAIN,
      expected: [target],
      blocks: ids.map((paraId) => ({
        type: "paragraph",
        content: target.content,
        paraId,
      })),
    });
    for (const op of [
      split,
      replace("0000000a", "0000000b"),
      replace("0000000a", "0000000A"),
    ]) {
      expect(refusalOf(source, op)).toBe(
        DOCUMENT_OP_REFUSAL_REASONS.ID_COLLISION,
      );
    }
    expect(untouchedReads).toBe(0);
    expect(refusalOf(source, replace("0000000a"))).toBeUndefined();
  });

  test("plain edits avoid the reserved id census while fresh ids still reject reserved collisions", () => {
    let untouchedReads = 0;
    const reservedId = 42;
    const plain = {
      type: "paragraph",
      paraId: "00000010",
      content: [run("ab")],
    } satisfies Paragraph;
    const cuttable = {
      type: "paragraph",
      paraId: "00000011",
      content: [
        {
          type: "insertion",
          info: { id: 1, author: "A" },
          content: [run("cd")],
        },
      ],
    } satisfies Paragraph;
    const untouched = {
      type: "paragraph",
      paraId: "00000012",
      content: [
        {
          type: "deletion",
          info: { id: 2, author: "A" },
          resolutionJoins: {
            before: 0,
            after: 0,
            remove: 0,
            deferredRemove: [{ depth: 0, blockers: [reservedId] }],
          },
          content: [run("e")],
        },
      ],
      get preservedAttributes() {
        untouchedReads += 1;
        return RSID;
      },
    } satisfies Paragraph;
    const source = documentOf(plain, cuttable, untouched);
    expect(validateOpsDocument(source).isOk()).toBe(true);
    untouchedReads = 0;

    const edited = applied(source, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at(plain.paraId, 1),
      text: "X",
      runProps: INHERIT_RUN_PROPS,
    });
    expect(untouchedReads).toBe(0);

    expect(
      refusalOf(edited.document, {
        type: DOCUMENT_OP_TYPES.SPLIT_INLINE,
        at: at(cuttable.paraId, 1),
        depth: 3,
        newIds: { revision: [reservedId] },
      }),
    ).toBe(DOCUMENT_OP_REFUSAL_REASONS.NEEDS_NEW_IDS);
    expect(untouchedReads).toBeGreaterThan(0);

    const split = applied(edited.document, {
      type: DOCUMENT_OP_TYPES.SPLIT_INLINE,
      at: at(cuttable.paraId, 1),
      depth: 3,
      newIds: { revision: [reservedId, 43] },
    });
    const splitParagraph = paragraphs(split.document).at(1);
    const ids = splitParagraph?.content.flatMap((node) =>
      node.type === "insertion" ? [node.info.id] : [],
    );
    expect(ids).toEqual([1, 43]);
  });

  test("a replacement does not move a section break", () => {
    const sectioned = documentOf(
      {
        type: "paragraph",
        paraId: "00000001",
        sectionProperties: { pageWidth: 11906 },
        content: [],
      },
      { type: "paragraph", paraId: "00000002", content: [run("b")] },
    );
    expect(
      refusalOf(sectioned, {
        type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
        story: OP_STORIES.MAIN,
        expected: paragraphs(sectioned),
        blocks: [
          { type: "paragraph", paraId: "00000003", content: [run("b")] },
        ],
      }),
    ).toBe(DOCUMENT_OP_REFUSAL_REASONS.SECTION_BOUNDARY);
  });

  test("a new paragraph id is checked against every story in the package", () => {
    const withStories: Document = {
      package: {
        document: {
          content: [
            { type: "paragraph", paraId: "00000001", content: [run("ab")] },
          ],
          comments: [
            {
              id: 1,
              author: "A",
              content: [{ type: "paragraph", paraId: "0C0C0C0C", content: [] }],
            },
          ],
        },
        headers: new Map([
          [
            "rId7",
            {
              type: "header",
              hdrFtrType: "default",
              content: [{ type: "paragraph", paraId: "0E0E0E0E", content: [] }],
            },
          ],
        ]),
        footnotes: [
          {
            type: "footnote",
            id: 2,
            content: [{ type: "paragraph", paraId: "0F0F0F0F", content: [] }],
          },
        ],
      },
    };
    for (const id of ["0C0C0C0C", "0E0E0E0E", "0F0F0F0F"]) {
      expect(
        refusalOf(withStories, {
          type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
          at: at("00000001", 1),
          newBlockId: id,
        }),
      ).toBe(DOCUMENT_OP_REFUSAL_REASONS.ID_COLLISION);
    }
  });

  test("an undo authored against another state is refused as stale", () => {
    const edit = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000002", 1),
      text: "d",
      runProps: INHERIT_RUN_PROPS,
    });
    const later = applied(edit.document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000002", 0),
      text: "e",
      runProps: INHERIT_RUN_PROPS,
    });
    const undo = applyDocumentOps(later.document, edit.inverse);
    expect(undo.isErr() ? undo.error.reason : undefined).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  });
});

test("flat and sequenced batches combine effects without retaining intermediate documents", () => {
  const ids = ["00000001", "00000002", "00000003"];
  const original = documentOf(
    ...ids.map((paraId): Paragraph => ({
      type: "paragraph",
      paraId,
      content: [run("ab")],
    })),
  );
  const ops = ids.map(
    (id, i) =>
      ({
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: at(id, 1),
        text: "X",
        runProps: INHERIT_RUN_PROPS,
        revision: {
          id: 41 + i,
          author: "Reviewer",
          date: "2026-10-15T00:00:00Z",
        },
      }) as const,
  );
  const effects = spyOn(combination, "combineEditEffects");
  try {
    const flat = applyDocumentOps(original, ops).unwrap();
    const batches = applyDocumentBatches(
      original,
      ops.map((op) => [op]),
    ).unwrap();
    expect(batches).toEqual(flat);
    expect(flat.revisions).toEqual([41, 42, 43]);
    expect(flat.touched.modified).toEqual(ids);
    const groups = effects.mock.calls.filter(
      ([, steps]) => steps.length === ops.length,
    );
    expect(groups).toHaveLength(2);
    const retained = new Set<unknown>();
    for (const [, steps] of groups) {
      expect(steps).toMatchObject(
        flat.revisions.map((id) => ({ revisions: [id], folded: [] })),
      );
      for (const step of steps)
        if ("document" in step) retained.add(step.document);
    }
    expect(retained.size).toBe(0);
    expect(undone(batches.document, batches.inverse)).toStrictEqual(original);
  } finally {
    effects.mockRestore();
  }
});
