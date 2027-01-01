/**
 * Tracked operations and their resolution on small fixed documents: the
 * construction rules one by one, and the review classes an editor has got
 * wrong (formatting applied directly instead of tracked, Enter and Delete
 * marks not recorded, a split paragraph given resolved attributes, an undo
 * that silently dropped a mark).
 */

import { describe, expect, mock, test } from "bun:test";

import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  ParagraphMarkFormatting,
  Table,
  TextFormatting,
} from "../../model/document";
import {
  type AppliedDocumentOp,
  applyDocumentOp,
  applyDocumentOps,
} from "../apply";
import { isCommentExhausted } from "../comments";
import { contractViolation, normalizeForOps } from "../contract";
import { compileEditorIntent, type EditorIntent } from "../editorIntent";
import * as leavesModule from "../leaves";
import { planTrackedDeletion, revisionIdDemand } from "../plan";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import { parseDocumentBatch } from "../sequencing/envelope";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
  type RevisionStamp,
  type SplitBlockOp,
} from "../types";

const DATE = "2026-05-06T07:08:09Z";

const stamp = (id: number, author = "Reviewer"): RevisionStamp => ({
  id,
  author,
  date: DATE,
});

const run = (text: string, formatting?: TextFormatting): ParagraphContent =>
  formatting === undefined
    ? { type: "run", content: [{ type: "text", text }] }
    : { type: "run", formatting, content: [{ type: "text", text }] };

const paragraph = (
  paraId: string,
  content: ParagraphContent[],
  fields: Partial<Paragraph> = {},
): Paragraph => ({ ...fields, type: "paragraph", paraId, content });

const documentOf = (...content: BlockContent[]): Document => ({
  package: { document: { content } },
});

const table = (text: string): Table => ({
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [
        { type: "tableCell", content: [paragraph("10000001", [run(text)])] },
      ],
    },
  ],
});

const commentedDocument = (content: ParagraphContent[]): Document => ({
  package: {
    document: {
      content: [paragraph("00000001", content)],
      comments: [
        {
          id: 40,
          anchorKind: "range",
          author: "Reviewer",
          content: [paragraph("00000040", [run("note")])],
        },
      ],
    },
  },
});

const at = (blockId: string, offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId,
  offset,
});

const applied = (document: Document, op: DocumentOp): AppliedDocumentOp => {
  const result = applyDocumentOp(document, op);
  if (result.isErr()) throw result.error;
  expect(contractViolation(result.value.document)).toBeUndefined();
  // Every tracked operation is undone exactly.
  const undone = applyDocumentOps(result.value.document, result.value.inverse);
  if (undone.isErr()) throw undone.error;
  expect(undone.value.document).toStrictEqual(document);
  return result.value;
};

const resolved = (
  document: Document,
  revisionIds: readonly number[],
  decision: RevisionDecision,
): Document =>
  applied(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds,
    decision,
  }).document;

/** The operation without its stamp: what it does directly. */
const directly = (op: DocumentOp): DocumentOp => {
  const direct = { ...op };
  Reflect.deleteProperty(direct, "revision");
  return direct;
};

const refusalOf = (document: Document, op: DocumentOp): string | undefined => {
  const result = applyDocumentOp(document, op);
  return result.isErr() ? result.error.reason : undefined;
};

const blocks = (document: Document): BlockContent[] =>
  document.package.document.content;

describe("tracked text", () => {
  test.each(["opens", "closes"] as const)(
    "a tracked deletion keeps a comment boundary that %s inside the cut",
    (boundary) => {
      const start = { type: "commentRangeStart", id: 40 } as const;
      const end = { type: "commentRangeEnd", id: 40 } as const;
      const reference = { type: "commentReference", id: 40 } as const;
      const document = commentedDocument(
        boundary === "opens"
          ? [run("ab"), start, run("cd"), end, reference]
          : [start, run("ab"), end, run("cd"), reference],
      );
      const op = {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: at("00000001", 1),
        to: at("00000001", 3),
        revision: stamp(1),
        newIds: { revision: [2] },
      } satisfies DocumentOp;
      const pending = applied(document, op);
      expect(
        resolved(
          pending.document,
          pending.revisions,
          REVISION_DECISIONS.ACCEPT,
        ),
      ).toStrictEqual(applied(document, directly(op)).document);
      expect(
        resolved(
          pending.document,
          pending.revisions,
          REVISION_DECISIONS.REJECT,
        ),
      ).toStrictEqual(document);
    },
  );

  test("tracked crossing ranges distinguish reused boundary occurrences", () => {
    const start = { type: "commentRangeStart", id: 40 } as const;
    const end = { type: "commentRangeEnd", id: 40 } as const;
    const fixture = (alias: boolean) =>
      commentedDocument([
        run("a"),
        start,
        run("b"),
        end,
        run("c"),
        alias ? start : { ...start },
        run("de"),
        alias ? end : { ...end },
        { type: "commentReference", id: 40 },
      ]);
    const op = {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 0),
      to: at("00000001", 4),
      revision: stamp(9),
      newIds: { revision: [10, 11, 12] },
    } satisfies DocumentOp;
    const aliased = fixture(true);
    const independent = fixture(false);
    const pending = applied(aliased, op);
    expect(pending).toStrictEqual(applied(independent, op));
    expect(
      resolved(pending.document, pending.revisions, REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(applied(aliased, directly(op)).document);
    expect(
      resolved(pending.document, pending.revisions, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(aliased);
  });

  test("a fully covered hyperlink keeps the standing anchor inside the link", () => {
    const document = commentedDocument([
      run("a"),
      {
        type: "hyperlink",
        href: "https://example.com",
        children: [
          { type: "run", content: [{ type: "text", text: "b" }] },
          { type: "commentRangeStart", id: 40 },
          { type: "run", content: [{ type: "text", text: "c" }] },
        ],
      },
      run("d"),
      { type: "commentRangeEnd", id: 40 },
      { type: "commentReference", id: 40 },
    ]);
    const op = {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 1),
      to: at("00000001", 3),
      revision: stamp(1),
      newIds: { revision: [2, 3] },
    } satisfies DocumentOp;
    const pending = applied(document, op);
    expect(
      resolved(pending.document, pending.revisions, REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(applied(document, directly(op)).document);
    expect(
      resolved(pending.document, pending.revisions, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  test.each(["inside", "outside"] as const)(
    "a tracked deletion owns a complete comment range with its reference %s the cut",
    (referencePlacement) => {
      const reference = { type: "commentReference", id: 40 } as const;
      const document = commentedDocument([
        run("a"),
        { type: "commentRangeStart", id: 40 },
        run("b"),
        { type: "commentRangeEnd", id: 40 },
        ...(referencePlacement === "inside" ? [reference] : []),
        run("c"),
        run("d"),
        ...(referencePlacement === "outside" ? [reference] : []),
      ]);
      const op = {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: at("00000001", 0),
        to: at("00000001", 3),
        revision: stamp(9),
        newIds: { revision: [10, 11, 12] },
      } satisfies DocumentOp;
      const pending = applied(document, op);
      const direct = applied(document, directly(op)).document;
      expect(direct.package.document.comments ?? []).toEqual([]);
      expect(
        resolved(
          pending.document,
          pending.revisions,
          REVISION_DECISIONS.ACCEPT,
        ),
      ).toStrictEqual(direct);
      expect(
        resolved(
          pending.document,
          pending.revisions,
          REVISION_DECISIONS.REJECT,
        ),
      ).toStrictEqual(document);
    },
  );

  test("tracked deletion of a transparent wrapper owns the complete comment inside it", () => {
    const document = commentedDocument([
      run("a"),
      {
        type: "inlineWrapper",
        kind: "bidi",
        control: "embedding",
        content: [
          { type: "commentRangeStart", id: 40 },
          run("b"),
          { type: "commentRangeEnd", id: 40 },
          { type: "commentReference", id: 40 },
        ],
      },
      run("c"),
    ]);
    const op = {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 0),
      to: at("00000001", 3),
      revision: stamp(9),
    } satisfies DocumentOp;
    const pending = applied(document, op);
    expect(
      resolved(pending.document, pending.revisions, REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(applied(document, directly(op)).document);
    expect(
      resolved(pending.document, pending.revisions, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  test("a point comment is not exhausted without covered content", () => {
    const document = commentedDocument([{ type: "commentReference", id: 40 }]);
    document.package.document.comments![0]!.anchorKind = "point";

    expect(isCommentExhausted({ type: "document", document, id: 40 })).toBe(
      false,
    );
  });

  test("a note marker is surviving covered content for a ranged comment", () => {
    const document = commentedDocument([
      { type: "commentRangeStart", id: 40 },
      { type: "run", content: [{ type: "noteMarker", kind: "footnote" }] },
      { type: "commentRangeEnd", id: 40 },
      { type: "commentReference", id: 40 },
    ]);

    expect(isCommentExhausted({ type: "document", document, id: 40 })).toBe(
      false,
    );
  });

  // The L1 generator found an empty revision acting as a zero-width deletion
  // target. The input normalization must remove it for both operation modes.
  test.each(["insertion", "deletion", "moveFrom", "moveTo"] as const)(
    "deleting text beside an empty %s agrees after tracked acceptance",
    (type) => {
      const document = normalizeForOps(
        documentOf(
          paragraph("00000001", [
            { type, info: { id: 1, author: "A" }, content: [] },
            run("x"),
          ]),
        ),
      );
      const op = {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: { ...at("00000001", 0), zeroWidthBefore: 0 },
        to: at("00000001", 1),
        revision: stamp(2),
      } as const satisfies DocumentOp;
      const tracked = applied(document, op);
      const direct = applied(document, directly(op));
      expect(
        resolved(
          tracked.document,
          tracked.revisions,
          REVISION_DECISIONS.ACCEPT,
        ),
      ).toEqual(direct.document);
      expect(blocks(direct.document)).toEqual([paragraph("00000001", [])]);
    },
  );

  test("a tracked insertion is wrapped and accepts to the direct insertion", () => {
    const document = documentOf(paragraph("00000001", [run("Hello")]));
    const insert: DocumentOp = {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 5),
      text: " world",
      runProps: "inherit",
      newIds: { revision: [2] },
      revision: stamp(1),
    };
    const tracked = applied(document, insert);
    expect(tracked.revisions).toEqual([1]);
    expect(blocks(tracked.document)).toEqual([
      paragraph("00000001", [
        run("Hello"),
        {
          type: "insertion",
          info: { id: 1, author: "Reviewer", date: DATE },
          resolutionJoins: { before: 2, after: 0, remove: 0 },
          content: [run(" world")],
        },
      ]),
    ]);
    const direct = applied(document, directly(insert));
    expect(
      resolved(tracked.document, [1], REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(direct.document);
    expect(
      resolved(tracked.document, [1], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  test("rejecting a tracked insertion retires a comment that only covered inserted text", () => {
    const document = commentedDocument([
      run("before "),
      { type: "commentRangeStart", id: 40 },
      {
        type: "insertion",
        info: stamp(1),
        content: [run("inserted")],
      },
      { type: "commentRangeEnd", id: 40 },
      { type: "commentReference", id: 40 },
    ]);

    const rejected = resolved(document, [1], REVISION_DECISIONS.REJECT);

    expect(rejected.package.document.comments).toBeUndefined();
  });

  test("rejecting a tracked insertion keeps a comment that also covered original text", () => {
    const document = commentedDocument([
      { type: "commentRangeStart", id: 40 },
      {
        type: "insertion",
        info: stamp(1),
        content: [run("inserted ")],
      },
      run("original"),
      { type: "commentRangeEnd", id: 40 },
      { type: "commentReference", id: 40 },
    ]);

    const rejected = resolved(document, [1], REVISION_DECISIONS.REJECT);

    expect(rejected.package.document.comments).toHaveLength(1);
    expect(blocks(rejected)).toEqual([
      paragraph("00000001", [
        { type: "commentRangeStart", id: 40 },
        run("original"),
        { type: "commentRangeEnd", id: 40 },
        { type: "commentReference", id: 40 },
      ]),
    ]);
  });

  test("a tracked insertion with the same stamp joins the wrapper it follows", () => {
    const document = documentOf(paragraph("00000001", [run("Hello")]));
    const first = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 5),
      text: " wo",
      runProps: { bold: true },
      revision: stamp(1),
    });
    const second = applied(first.document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 8),
      text: "rld",
      runProps: { italic: true },
      revision: stamp(2),
    });
    expect(second.revisions).toEqual([]);
    const [only] = blocks(second.document);
    expect(
      only?.type === "paragraph" && only.content.map(({ type }) => type),
    ).toEqual(["run", "insertion"]);
    // Another date is another change.
    const later = applied(first.document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 8),
      text: "rld",
      runProps: { italic: true },
      revision: { ...stamp(2), date: "2026-05-06T07:08:10Z" },
    });
    expect(later.revisions).toEqual([2]);
  });

  test("a suggested insertion carries its suggestion and joins only that suggestion", () => {
    const document = documentOf(paragraph("00000001", [run("Hello")]));
    const typed = (
      from: Document,
      offset: number,
      id: number,
      suggestionId?: string,
    ) =>
      applied(from, {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: at("00000001", offset),
        text: "x",
        runProps: "inherit",
        revision: {
          ...stamp(id),
          ...(suggestionId === undefined ? {} : { suggestionId }),
        },
      });
    const first = typed(document, 5, 1, "s1");
    const [created] = blocks(first.document);
    const insertion =
      created?.type === "paragraph"
        ? created.content.find(({ type }) => type === "insertion")
        : undefined;
    expect(insertion?.type === "insertion" && insertion.info).toEqual({
      id: 1,
      author: "Reviewer",
      date: DATE,
      suggestionId: "s1",
    });
    // The same suggestion joins it.
    expect(typed(first.document, 6, 2, "s1").revisions).toEqual([]);
    // Another suggestion, or an ordinary tracked change, is a record of its own.
    expect(typed(first.document, 6, 2, "s2").revisions).toEqual([2]);
    expect(typed(first.document, 6, 2).revisions).toEqual([2]);
  });

  test("a tracked insertion splits another author's insertion instead of nesting in it", () => {
    const theirs: ParagraphContent = {
      type: "insertion",
      info: { id: 5, author: "Other", date: "2026-01-01T00:00:00Z" },
      content: [run("ab")],
    };
    const document = documentOf(paragraph("00000001", [theirs]));
    const tracked = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 1),
      text: "x",
      runProps: "inherit",
      newIds: { revision: [7] },
      revision: stamp(6),
    });
    const [only] = blocks(tracked.document);
    expect(only?.type === "paragraph" && only.content).toEqual([
      { ...theirs, content: [run("a")] },
      {
        type: "insertion",
        info: { id: 6, author: "Reviewer", date: DATE },
        resolutionJoins: { before: 3, after: 3, remove: 3 },
        content: [run("x")],
      },
      { ...theirs, info: { ...theirs.info, id: 7 }, content: [run("b")] },
    ]);
    expect(
      resolved(tracked.document, [6], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  // A closed insertion keeps the authored hyperlink seam through acceptance.
  test("accepting a closed insertion preserves its hyperlink seam", () => {
    const wrapper = (content: ParagraphContent[]): ParagraphContent => ({
      type: "inlineWrapper",
      kind: "bidi",
      control: "embedding",
      content,
    });
    const link = (children: ParagraphContent[]): ParagraphContent => ({
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children,
    });
    const document = documentOf(
      paragraph("00000001", [link([wrapper([run("a")])])]),
    );
    const op = {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 0),
      slice: { content: [link([wrapper([])])], openStart: 0, openEnd: 0 },
      revision: stamp(1),
    } as const satisfies DocumentOp;
    const tracked = applied(document, op);
    const direct = applied(document, directly(op));
    const accepted = resolved(
      tracked.document,
      tracked.revisions,
      REVISION_DECISIONS.ACCEPT,
    );
    const expected = [
      paragraph("00000001", [link([wrapper([])]), link([wrapper([run("a")])])]),
    ];
    expect(blocks(accepted)).toEqual(expected);
    expect(blocks(direct.document)).toStrictEqual(blocks(accepted));
  });

  test("tracked text typed inside a deletion cuts it, and content continuing the deletion is refused", () => {
    const document = documentOf(
      paragraph("00000001", [
        {
          type: "deletion",
          info: { id: 5, author: "Other" },
          content: [run("a"), run("b", { bold: true })],
        },
      ]),
    );
    expect(
      blocks(
        applied(document, {
          type: DOCUMENT_OP_TYPES.INSERT_TEXT,
          at: at("00000001", 1),
          text: "x",
          runProps: "inherit",
          revision: stamp(6),
          newIds: { revision: [7] },
        }).document,
      ),
    ).toEqual([
      paragraph("00000001", [
        {
          type: "deletion",
          info: { id: 5, author: "Other" },
          content: [run("a")],
        },
        {
          type: "insertion",
          info: { id: 6, author: "Reviewer", date: DATE },
          content: [run("x")],
          // Rejecting the insertion joins the deletion's pieces again.
          resolutionJoins: { before: 0, after: 0, remove: 1 },
        },
        {
          type: "deletion",
          info: { id: 7, author: "Other" },
          content: [run("b", { bold: true })],
        },
      ]),
    ]);
    // Content whose open ends continue the deletion lands inside it.
    expect(
      refusalOf(document, {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: at("00000001", 1),
        slice: {
          content: [
            {
              type: "deletion",
              info: { id: 5, author: "Other" },
              content: [run("x")],
            },
          ],
          openStart: 1,
          openEnd: 1,
        },
        revision: stamp(6),
      }),
    ).toBe(DOCUMENT_OP_REFUSAL_REASONS.INSIDE_TRACKED_DELETION);
  });

  test("a tracked deletion removes nothing, nests inside insertions and skips deleted text", () => {
    const control: ParagraphContent = {
      type: "inlineSdt",
      properties: { sdtType: "richText", id: 3 },
      content: [run("d")],
    };
    const document = documentOf(
      paragraph("00000001", [
        {
          type: "insertion",
          info: { id: 5, author: "Other" },
          content: [run("a")],
        },
        run("b"),
        {
          type: "deletion",
          info: { id: 6, author: "Other" },
          content: [run("c")],
        },
        control,
      ]),
    );
    const tracked = applied(document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 0),
      to: at("00000001", 4),
      newIds: { revision: [11, 12] },
      revision: stamp(10),
    });
    const info = (id: number) => ({ id, author: "Reviewer", date: DATE });
    expect(blocks(tracked.document)).toEqual([
      paragraph("00000001", [
        {
          type: "insertion",
          info: { id: 5, author: "Other" },
          content: [
            {
              type: "deletion",
              info: info(10),
              resolutionJoins: { before: 0, after: 0, remove: 0 },
              content: [run("a")],
            },
          ],
        },
        {
          type: "deletion",
          info: info(11),
          resolutionJoins: { before: 0, after: 0, remove: 0 },
          content: [run("b")],
        },
        {
          type: "deletion",
          info: { id: 6, author: "Other" },
          content: [run("c")],
        },
        {
          type: "deletion",
          info: info(12),
          resolutionJoins: { before: 0, after: 0, remove: 0 },
          content: [control],
        },
      ]),
    ]);
    expect(tracked.revisions).toEqual([10, 11, 12]);
    expect(
      resolved(tracked.document, [10, 11, 12], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    expect(
      resolved(tracked.document, [10, 11, 12, 6], REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(documentOf(paragraph("00000001", [])));
  });

  test("a tracked deletion leaves an unpaired comment anchor for the surrounding plan", () => {
    const document = documentOf(
      paragraph("00000001", [
        run("ab"),
        { type: "commentRangeStart", id: 1 },
        run("cd", { bold: true }),
        {
          type: "insertion",
          info: { id: 5, author: "Reviewer" },
          content: [run("ef")],
        },
      ]),
    );
    const range = { from: at("00000001", 1), to: at("00000001", 6) };
    expect(
      refusalOf(document, {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        ...range,
        revision: stamp(9),
      }),
    ).toBe(DOCUMENT_OP_REFUSAL_REASONS.DEPENDENT_RECORDS);
    const plan = planTrackedDeletion(document, {
      ...range,
      revision: stamp(9),
      newIds: { revision: [20, 21, 22] },
    });
    if (plan.isErr()) throw plan.error;
    // The own insertion goes directly; the rest is tracked in two pieces around the anchor.
    expect(
      plan.value.map(
        (op) => op.type === DOCUMENT_OP_TYPES.DELETE_RANGE && op.revision?.id,
      ),
    ).toEqual([undefined, 9, 22]);
    const after = applyDocumentOps(document, plan.value);
    if (after.isErr()) throw after.error;
    expect(blocks(after.value.document)).toEqual([
      paragraph("00000001", [
        run("a"),
        {
          type: "deletion",
          info: { id: 22, author: "Reviewer", date: DATE },
          resolutionJoins: { before: 2, after: 0, remove: 0 },
          content: [run("b")],
        },
        { type: "commentRangeStart", id: 1 },
        {
          type: "deletion",
          info: { id: 9, author: "Reviewer", date: DATE },
          resolutionJoins: { before: 0, after: 0, remove: 0 },
          content: [run("cd", { bold: true })],
        },
      ]),
    ]);
  });

  test("accepting deletion of a comment's whole range retires it", () => {
    const document = commentedDocument([
      { type: "commentRangeStart", id: 40 },
      run("x"),
      { type: "commentRangeEnd", id: 40 },
      { type: "commentReference", id: 40 },
      run(" remains"),
    ]);
    const deletion = {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 0),
      to: at("00000001", 1),
      revision: stamp(9),
    } as const satisfies DocumentOp;
    const tracked = applied(document, deletion);

    expect(
      resolved(tracked.document, tracked.revisions, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    const accepted = resolved(
      tracked.document,
      tracked.revisions,
      REVISION_DECISIONS.ACCEPT,
    );
    expect(accepted.package.document.comments).toBeUndefined();

    expect(blocks(accepted)).toEqual([
      paragraph("00000001", [run(" remains")]),
    ]);
  });

  test("accepting deletion keeps a range that still covers an inline object", () => {
    const document = commentedDocument([
      { type: "commentRangeStart", id: 40 },
      run("x"),
      { type: "run", content: [{ type: "drawing", data: "shape" }] },
      { type: "commentRangeEnd", id: 40 },
      { type: "commentReference", id: 40 },
    ]);
    const tracked = applied(document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 0),
      to: at("00000001", 1),
      revision: stamp(9),
    });
    const accepted = resolved(
      tracked.document,
      tracked.revisions,
      REVISION_DECISIONS.ACCEPT,
    );

    expect(accepted.package.document.comments).toHaveLength(1);
  });

  test("accepting a deleted row does not preserve an otherwise exhausted comment range", () => {
    const document = commentedDocument([
      { type: "commentRangeStart", id: 40 },
      { type: "deletion", info: stamp(9), content: [run("gone")] },
    ]);
    document.package.document.content.push(
      {
        type: "table",
        rows: [
          {
            type: "tableRow",
            structuralChange: { type: "tableRowDeletion", info: stamp(10) },
            cells: [
              {
                type: "tableCell",
                content: [paragraph("00000002", [run("removed with row")])],
              },
            ],
          },
        ],
      },
      paragraph("00000003", [
        { type: "commentRangeEnd", id: 40 },
        { type: "commentReference", id: 40 },
      ]),
    );

    const accepted = resolved(document, [9, 10], REVISION_DECISIONS.ACCEPT);

    expect(accepted.package.document.comments).toBeUndefined();
    expect(blocks(accepted)).toHaveLength(2);
  });

  test("revisionIdDemand counts the ids a tracked operation takes past its stamp", () => {
    const withChange: ParagraphContent = {
      type: "run",
      propertyChanges: [
        { type: "runPropertyChange", info: { id: 4, author: "Other" } },
      ],
      content: [{ type: "text", text: "abc" }],
    };
    const document = documentOf(paragraph("00000001", [withChange, run("de")]));
    const op: DocumentOp = {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 1),
      to: at("00000001", 4),
      revision: stamp(9),
    };
    const demand = revisionIdDemand(document, op);
    // The piece of the cut run the deletion wraps takes a new id for its property change.
    expect(demand.isOk() && demand.value).toBe(1);
    expect(refusalOf(document, op)).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.NEEDS_NEW_IDS,
    );
    expect(
      refusalOf(document, { ...op, newIds: { revision: [30] } }),
    ).toBeUndefined();
  });
});

describe("C8: tracked formatting is recorded, not applied directly", () => {
  test("a tracked run patch records each run's own formatting", () => {
    const document = documentOf(
      paragraph("00000001", [run("ab", { italic: true }), run("cd")]),
    );
    const patch: DocumentOp = {
      type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
      from: at("00000001", 1),
      to: at("00000001", 3),
      patch: { bold: true },
      newIds: { revision: [2] },
      revision: stamp(1),
    };
    const tracked = applied(document, patch);
    const info = (id: number) => ({ id, author: "Reviewer", date: DATE });
    expect(blocks(tracked.document)).toEqual([
      paragraph("00000001", [
        run("a", { italic: true }),
        {
          type: "run",
          formatting: { italic: true, bold: true },
          propertyChanges: [
            {
              type: "runPropertyChange",
              info: info(1),
              boundaryJoins: ["before"],
              previousFormatting: { italic: true },
            },
          ],
          content: [{ type: "text", text: "b" }],
        },
        {
          type: "run",
          formatting: { bold: true },
          propertyChanges: [
            {
              type: "runPropertyChange",
              info: info(2),
              boundaryJoins: ["after"],
            },
          ],
          content: [{ type: "text", text: "c" }],
        },
        run("d"),
      ]),
    ]);
    expect(tracked.revisions).toEqual([1, 2]);
    expect(
      resolved(tracked.document, [1, 2], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    const direct = applied(document, directly(patch));
    expect(
      resolved(tracked.document, [1, 2], REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(direct.document);
  });

  test("a run already carrying a property change keeps its baseline", () => {
    const earlier = {
      type: "runPropertyChange" as const,
      info: { id: 4, author: "Other" },
      previousFormatting: { italic: true },
    };
    const document = documentOf(
      paragraph("00000001", [
        {
          type: "run",
          formatting: { bold: true },
          propertyChanges: [earlier],
          content: [{ type: "text", text: "ab" }],
        },
      ]),
    );
    const tracked = applied(document, {
      type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
      from: at("00000001", 0),
      to: at("00000001", 2),
      patch: { underline: { style: "single" } },
      revision: stamp(1),
    });
    expect(tracked.revisions).toEqual([]);
    expect(blocks(tracked.document)).toEqual([
      paragraph("00000001", [
        {
          type: "run",
          formatting: { bold: true, underline: { style: "single" } },
          propertyChanges: [earlier],
          content: [{ type: "text", text: "ab" }],
        },
      ]),
    ]);
    // Rejecting the change that was there restores what it started from.
    expect(
      blocks(resolved(tracked.document, [4], REVISION_DECISIONS.REJECT)),
    ).toEqual([paragraph("00000001", [run("ab", { italic: true })])]);
  });

  test("a tracked paragraph patch records the paragraph properties, not the mark's", () => {
    const document = documentOf(
      paragraph("00000001", [run("ab")], {
        formatting: { styleId: "Heading1", runProperties: { bold: true } },
      }),
      paragraph("00000002", [run("cd")]),
    );
    const tracked = applied(document, {
      type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      patch: { alignment: "center" },
      revision: stamp(1),
    });
    const [first] = blocks(tracked.document);
    expect(first?.type === "paragraph" && first.propertyChanges).toEqual([
      {
        type: "paragraphPropertyChange",
        info: { id: 1, author: "Reviewer", date: DATE },
        previousFormatting: { styleId: "Heading1" },
        currentFormatting:
          first?.type === "paragraph" ? first.formatting : undefined,
      },
    ]);
    expect(
      resolved(tracked.document, [1], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    expect(
      refusalOf(document, {
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
        story: OP_STORIES.MAIN,
        blockId: "00000001",
        patch: { alignment: "center", runProperties: { italic: true } },
        revision: stamp(1),
      }),
    ).toBe(DOCUMENT_OP_REFUSAL_REASONS.NEEDS_NEW_IDS);
  });

  test("a mixed paragraph patch uses distinct physical records and the intent trims its id pool", () => {
    const source = paragraph("00000001", [run("ab")], {
      formatting: { styleId: "Heading1", runProperties: { bold: true } },
    });
    const document = documentOf(source);
    const intent: EditorIntent = {
      type: "formatParagraph",
      at: at("00000001", 0),
      patch: { alignment: "center", runProperties: { italic: true } },
    };
    const compiled = compileEditorIntent(document, {
      intent,
      mode: {
        type: "suggesting",
        revision: stamp(1),
        newIds: { revision: [2, 3] },
      },
    });
    if (compiled.isErr()) throw compiled.error;
    const operation = compiled.value.ops.at(0);
    if (operation?.type !== DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS)
      throw new Error("Expected the compiled formatting edit.");
    expect(operation.newIds?.revision).toEqual([2]);
    expect(revisionIdDemand(document, operation).unwrapOr(-1)).toBe(1);
    const wire = parseDocumentBatch(
      JSON.stringify({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: "mixed-format",
        actor: "reviewer",
        baseRev: 0,
        ops: compiled.value.ops,
      }),
    );
    if (wire.isErr()) throw wire.error;
    const replay = wire.value.ops.at(0);
    if (replay === undefined) throw new Error("Expected a journaled edit.");
    const tracked = applied(document, replay);
    const direct = applied(document, directly(operation));
    const marked = blocks(tracked.document).at(0);
    if (marked?.type !== "paragraph") throw new Error("Expected paragraph.");
    expect(marked.propertyChanges?.at(0)?.info.id).toBe(1);
    expect(marked.markPropertyChange).toStrictEqual({
      type: "paragraphMarkPropertyChange",
      info: stamp(2),
      previousFormatting: { runProperties: { bold: true } },
    });
    expect(tracked.revisions).toEqual([1, 2]);
    expect(
      resolved(tracked.document, [1, 2], REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(direct.document);
    expect(
      resolved(tracked.document, [1, 2], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    for (const [first, second] of [
      [1, 2],
      [2, 1],
    ] as const) {
      const separatelyRejected = resolved(
        tracked.document,
        [first],
        REVISION_DECISIONS.REJECT,
      );
      expect(
        resolved(separatelyRejected, [second], REVISION_DECISIONS.REJECT),
      ).toStrictEqual(document);
    }
  });

  const marks: ParagraphMarkFormatting[] = [
    {},
    { runProperties: { bold: true }, runInWithNext: true },
  ];
  test.each(marks)(
    "tracks a paragraph mark's run properties independently of the paragraph properties",
    (mark) => {
      const document = documentOf(
        paragraph("00000001", [run("ab")], {
          formatting: { styleId: "Heading1", ...mark },
        }),
        paragraph("00000002", [run("cd")]),
      );
      const operation = {
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
        story: OP_STORIES.MAIN,
        blockId: "00000001",
        patch: { runProperties: { italic: true }, runInWithNext: false },
      } satisfies DocumentOp;
      const direct = applied(document, operation);
      const tracked = applied(document, { ...operation, revision: stamp(1) });
      const first = blocks(tracked.document).at(0);
      if (first?.type !== "paragraph") throw new Error("Expected paragraph.");
      expect(first.markPropertyChange).toStrictEqual({
        type: "paragraphMarkPropertyChange",
        info: stamp(1),
        ...(Object.keys(mark).length === 0 ? {} : { previousFormatting: mark }),
      });
      expect(first.propertyChanges).toBeUndefined();
      expect(tracked.revisions).toEqual([1]);
      expect(
        resolved(tracked.document, [1], REVISION_DECISIONS.ACCEPT),
      ).toStrictEqual(direct.document);
      expect(
        resolved(tracked.document, [1], REVISION_DECISIONS.REJECT),
      ).toStrictEqual(document);
    },
  );
});

describe("C9: Enter and Delete record paragraph marks", () => {
  const source = paragraph(
    "00000001",
    [run("Hello"), run("World", { bold: true })],
    {
      formatting: { styleId: "Heading1" },
      textId: "77777777",
    },
  );

  test("a tracked split inside a paragraph gives the new id to the first half", () => {
    const document = documentOf(source, paragraph("00000009", [run("next")]));
    const split: DocumentOp = {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at("00000001", 5),
      newBlockId: "00000002",
      revision: stamp(1),
    };
    const tracked = applied(document, split);
    expect(blocks(tracked.document)).toEqual([
      paragraph("00000002", [run("Hello")], {
        formatting: { styleId: "Heading1" },
        pPrMark: {
          kind: "ins",
          info: { id: 1, author: "Reviewer", date: DATE },
          resolutionJoin: 0,
        },
      }),
      { ...source, content: [run("World", { bold: true })] },
      paragraph("00000009", [run("next")]),
    ]);
    const direct = applied(document, directly(split));
    expect(
      resolved(tracked.document, [1], REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(direct.document);
    expect(
      resolved(tracked.document, [1], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  test("a tracked split at the end adds a paragraph that records the source's properties", () => {
    const pending = {
      type: "paragraphPropertyChange" as const,
      info: { id: 7, author: "Other" },
      previousFormatting: { alignment: "end" as const },
    };
    const document = documentOf(
      { ...source, propertyChanges: [pending] },
      paragraph("00000009", [run("next")]),
    );
    const split: DocumentOp = {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at("00000001", 10),
      newBlockId: "00000002",
      newParagraph: {},
      revision: stamp(1),
      newIds: { revision: [2] },
    };
    const tracked = applied(document, split);
    // The new paragraph takes the pending change, which keeps the properties it started from.
    expect(blocks(tracked.document)).toEqual([
      {
        ...source,
        pPrMark: {
          kind: "ins",
          info: { id: 1, author: "Reviewer", date: DATE },
          resolutionJoin: 0,
          survivor: "first",
        },
      },
      paragraph("00000002", [], {
        propertyChanges: [
          { ...pending, info: { id: 7, author: "Reviewer", date: DATE } },
        ],
      }),
      paragraph("00000009", [run("next")]),
    ]);
    const plain = applied(
      documentOf(source, paragraph("00000009", [run("next")])),
      split,
    );
    expect(blocks(plain.document)[1]).toEqual(
      paragraph("00000002", [], {
        propertyChanges: [
          {
            type: "paragraphPropertyChange",
            info: { id: 2, author: "Reviewer", date: DATE },
            previousFormatting: { styleId: "Heading1" },
          },
        ],
      }),
    );
  });

  test("a tracked join marks the first paragraph's mark as deleted and moves nothing", () => {
    const next = paragraph("00000002", [run("World")], {
      formatting: { alignment: "end" },
    });
    const document = documentOf(source, next);
    const join: DocumentOp = {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      nextBlockId: "00000002",
      newIds: { revision: [2] },
      revision: stamp(1),
    };
    const tracked = applied(document, join);
    expect(blocks(tracked.document)).toEqual([
      {
        ...source,
        pPrMark: {
          kind: "del",
          info: { id: 1, author: "Reviewer", date: DATE },
        },
      },
      {
        ...next,
        formatting: { styleId: "Heading1" },
        propertyChanges: [
          {
            type: "paragraphPropertyChange",
            info: { id: 2, author: "Reviewer", date: DATE },
            // Decided with the join's mark deletion.
            resolvesWith: 1,
            previousFormatting: { alignment: "end" },
            currentFormatting: { styleId: "Heading1" },
          },
        ],
      },
    ]);
    const direct = applied(document, directly(join));
    expect(
      resolved(tracked.document, [1, 2], REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(direct.document);
    expect(
      resolved(tracked.document, [1, 2], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    // A mark already carrying a change is not overwritten.
    expect(refusalOf(tracked.document, { ...join, revision: stamp(3) })).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.PENDING_PARAGRAPH_MARK_DELETION,
    );
  });

  test.each([1, 2])(
    "tracked joins record an exact inline merge at depth %d",
    (depth) => {
      const content = (text: string): ParagraphContent[] =>
        depth === 1
          ? [run(text)]
          : [
              {
                type: "hyperlink",
                anchor: "Clause",
                children: [{ type: "run", content: [{ type: "text", text }] }],
              },
            ];
      const document = documentOf(
        paragraph("00000001", content("a")),
        paragraph("00000002", content("b")),
      );
      const op = {
        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
        story: OP_STORIES.MAIN,
        blockId: "00000001",
        nextBlockId: "00000002",
        depth,
        revision: stamp(1),
      } satisfies DocumentOp;
      const pending = applied(document, op);
      expect(
        resolved(
          pending.document,
          pending.revisions,
          REVISION_DECISIONS.ACCEPT,
        ),
      ).toStrictEqual(applied(document, directly(op)).document);
      expect(
        resolved(
          pending.document,
          pending.revisions,
          REVISION_DECISIONS.REJECT,
        ),
      ).toStrictEqual(document);
      expect(refusalOf(document, { ...op, depth: depth + 2 })).toBe(
        DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
      );
    },
  );

  test("accepting a join of an empty paragraph leaves the next one as it was", () => {
    const empty = paragraph(
      "00000001",
      [{ type: "bookmarkStart", id: 1, name: "_Ref" }],
      {
        formatting: { styleId: "Heading1" },
      },
    );
    const next = paragraph("00000002", [run("World")], {
      formatting: { alignment: "end" },
    });
    const document = documentOf(
      empty,
      next,
      paragraph("00000003", [run("end")]),
    );
    const tracked = applied(document, {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      nextBlockId: "00000002",
      newIds: { revision: [2] },
      revision: stamp(1),
    });
    expect(
      blocks(resolved(tracked.document, [1, 2], REVISION_DECISIONS.ACCEPT)),
    ).toEqual([
      {
        ...next,
        content: [{ type: "bookmarkStart", id: 1, name: "_Ref" }, run("World")],
      },
      paragraph("00000003", [run("end")]),
    ]);
  });

  test("a mark is never given to a paragraph that ends its container", () => {
    const document = documentOf(source);
    expect(
      refusalOf(document, {
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
        story: OP_STORIES.MAIN,
        blockId: "00000001",
        expected: { formatting: { styleId: "Heading1" } },
        review: {
          formatting: { styleId: "Heading1" },
          pPrMark: { kind: "del", info: { id: 1, author: "Reviewer" } },
        },
      }),
    ).toBe(DOCUMENT_OP_REFUSAL_REASONS.CONTAINER_FINAL_MARK);
  });

  test("resolving a deleted section break removes its section and undo restores it", () => {
    const ends = paragraph("00000001", [run("a")], {
      sectionProperties: { pageWidth: 12240 },
      pPrMark: { kind: "del", info: { id: 1, author: "Other" } },
    });
    const document = documentOf(ends, paragraph("00000002", [run("b")]));
    const accepted = resolved(document, [1], REVISION_DECISIONS.ACCEPT);
    expect(blocks(accepted).length).toBe(1);
    expect(blocks(accepted).at(0)?.sectionProperties).toBeUndefined();
    // Rejecting keeps the break, which needs no section operation.
    expect(blocks(resolved(document, [1], REVISION_DECISIONS.REJECT))).toEqual([
      paragraph("00000001", [run("a")], {
        sectionProperties: { pageWidth: 12240 },
      }),
      paragraph("00000002", [run("b")]),
    ]);
  });
});

describe("C6: a tracked split's new paragraph has exactly the direct split's fields", () => {
  test("nothing resolved is added; a property change records the source's own formatting", () => {
    const document = documentOf(
      source6(),
      paragraph("00000009", [run("next")]),
    );
    const split: DocumentOp = {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at("00000001", 3),
      newBlockId: "00000002",
      newParagraph: { formatting: { styleId: "BodyText" } },
      revision: stamp(1),
      newIds: { revision: [2] },
    };
    const tracked = blocks(applied(document, split).document);
    const direct = blocks(applied(document, directly(split)).document);
    const [trackedFirst, trackedSecond] = tracked;
    const [directFirst, directSecond] = direct;
    // The new paragraph is the first half here: it records the change and the mark.
    expect(trackedFirst).toEqual({
      ...directFirst,
      propertyChanges: [
        {
          type: "paragraphPropertyChange",
          info: { id: 1, author: "Reviewer", date: DATE },
          previousFormatting: { styleId: "Heading1", spaceBefore: 120 },
          // The properties it now has, the direct split's.
          currentFormatting:
            directFirst?.type === "paragraph"
              ? directFirst.formatting
              : undefined,
        },
      ],
      pPrMark: {
        kind: "ins",
        info: { id: 2, author: "Reviewer", date: DATE },
        resolutionJoin: 2,
      },
    });
    expect(trackedSecond).toEqual(directSecond);
  });
});

describe("a tracked split records the new half's changed paragraph mark formatting", () => {
  const pending = {
    type: "paragraphPropertyChange" as const,
    info: { id: 1, author: "Other" },
    previousFormatting: { alignment: "end" as const },
  };
  const source = (fields: Partial<Paragraph>): Paragraph =>
    paragraph("00000001", [run("abc")], {
      formatting: { styleId: "Heading1", runProperties: { bold: true } },
      ...fields,
    });
  const splitAtEnd = (formatting: Paragraph["formatting"]): SplitBlockOp => ({
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: at("00000001", 3),
    newBlockId: "00000002",
    newParagraph: { formatting },
    revision: stamp(2),
    newIds: { revision: [3] },
  });

  test("a new second half's changed mark resolves independently of an earlier paragraph property change", () => {
    for (const fields of [{}, { propertyChanges: [pending] }]) {
      const document = documentOf(
        source(fields),
        paragraph("00000009", [run("next")]),
      );
      for (const formatting of [
        { styleId: "Heading1", runProperties: { italic: true } },
        { styleId: "Heading1" },
        {
          styleId: "Heading1",
          runProperties: { bold: true },
          runInWithNext: true,
        },
      ]) {
        const operation = splitAtEnd(formatting);
        const direct = applied(document, directly(operation));
        const tracked = applied(document, operation);
        const half = blocks(tracked.document).at(1);
        if (half?.type !== "paragraph")
          throw new Error("Expected second half.");
        expect(half.markPropertyChange).toStrictEqual({
          type: "paragraphMarkPropertyChange",
          info: stamp(3),
          previousFormatting: { runProperties: { bold: true } },
        });
        expect(tracked.revisions).toEqual([2, 3]);
        expect(
          resolved(tracked.document, [2, 3], REVISION_DECISIONS.ACCEPT),
        ).toStrictEqual(direct.document);
        expect(
          resolved(tracked.document, [2, 3], REVISION_DECISIONS.REJECT),
        ).toStrictEqual(document);
      }
    }
  });

  test("a new second half records both previous property sets with distinct ids", () => {
    const document = documentOf(source({}));
    const operation = {
      ...splitAtEnd({ alignment: "center", runProperties: { italic: true } }),
      newIds: { revision: [3, 4] },
    };
    const direct = applied(document, directly(operation));
    const tracked = applied(document, operation);
    const half = blocks(tracked.document).at(1);
    if (half?.type !== "paragraph") throw new Error("Expected second half.");
    expect(half.propertyChanges?.at(0)?.info.id).toBe(3);
    expect(half.markPropertyChange?.info.id).toBe(4);
    expect(tracked.revisions).toEqual([2, 3, 4]);
    expect(
      resolved(tracked.document, [2, 3, 4], REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(direct.document);
    expect(
      resolved(tracked.document, [2, 3, 4], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  test("a new first half's mark owns its authored run properties", () => {
    const document = documentOf(source({}));
    const operation = {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at("00000001", 1),
      newBlockId: "00000002",
      newHalf: "first",
      newParagraph: {
        formatting: { alignment: "center", runInWithNext: true },
      },
      revision: stamp(2),
      newIds: { revision: [3] },
    } satisfies DocumentOp;
    const direct = applied(document, directly(operation));
    const tracked = applied(document, operation);
    const half = blocks(tracked.document).at(0);
    if (half?.type !== "paragraph") throw new Error("Expected first half.");
    expect(half.pPrMark?.info.id).toBe(3);
    expect(half.propertyChanges?.at(0)?.info.id).toBe(2);
    expect(half.markPropertyChange).toBeUndefined();
    expect(
      resolved(tracked.document, [2, 3], REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(direct.document);
    expect(
      resolved(tracked.document, [2, 3], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  test("rejecting a split with the same mark run properties gives the paragraph back", () => {
    for (const fields of [{}, { propertyChanges: [pending] }]) {
      const original = source(fields);
      const document = documentOf(
        original,
        paragraph("00000009", [run("next")]),
      );
      const split = applied(
        document,
        splitAtEnd({ styleId: "Heading1", runProperties: { bold: true } }),
      );
      const [rejected, next] = blocks(
        resolved(split.document, split.revisions, REVISION_DECISIONS.REJECT),
      );
      // The paragraph comes back under its own id, with the mark the new
      // half held.
      expect(rejected).toEqual(original);
      expect(next).toEqual(paragraph("00000009", [run("next")]));
    }
  });
});

const source6 = (): Paragraph =>
  paragraph("00000001", [run("abcdef")], {
    formatting: {
      styleId: "Heading1",
      spaceBefore: 120,
      runProperties: { bold: true },
    },
  });

describe("C5: undoing a tracked split after a later edit never drops a mark silently", () => {
  const original = paragraph("00000001", [run("HelloWorld")], {
    pPrMark: { kind: "del", info: { id: 5, author: "Other" } },
  });
  const document = documentOf(original, paragraph("00000009", [run("next")]));
  const split: DocumentOp = {
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: at("00000001", 5),
    newBlockId: "00000002",
    revision: stamp(1),
  };
  const format: DocumentOp = {
    type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    patch: { alignment: "center" },
  };

  test("undoing in reverse order restores exactly", () => {
    const first = applied(document, split);
    const second = applied(first.document, format);
    const undone = applyDocumentOps(second.document, [
      ...second.inverse,
      ...first.inverse,
    ]);
    if (undone.isErr()) throw undone.error;
    expect(undone.value.document).toStrictEqual(document);
  });

  test("undoing the split alone after an edit its join would drop is refused as stale", () => {
    const first = applied(document, split);
    const second = applied(first.document, format);
    const undone = applyDocumentOps(second.document, first.inverse);
    expect(undone.isErr() && undone.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  });

  test("undoing the split alone after an edit of its text keeps the edit and the mark", () => {
    const first = applied(document, split);
    const typed = applied(first.document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 5),
      text: "!",
      runProps: "inherit",
    });
    const undone = applyDocumentOps(typed.document, first.inverse);
    if (undone.isErr()) throw undone.error;
    expect(blocks(undone.value.document)).toEqual([
      { ...original, content: [run("HelloWorld!")] },
      paragraph("00000009", [run("next")]),
    ]);
  });

  test("undoing a tracked edit after its paragraph's mark was resolved is refused as stale", () => {
    const first = applied(document, split);
    // The first half is the new paragraph, which carries the inserted mark.
    const formatted = applied(first.document, {
      ...format,
      blockId: "00000002",
      revision: stamp(3),
    });
    const accepted = resolved(
      formatted.document,
      [1],
      REVISION_DECISIONS.ACCEPT,
    );
    const undone = applyDocumentOps(accepted, formatted.inverse);
    expect(undone.isErr() && undone.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  });
});

describe("an empty content control is content: resolution never merges it away", () => {
  const control = (
    id: number,
    content: ParagraphContent[],
  ): ParagraphContent => ({
    type: "inlineSdt",
    properties: { sdtType: "richText", id, tag: "clause" },
    content,
  });

  test("a tracked deletion records an empty control on its own", () => {
    const document = documentOf(
      paragraph("00000001", [control(1, []), run("text")]),
    );
    const op = {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: { ...at("00000001", 0), zeroWidthBefore: 0 },
      to: { ...at("00000001", 0), zeroWidthBefore: 1 },
      revision: stamp(3),
    } satisfies DocumentOp;
    const pending = applied(document, op);
    expect(pending.revisions).toEqual([3]);
    expect(
      resolved(pending.document, pending.revisions, REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(applied(document, directly(op)).document);
    expect(
      resolved(pending.document, pending.revisions, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  test("rejecting a tracked deletion keeps an empty control beside an alike one", () => {
    const document = documentOf(
      paragraph("00000001", [control(1, []), control(2, [run("ab")])]),
      paragraph("00000009", [run("next")]),
    );
    const op = {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: { ...at("00000001", 0), zeroWidthBefore: 0 },
      to: at("00000001", 1),
      revision: stamp(1),
      newIds: { revision: [2] },
    } as const satisfies DocumentOp;
    const tracked = applied(document, op);
    expect(
      resolved(tracked.document, tracked.revisions, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    expect(
      resolved(tracked.document, tracked.revisions, REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(applied(document, directly(op)).document);
  });

  test("rejecting a tracked split keeps an empty control that ends the first half", () => {
    const document = documentOf(
      paragraph("00000001", [control(1, []), control(2, [run("a")])]),
      paragraph("00000009", [run("next")]),
    );
    const tracked = applied(document, {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: { ...at("00000001", 0), zeroWidthBefore: 1 },
      newBlockId: "00000002",
      revision: stamp(1),
    });
    expect(
      resolved(tracked.document, tracked.revisions, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  test("a piece of a cut control that resolution empties still goes back into it", () => {
    const document = documentOf(
      paragraph("00000001", [control(1, [run("a")])]),
      paragraph("00000009", [run("next")]),
    );
    const typed = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 0),
      text: "x",
      runProps: {},
      revision: stamp(1),
    });
    // The field goes between the control's two pieces, the first holding only the insertion.
    const field = applied(typed.document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 1),
      slice: {
        content: [
          {
            type: "simpleField",
            instruction: "PAGE",
            fieldType: "PAGE",
            content: [{ type: "run", content: [{ type: "text", text: "3" }] }],
          },
        ],
        openStart: 0,
        openEnd: 0,
      },
      revision: { ...stamp(2), date: "2026-05-06T07:08:10Z" },
      newIds: { control: [7] },
    });
    const ids = [...typed.revisions, ...field.revisions];
    expect(
      resolved(field.document, ids, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  // Two alike containers a resolution merges meet inside too; a piece there
  // is folded back only if the resolution emptied it.
  test("an emptied piece inside merged containers goes back into its neighbour", () => {
    const nested = (content: ParagraphContent[]): ParagraphContent =>
      control(1, [control(2, content)]);
    const document = documentOf(
      paragraph("00000001", [nested([run("ab")])]),
      paragraph("00000009", [run("next")]),
    );
    const typed = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 1),
      text: "x",
      runProps: {},
      revision: stamp(1),
    });
    // Split on each side of the insertion: in the middle paragraph the inner
    // control's piece holds only it, inside a piece of the outer control, so
    // rejecting empties the inner piece, not the paragraph's first record.
    const first = applied(typed.document, {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at("00000001", 1),
      newBlockId: "00000002",
      revision: stamp(2),
      newIds: { control: [7, 17] },
    });
    const second = applied(first.document, {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at("00000001", 1),
      newBlockId: "00000003",
      revision: stamp(3),
      newIds: { control: [8, 18] },
    });
    const ids = [...typed.revisions, ...first.revisions, ...second.revisions];
    expect(
      resolved(second.document, ids, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
  });

  // The L3 generator accepted a deletion that emptied one piece of a cut
  // wrapper before the insertion cutting it was resolved: kept, the empty
  // piece later met the other one and stayed beside it, where accepting
  // everything at once folded it in. Accepting leaves no record it empties.
  test("accepting in turn and at once agree on a piece an acceptance empties", () => {
    const wrapper = (content: ParagraphContent[]): ParagraphContent => ({
      type: "inlineWrapper",
      kind: "bidi",
      control: "embedding",
      content,
    });
    const later = (id: number, second: number): RevisionStamp => ({
      ...stamp(id),
      date: `2026-05-06T07:08:${String(second).padStart(2, "0")}Z`,
    });
    const document = documentOf(paragraph("00000001", [wrapper([run("ab")])]));
    const deleted = applied(document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 0),
      to: at("00000001", 1),
      revision: later(1, 10),
    });
    // A closed slice cuts the wrapper: its first piece holds only the deletion.
    const inserted = applied(deleted.document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 1),
      slice: { content: [run("x")], openStart: 0, openEnd: 0 },
      revision: later(2, 11),
    });
    const removed = applied(inserted.document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 1),
      to: at("00000001", 2),
      revision: later(3, 12),
    });
    expect(blocks(removed.document)).toEqual([
      paragraph("00000001", [
        wrapper([
          {
            type: "deletion",
            info: later(1, 10),
            resolutionJoins: { before: 0, after: 2, remove: 0 },
            content: [run("a")],
          },
        ]),
        {
          type: "insertion",
          info: later(2, 11),
          resolutionJoins: { before: 0, after: 0, remove: 1 },
          content: [
            {
              type: "deletion",
              info: later(3, 12),
              resolutionJoins: { before: 0, after: 0, remove: 0 },
              content: [run("x")],
            },
          ],
        },
        wrapper([run("b")]),
      ]),
    ]);
    const runs = [deleted.revisions, inserted.revisions, removed.revisions];
    const atOnce = resolved(
      removed.document,
      runs.flat(),
      REVISION_DECISIONS.ACCEPT,
    );
    let inTurn = removed.document;
    for (const ids of runs)
      inTurn = resolved(inTurn, ids, REVISION_DECISIONS.ACCEPT);
    expect(blocks(atOnce)).toEqual([
      paragraph("00000001", [wrapper([run("b")])]),
    ]);
    expect(inTurn).toStrictEqual(atOnce);
  });

  // The L3 generator pasted a slice open at its start inside a control: the
  // pasted content went into the control's first piece, the rest of the
  // control into a new piece after it. Rejecting emptied the first piece with
  // no change resolved between the two, so it stayed beside the other.
  test("rejecting a paste that cut a control gives the control back", () => {
    const document = documentOf(
      paragraph("00000001", [control(1, [run("ab")])]),
      paragraph("00000009", [run("next")]),
    );
    const typed = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 0),
      text: "xx",
      runProps: {},
      revision: stamp(1),
    });
    // Pasted inside the typed insertion, the slice open at its start.
    const typing = {
      type: "insertion",
      info: stamp(1),
      content: [run("y")],
    } as const;
    const pasted = applied(typed.document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 1),
      slice: { content: [control(1, [typing])], openStart: 4, openEnd: 0 },
      revision: { ...stamp(2), date: "2026-05-06T07:08:10Z" },
      newIds: { revision: [3], control: [7] },
    });
    const typing3 = {
      ...typing,
      resolutionJoins: { before: 0, after: 2, remove: 0 },
      info: stamp(3),
      content: [run("x")],
    };
    expect(blocks(pasted.document)).toEqual([
      paragraph("00000001", [
        control(1, [
          {
            ...typing,
            resolutionJoins: { before: 0, after: 2, remove: 0 },
            content: [run("x")],
          },
          {
            ...typing,
            resolutionJoins: { before: 3, after: 0, remove: 3 },
            info: { ...stamp(2), date: "2026-05-06T07:08:10Z" },
          },
        ]),
        control(7, [typing3, run("ab")]),
      ]),
      paragraph("00000009", [run("next")]),
    ]);
    // The typing is revision 1 and the piece of it the paste cut off, 3.
    const typings = [...typed.revisions, 3];
    const ids = [...typings, ...pasted.revisions];
    expect(
      resolved(pasted.document, ids, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    let inTurn = pasted.document;
    for (const turn of [pasted.revisions, typings]) {
      inTurn = resolved(inTurn, turn, REVISION_DECISIONS.REJECT);
    }
    expect(inTurn).toStrictEqual(document);
  });

  // A container a resolution empties meets its neighbours whatever its kind,
  // however deep the emptied piece sits at the edge, and whichever of two
  // pieces empties first.
  describe("pieces of any container a rejection empties go back together", () => {
    const wrapper = (content: ParagraphContent[]): ParagraphContent => ({
      type: "inlineWrapper",
      kind: "bidi",
      control: "embedding",
      content,
    });
    const link = (children: ParagraphContent[]): ParagraphContent => ({
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children,
    });
    const inserted = (id: number, text: string): ParagraphContent => ({
      type: "insertion",
      info: stamp(id),
      content: [run(text)],
    });
    const kinds: [
      string,
      (id: number, content: ParagraphContent[]) => ParagraphContent,
    ][] = [
      ["a content control", control],
      ["a bidi wrapper", (_, content) => wrapper(content)],
      [
        "a hyperlink holding a bidi wrapper",
        (_, content) => link([wrapper(content)]),
      ],
    ];
    for (const [name, piece] of kinds) {
      test(name, () => {
        const withNext = (content: ParagraphContent[]): Document =>
          documentOf(
            paragraph("00000001", content),
            paragraph("00000009", [run("next")]),
          );
        const cut = withNext([
          piece(1, [inserted(1, "x")]),
          piece(7, [run("ab")]),
        ]);
        expect(resolved(cut, [1], REVISION_DECISIONS.REJECT)).toStrictEqual(
          withNext([piece(1, [run("ab")])]),
        );
        // Both pieces emptied, at once or one after the other, leave one.
        const both = withNext([
          piece(1, [inserted(1, "x")]),
          piece(7, [inserted(2, "ab")]),
        ]);
        const one = withNext([piece(1, [])]);
        expect(resolved(both, [1, 2], REVISION_DECISIONS.REJECT)).toStrictEqual(
          one,
        );
        for (const order of [
          [1, 2],
          [2, 1],
        ]) {
          let inTurn = both;
          for (const id of order)
            inTurn = resolved(inTurn, [id], REVISION_DECISIONS.REJECT);
          expect(inTurn).toStrictEqual(one);
        }
      });
    }
  });
});

describe("section-aware tracked editor joins", () => {
  // An added mark's section break never stood in the original: rejecting the
  // mark takes the section with it, and accepting keeps both.
  test("rejecting an added boundary after a table takes its section with it", () => {
    const properties = { pageWidth: 10_000 };
    const document = documentOf(
      table("cell"),
      paragraph("00000001", [run("before")], {
        sectionProperties: properties,
        pPrMark: { kind: "ins", info: stamp(1) },
      }),
      paragraph("00000002", [run("after")]),
    );

    expect(resolved(document, [1], REVISION_DECISIONS.REJECT)).toEqual(
      documentOf(table("cell"), paragraph("00000002", [run("beforeafter")])),
    );
    expect(resolved(document, [1], REVISION_DECISIONS.ACCEPT)).toEqual(
      documentOf(
        table("cell"),
        paragraph("00000001", [run("before")], {
          sectionProperties: properties,
        }),
        paragraph("00000002", [run("after")]),
      ),
    );
  });

  test("rejecting an empty added boundary takes its section with it", () => {
    const properties = { pageWidth: 10_000 };
    const document = documentOf(
      paragraph("00000001", [run("before")]),
      paragraph("00000002", [], {
        sectionProperties: properties,
        pPrMark: { kind: "ins", info: stamp(1) },
      }),
      paragraph("00000003", [run("after")]),
    );

    expect(resolved(document, [1], REVISION_DECISIONS.REJECT)).toEqual(
      documentOf(
        paragraph("00000001", [run("before")]),
        paragraph("00000003", [run("after")]),
      ),
    );
  });

  test("rejecting an added boundary beside a section keeps only the existing section", () => {
    const first = { pageWidth: 10_000 };
    const second = { pageWidth: 12_000 };
    const document = documentOf(
      paragraph("00000001", [run("before")], { sectionProperties: first }),
      paragraph("00000002", [], {
        sectionProperties: second,
        pPrMark: { kind: "ins", info: stamp(1) },
      }),
      paragraph("00000003", [run("after")]),
    );

    expect(resolved(document, [1], REVISION_DECISIONS.REJECT)).toEqual(
      documentOf(
        paragraph("00000001", [run("before")], { sectionProperties: first }),
        paragraph("00000003", [run("after")]),
      ),
    );
  });

  test("rejecting an empty added boundary between tables takes it and its section away", () => {
    const properties = { pageWidth: 10_000 };
    const second: Table = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [paragraph("10000002", [run("second")])],
            },
          ],
        },
      ],
    };
    const document = documentOf(
      table("first"),
      paragraph("00000001", [], {
        sectionProperties: properties,
        pPrMark: { kind: "ins", info: stamp(1) },
      }),
      second,
      paragraph("00000002", [run("after")]),
    );

    expect(resolved(document, [1], REVISION_DECISIONS.REJECT)).toEqual(
      documentOf(table("first"), second, paragraph("00000002", [run("after")])),
    );
  });

  test("rejecting an added boundary that ends its story takes its section where the paragraph stays", () => {
    const properties = { pageWidth: 10_000 };
    const document = documentOf(
      paragraph("00000001", [run("before")]),
      paragraph("00000002", [run("after")], {
        sectionProperties: properties,
        pPrMark: { kind: "ins", info: stamp(1) },
      }),
    );

    expect(resolved(document, [1], REVISION_DECISIONS.REJECT)).toEqual(
      documentOf(
        paragraph("00000001", [run("before")]),
        paragraph("00000002", [run("after")]),
      ),
    );
  });

  test("explicit section removal is tracked until resolution and every inverse preserves both sections", () => {
    const document = documentOf(
      paragraph("00000001", [run("a")], {
        sectionProperties: { pageWidth: 10000 },
      }),
      paragraph("00000002", [run("b")], {
        sectionProperties: { pageWidth: 12000 },
      }),
      paragraph("00000003", [run("c")]),
    );
    const content = document.package.document.content;
    document.package.document.finalSectionProperties = { pageWidth: 14000 };
    document.package.document.sections = [
      {
        properties: { pageWidth: 10000 },
        content: content.slice(0, 1),
        headers: new Map(),
      },
      {
        properties: { pageWidth: 12000 },
        content: content.slice(1, 2),
        footers: new Map(),
      },
      { properties: { pageWidth: 14000 }, content: content.slice(2) },
    ] satisfies Section[];
    const join = {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      nextBlockId: "00000002",
      sectionBoundary: "remove",
    } as const satisfies DocumentOp;
    const direct = applied(document, join);
    const tracked = applied(document, {
      ...join,
      revision: stamp(1),
      newIds: { revision: [2, 3] },
    });
    expect(blocks(tracked.document).at(0)?.sectionProperties).toEqual({
      pageWidth: 10000,
    });
    expect(
      blocks(resolved(tracked.document, [1, 2, 3], REVISION_DECISIONS.ACCEPT)),
    ).toStrictEqual(blocks(direct.document));
    expect(
      blocks(resolved(tracked.document, [1, 2, 3], REVISION_DECISIONS.REJECT)),
    ).toEqual(blocks(document));
  });
});

test("tracked paragraph patches and joins keep one pending property review and its baseline", () => {
  for (const alignment of ["left", "center", "end"] as const) {
    const pending = {
      type: "paragraphPropertyChange" as const,
      info: {
        id: 7,
        author: "Other",
        date: "2026-01-01T00:00:00Z",
        initials: "OA",
        rsid: "00000001",
        utcDate: { attribute: "w16du:dateUtc", value: "2026-01-01T00:00:00Z" },
      },
      previousFormatting: { alignment: "start" as const },
    };
    let document = documentOf(
      paragraph("00000001", [run("first")], {
        formatting: { styleId: "Heading1" },
      }),
      paragraph("00000002", [run("second")], {
        formatting: { alignment },
        propertyChanges: [pending],
      }),
    );
    for (const nextAlignment of ["center", "right", "end"] as const) {
      const previous = blocks(document).at(1);
      const patch = applied(document, {
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
        story: OP_STORIES.MAIN,
        blockId: "00000002",
        patch: { alignment: nextAlignment },
        revision: stamp(1),
      });
      expect(patch.revisions).toEqual([]);
      if (
        previous?.type === "paragraph" &&
        previous.formatting?.alignment !== nextAlignment &&
        previous.propertyChanges?.at(0)?.info.author === "Other"
      ) {
        const patched = blocks(patch.document).at(1);
        expect(
          patched?.type === "paragraph" && patched.propertyChanges,
        ).toEqual([
          {
            ...pending,
            info: { id: 7, author: "Reviewer", date: DATE, rsid: "00000001" },
            currentFormatting:
              patched?.type === "paragraph" ? patched.formatting : undefined,
          },
        ]);
      }
      document = patch.document;
    }
    const joined = applied(document, {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      nextBlockId: "00000002",
      revision: stamp(1),
      newIds: { revision: [2] },
    });
    expect(joined.revisions).not.toContain(7);
    const survivor = blocks(joined.document).at(1);
    expect(survivor?.type === "paragraph" && survivor.propertyChanges).toEqual([
      {
        ...pending,
        info: { id: 7, author: "Reviewer", date: DATE, rsid: "00000001" },
        currentFormatting: { styleId: "Heading1" },
      },
    ]);
    expect(survivor?.type === "paragraph" && survivor.formatting).toEqual({
      styleId: "Heading1",
    });
    const rejected = resolved(joined.document, [7], REVISION_DECISIONS.REJECT);
    const restoredBaseline = blocks(rejected).at(1);
    expect(
      restoredBaseline?.type === "paragraph" && restoredBaseline.formatting,
    ).toEqual({
      alignment: "start",
    });
  }
});

test("a new first split half records its own review without moving the surviving half's pending id", () => {
  const pending = {
    type: "paragraphPropertyChange" as const,
    info: { id: 7, author: "Original author" },
    previousFormatting: { alignment: "start" as const },
  };
  const original = documentOf(
    paragraph("00000001", [run("alpha")], {
      formatting: { alignment: "center" },
      propertyChanges: [pending],
    }),
  );
  const split = applied(original, {
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: at("00000001", 2),
    newBlockId: "00000002",
    newParagraph: { formatting: { alignment: "end" } },
    revision: stamp(1),
    newIds: { revision: [2, 3] },
  });
  const first = blocks(split.document).at(0);
  const second = blocks(split.document).at(1);
  expect(first?.type === "paragraph" && first.propertyChanges).toEqual([
    {
      type: "paragraphPropertyChange",
      info: { id: 1, author: "Reviewer", date: DATE },
      previousFormatting: { alignment: "center" },
      currentFormatting:
        first?.type === "paragraph" ? first.formatting : undefined,
    },
  ]);
  expect(second?.type === "paragraph" && second.propertyChanges).toEqual([
    pending,
  ]);
});

describe("whole-document revision rejection", () => {
  test("preserves an unchanged follower in a cell after removing a nested note reference", () => {
    const sectionProperties = { pageWidth: 11906 };
    const first = paragraph(
      "00000001",
      [
        {
          type: "insertion",
          info: { id: 1, author: "A" },
          content: [
            {
              type: "hyperlink",
              rId: "rId9",
              href: "https://example.org",
              children: [
                { type: "run", content: [{ type: "footnoteRef", id: 2 }] },
              ],
            },
          ],
        },
      ],
      {
        propertyChanges: [
          {
            type: "paragraphPropertyChange",
            info: { id: 2, author: "A" },
            previousFormatting: { alignment: "end" },
          },
        ],
        sectionProperties,
      },
    );
    const inserted = paragraph("00000002", [], {
      pPrMark: { kind: "ins", info: { id: 3, author: "A" } },
    });
    const follower = paragraph("00000003", []);
    const cellTable = {
      type: "table",
      columnWidths: [2400, 2400],
      rows: [
        {
          type: "tableRow",
          cells: [{ type: "tableCell", content: [inserted, follower] }],
          preservedAttributes: [
            {
              namespace:
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
              name: "rsidTr",
              value: "00ABCDEF",
            },
          ],
        },
      ],
    } as const;
    const finalSectionProperties = { pageWidth: 12240, pageHeight: 15840 };
    const document: Document = {
      package: {
        document: {
          content: [first, cellTable],
          sections: [
            { properties: sectionProperties, content: [first] },
            { properties: finalSectionProperties, content: [cellTable] },
          ],
          finalSectionProperties,
          comments: [
            { id: 7, author: "A", content: [paragraph("7FFFFFF0", [])] },
          ],
        },
        footnotes: [
          { type: "footnote", id: 2, content: [paragraph("7FFFFFF1", [])] },
        ],
        settings: { defaultTabStop: 720 },
        properties: { title: "synthetic" },
      },
      warnings: ["kept"],
    };

    const result = applied(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [1, 2, 3],
      decision: REVISION_DECISIONS.REJECT,
    });
    const remaining = result.document.package.document.content[1];
    expect(remaining?.type).toBe("table");
    if (remaining?.type !== "table") throw new Error("The table must remain.");

    expect(remaining.rows[0]?.cells[0]?.content[0]).toBe(follower);
    expect(result.touched.modified).not.toContain("00000003");
    expect(result.document.package.footnotes).toBeUndefined();
  });
});

describe("a note referenced from inside a field's result", () => {
  const referenceField = (id: number): ParagraphContent => ({
    type: "simpleField",
    instruction: "PAGE",
    fieldType: "PAGE",
    content: [{ type: "run", content: [{ type: "footnoteRef", id }] }],
  });
  const withNote = (content: ParagraphContent[]): Document => ({
    package: {
      document: {
        content: [
          paragraph("00000001", [run("Body.")]),
          paragraph("00000002", content),
          paragraph("00000003", [run("After.")]),
        ],
      },
      footnotes: [
        {
          type: "footnote",
          id: 37,
          content: [paragraph("7FFFFFF1", [run("Note text.")])],
        },
      ],
    },
  });
  const resolveAll = (
    document: Document,
    revisionIds: number[],
    decision: RevisionDecision,
  ): Document =>
    applied(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds,
      decision,
    }).document;

  test("goes with the field when rejecting the insertion removes it", () => {
    const document = withNote([
      run("See "),
      {
        type: "insertion",
        info: { id: 91, author: "A" },
        content: [referenceField(37)],
      },
    ]);
    const result = resolveAll(document, [91], REVISION_DECISIONS.REJECT);
    expect(result.package.footnotes).toBeUndefined();
  });

  test("goes with the field when accepting the deletion removes it", () => {
    const document = withNote([
      run("See "),
      {
        type: "deletion",
        info: { id: 92, author: "A" },
        content: [referenceField(37)],
      },
    ]);
    const result = resolveAll(document, [92], REVISION_DECISIONS.ACCEPT);
    expect(result.package.footnotes ?? []).toEqual([]);
  });

  test("stays while a field's result elsewhere still references it", () => {
    const document = withNote([
      referenceField(37),
      {
        type: "insertion",
        info: { id: 93, author: "A" },
        content: [{ type: "run", content: [{ type: "footnoteRef", id: 37 }] }],
      },
    ]);
    const result = resolveAll(document, [93], REVISION_DECISIONS.REJECT);
    expect(result.package.footnotes?.map(({ id }) => id)).toEqual([37]);
  });

  test("a walk that keeps fields whole keeps the note", () => {
    // The test-only break: note references are read as a field's atom, so
    // the reference inside the removed field's result is never seen.
    const original = { ...leavesModule };
    mock.module("../leaves", () => ({
      ...original,
      nestedRecords: original.childNodes,
    }));
    try {
      const document = withNote([
        run("See "),
        {
          type: "insertion",
          info: { id: 91, author: "A" },
          content: [referenceField(37)],
        },
      ]);
      const result = resolveAll(document, [91], REVISION_DECISIONS.REJECT);
      expect(result.package.footnotes?.map(({ id }) => id)).toEqual([37]);
    } finally {
      mock.module("../leaves", () => original);
    }
  });
});

describe("rejecting a split whose first half kept the paragraph's identity", () => {
  const splitAtEnd = (blockId: string): DocumentOp => ({
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: at(blockId, 3),
    newBlockId: "00000002",
    revision: stamp(2),
    newIds: { revision: [3] },
  });
  const next = paragraph("00000009", [run("next")]);

  test("gives the paragraph back with the mark it already had pending", () => {
    const pending = paragraph("00000001", [run("abc")], {
      pPrMark: { kind: "ins", info: stamp(1, "Other") },
    });
    const document = documentOf(pending, next);
    const split = applied(document, splitAtEnd("00000001"));
    expect(
      resolved(split.document, split.revisions, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    // The mark that was pending resolves as before the split.
    const rejectedSplit = resolved(
      split.document,
      split.revisions,
      REVISION_DECISIONS.REJECT,
    );
    expect(
      resolved(rejectedSplit, [1], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(resolved(document, [1], REVISION_DECISIONS.REJECT));
  });

  test("gives back the section break the paragraph ends", () => {
    const ends = paragraph("00000001", [run("abc")], {
      sectionProperties: { pageWidth: 11906 },
    });
    const document = documentOf(ends, next);
    const split = applied(document, splitAtEnd("00000001"));
    expect(
      resolved(split.document, split.revisions, REVISION_DECISIONS.REJECT),
    ).toStrictEqual(document);
    // Typed into after the split, each review still resolves on its own.
    const typed = applied(split.document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 3),
      text: "x",
      runProps: "inherit",
      revision: stamp(4),
      newIds: { revision: [5] },
    });
    const all = [...split.revisions, ...typed.revisions];
    const atOnce = resolved(typed.document, all, REVISION_DECISIONS.REJECT);
    const inTurn = resolved(
      resolved(typed.document, typed.revisions, REVISION_DECISIONS.REJECT),
      split.revisions,
      REVISION_DECISIONS.REJECT,
    );
    expect(atOnce).toStrictEqual(document);
    expect(inTurn).toStrictEqual(document);
  });
});

describe("revision boundaries across links and tables", () => {
  const textRun = (
    text: string,
  ): Extract<ParagraphContent, { type: "run" }> => ({
    type: "run",
    content: [{ type: "text", text }],
  });
  const link = (
    children: Extract<ParagraphContent, { type: "hyperlink" }>["children"],
  ): ParagraphContent => ({
    type: "hyperlink",
    rId: "rId9",
    href: "https://example.org",
    children,
  });

  test("rejecting two bookmarks split across a later insertion keeps them together inside the link in every order", () => {
    const document = documentOf(
      paragraph("00000001", [
        { type: "commentReference", id: 7 },
        link([{ type: "run", content: [{ type: "tab" }] }]),
      ]),
    );
    document.package.document.comments = [
      { id: 7, author: "A", content: [paragraph("7FFFFFF0", [])] },
    ];
    const first = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 1),
      text: "xx",
      runProps: "inherit",
      revision: { ...stamp(10), date: "2026-03-04T05:00:01Z" },
      newIds: { revision: [11] },
    });
    const second = applied(first.document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 2),
      slice: {
        content: [
          { type: "bookmarkEnd", id: 28 },
          { type: "bookmarkEnd", id: 21 },
        ],
        openStart: 0,
        openEnd: 0,
      },
      revision: { ...stamp(20), date: "2026-03-04T05:00:02Z" },
      newIds: { revision: [21, 22] },
    });
    const third = applied(second.document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 2),
      text: "y",
      runProps: "inherit",
      revision: { ...stamp(30), date: "2026-03-04T05:00:03Z" },
      newIds: { revision: [31] },
    });
    const groups = [[10, 21], [20], [30]];
    const atOnce = resolved(
      third.document,
      groups.flat(),
      REVISION_DECISIONS.REJECT,
    );
    for (const order of [
      [0, 1, 2],
      [0, 2, 1],
      [1, 0, 2],
      [1, 2, 0],
      [2, 0, 1],
      [2, 1, 0],
    ]) {
      let current = third.document;
      for (const index of order) {
        current = resolved(current, groups[index]!, REVISION_DECISIONS.REJECT);
      }
      expect(current).toStrictEqual(atOnce);
    }
  });

  test("rejecting a move boundary cutting a deletion between sibling links keeps both links separate in every order", () => {
    const document = documentOf(
      paragraph("00000001", [link([textRun("a")]), link([textRun("a")])]),
    );
    const deleted = applied(document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 0),
      to: at("00000001", 2),
      revision: stamp(10),
      newIds: { revision: [11] },
    });
    const moved = applied(deleted.document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 1),
      slice: {
        content: [
          { type: "moveToRangeStart", id: 1, name: "move1", author: "A" },
        ],
        openStart: 0,
        openEnd: 0,
      },
      revision: stamp(20),
      newIds: { revision: [21, 22] },
    });
    const groups = [[10, 11, 21, 22], [20]];
    const atOnce = resolved(
      moved.document,
      groups.flat(),
      REVISION_DECISIONS.REJECT,
    );
    const delFirst = resolved(
      resolved(moved.document, groups[0]!, REVISION_DECISIONS.REJECT),
      groups[1]!,
      REVISION_DECISIONS.REJECT,
    );
    const moveFirst = resolved(
      resolved(moved.document, groups[1]!, REVISION_DECISIONS.REJECT),
      groups[0]!,
      REVISION_DECISIONS.REJECT,
    );
    expect(delFirst).toStrictEqual(atOnce);
    expect(moveFirst).toStrictEqual(atOnce);
  });

  test("rejecting a source inserted paragraph mark and a link bookmark before a table keeps the empty wrapper in every order", () => {
    const wrapper: ParagraphContent = {
      type: "inlineWrapper",
      kind: "bidi",
      control: "embedding",
      content: [],
    };
    const document = documentOf(
      {
        ...paragraph("00000001", [
          { type: "bookmarkStart", id: 5, name: "_B5" },
          wrapper,
        ]),
        pPrMark: { kind: "ins", info: { id: 1, author: "A" } },
      },
      {
        type: "table",
        columnWidths: [2400],
        rows: [
          {
            type: "tableRow",
            cells: [
              { type: "tableCell", content: [paragraph("00000002", [])] },
            ],
          },
        ],
      },
      paragraph("00000003", []),
    );
    const inserted = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 0),
      slice: {
        content: [link([{ type: "bookmarkStart", id: 1, name: "_B1" }])],
        openStart: 0,
        openEnd: 0,
      },
      revision: stamp(10),
      newIds: { revision: [11] },
    });
    const atOnce = resolved(
      inserted.document,
      [1, ...inserted.revisions],
      REVISION_DECISIONS.REJECT,
    );
    const sourceFirst = resolved(
      resolved(inserted.document, [1], REVISION_DECISIONS.REJECT),
      inserted.revisions,
      REVISION_DECISIONS.REJECT,
    );
    const editFirst = resolved(
      resolved(
        inserted.document,
        inserted.revisions,
        REVISION_DECISIONS.REJECT,
      ),
      [1],
      REVISION_DECISIONS.REJECT,
    );
    expect(sourceFirst).toStrictEqual(atOnce);
    expect(editFirst).toStrictEqual(atOnce);
    expect(JSON.stringify(atOnce.package.document.content)).toContain(
      '"inlineWrapper"',
    );
  });

  test("rejecting nested marker insertions inside a single link keeps it one link when inner goes first or at once", () => {
    const document = documentOf(paragraph("00000001", [link([textRun("aa")])]));
    const outer = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 1),
      slice: {
        content: [
          { type: "bookmarkEnd", id: 20 },
          { type: "bookmarkEnd", id: 21 },
        ],
        openStart: 0,
        openEnd: 0,
      },
      revision: { ...stamp(10), date: "2026-03-04T05:00:01Z" },
      newIds: { revision: [11] },
    });
    const inner = applied(outer.document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: { ...at("00000001", 1), zeroWidthBefore: 1 },
      slice: {
        content: [{ type: "bookmarkEnd", id: 30 }],
        openStart: 0,
        openEnd: 0,
      },
      revision: { ...stamp(20), date: "2026-03-04T05:00:02Z" },
      newIds: { revision: [21, 22] },
    });
    const outerIds = [10, 21];
    const innerIds = [20];
    const atOnce = resolved(
      inner.document,
      [...outerIds, ...innerIds],
      REVISION_DECISIONS.REJECT,
    );
    const innerFirst = resolved(
      resolved(inner.document, innerIds, REVISION_DECISIONS.REJECT),
      outerIds,
      REVISION_DECISIONS.REJECT,
    );
    expect(innerFirst).toStrictEqual(atOnce);
    const content = atOnce.package.document.content[0];
    expect(content?.type === "paragraph" ? content.content.length : 0).toBe(1);
  });

  test("rejecting a bookmark beside an added wrapper emptied by rejection keeps it outside the bidi wrapper in every order", () => {
    const wrapper: ParagraphContent = {
      type: "inlineWrapper",
      kind: "bidi",
      control: "embedding",
      content: [textRun("a")],
    };
    const document = documentOf(paragraph("00000001", [wrapper]));
    const first = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 0),
      slice: {
        content: [
          {
            type: "run",
            content: [{ type: "text", text: "aa" }, { type: "tab" }],
          },
        ],
        openStart: 0,
        openEnd: 0,
      },
      revision: { ...stamp(1, "C"), date: "2026-03-04T05:00:01Z" },
      newIds: { revision: [11, 12] },
    });
    const second = applied(first.document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 0),
      slice: {
        content: [
          {
            type: "insertion",
            info: { id: 1, author: "C", date: "2026-03-04T05:00:01Z" },
            content: [
              {
                type: "run",
                content: [{ type: "text", text: "aa" }, { type: "tab" }],
              },
            ],
            resolutionJoins: { before: 0, after: 0, remove: 0 },
          },
        ],
        openStart: 0,
        openEnd: 0,
      },
      revision: { ...stamp(2, "A"), date: "2026-03-04T05:00:02Z" },
      newIds: { revision: [21, 22, 23, 24] },
    });
    const third = applied(second.document, {
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at("00000001", 1),
      slice: {
        content: [{ type: "bookmarkEnd", id: 1 }],
        openStart: 0,
        openEnd: 0,
      },
      revision: { ...stamp(30, "C"), date: "2026-03-04T05:00:03Z" },
      newIds: { revision: [31, 32, 33, 34] },
    });
    const fourth = applied(third.document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at("00000001", 0),
      text: "x",
      runProps: {},
      revision: { ...stamp(40, "C"), date: "2026-03-04T05:00:04Z" },
      newIds: { revision: [41, 42] },
    });
    const groups: readonly {
      ids: readonly number[];
      decision: RevisionDecision;
    }[] = [
      { ids: [1, 21, 32, 41], decision: REVISION_DECISIONS.REJECT },
      { ids: [2, 31], decision: REVISION_DECISIONS.ACCEPT },
      { ids: [30], decision: REVISION_DECISIONS.REJECT },
      { ids: [40], decision: REVISION_DECISIONS.ACCEPT },
    ];
    const rejectFirst = resolved(
      resolved(
        fourth.document,
        groups
          .filter((g) => g.decision === REVISION_DECISIONS.REJECT)
          .flatMap((g) => g.ids),
        REVISION_DECISIONS.REJECT,
      ),
      groups
        .filter((g) => g.decision === REVISION_DECISIONS.ACCEPT)
        .flatMap((g) => g.ids),
      REVISION_DECISIONS.ACCEPT,
    );
    let forward = fourth.document;
    for (const group of groups) {
      forward = resolved(forward, group.ids, group.decision);
    }
    expect(forward).toStrictEqual(rejectFirst);
  });

  test("rejecting an insertion between two runs of a link before rejecting a later deletion across it keeps one link", () => {
    const document = documentOf(
      paragraph("00000001", [link([textRun("ab"), textRun("b")])]),
    );
    const inserted = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { ...at("00000001", 2), zeroWidthBefore: 0 },
      text: "x",
      runProps: "inherit",
      revision: { id: 10, author: "C", date: "2026-03-04T05:00:02Z" },
      newIds: { revision: [11, 12] },
    });
    const deleted = applied(inserted.document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 1),
      to: at("00000001", 4),
      revision: { id: 20, author: "B", date: "2026-03-04T05:00:04Z" },
      newIds: { revision: [21, 22, 23, 24] },
    });
    const atOnce = resolved(
      deleted.document,
      [10, 11, 12, 20, 21, 22, 23, 24],
      REVISION_DECISIONS.REJECT,
    );
    const insertFirst = resolved(
      resolved(deleted.document, [10, 11, 12], REVISION_DECISIONS.REJECT),
      [20, 21, 22, 23, 24],
      REVISION_DECISIONS.REJECT,
    );
    const deleteFirst = resolved(
      resolved(
        deleted.document,
        [20, 21, 22, 23, 24],
        REVISION_DECISIONS.REJECT,
      ),
      [10, 11, 12],
      REVISION_DECISIONS.REJECT,
    );
    expect(insertFirst).toStrictEqual(atOnce);
    expect(deleteFirst).toStrictEqual(atOnce);
    const para = insertFirst.package.document.content[0];
    expect(para?.type === "paragraph" ? para.content.length : 0).toBe(1);
  });

  test.each([
    [
      "inline wrapper",
      (
        inner: Extract<ParagraphContent, { type: "deletion" }>,
      ): ParagraphContent => ({
        type: "inlineWrapper",
        kind: "bidi",
        control: "embedding",
        content: [inner],
      }),
    ],
    [
      "inline content control",
      (
        inner: Extract<ParagraphContent, { type: "deletion" }>,
      ): ParagraphContent => ({
        type: "inlineSdt",
        properties: { sdtType: "richText", id: 5, tag: "c" },
        content: [inner],
      }),
    ],
  ])(
    "rejecting an insertion holding a deletion nested inside a %s before rejecting the outer deletion keeps one link",
    (_kind, wrap) => {
      const outerDelete = {
        id: 20,
        author: "B",
        date: "2026-03-04T05:00:04Z",
      };
      const document = documentOf(
        paragraph("00000001", [
          link([textRun("a")]),
          {
            type: "deletion",
            info: outerDelete,
            content: [link([textRun("b")])],
            resolutionJoins: { before: 3, after: 0, remove: 0 },
          },
          {
            type: "insertion",
            info: { id: 10, author: "C", date: "2026-03-04T05:00:02Z" },
            content: [
              wrap({
                type: "deletion",
                info: { ...outerDelete, id: 21 },
                content: [textRun("x")],
                resolutionJoins: { before: 0, after: 0, remove: 0 },
              }),
            ],
            resolutionJoins: { before: 0, after: 0, remove: 1 },
          },
          {
            type: "deletion",
            info: { ...outerDelete, id: 22 },
            content: [link([textRun("b")])],
            resolutionJoins: { before: 0, after: 0, remove: 0 },
          },
        ]),
      );
      const atOnce = resolved(
        document,
        [10, 20, 21, 22],
        REVISION_DECISIONS.REJECT,
      );
      const insertFirst = resolved(
        resolved(document, [10], REVISION_DECISIONS.REJECT),
        [20, 21, 22],
        REVISION_DECISIONS.REJECT,
      );
      const deleteFirst = resolved(
        resolved(document, [20, 21, 22], REVISION_DECISIONS.REJECT),
        [10],
        REVISION_DECISIONS.REJECT,
      );
      expect(insertFirst).toStrictEqual(atOnce);
      expect(deleteFirst).toStrictEqual(atOnce);
      const para = insertFirst.package.document.content[0];
      expect(para?.type === "paragraph" ? para.content.length : 0).toBe(1);
    },
  );

  test("accepting an insertion inside a bookmarked link before rejecting a later deletion across it keeps one link", () => {
    const document = documentOf(
      paragraph("00000001", [
        link([textRun("a"), { type: "bookmarkEnd", id: 61 }, textRun("b")]),
      ]),
    );
    const inserted = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { ...at("00000001", 1), zeroWidthBefore: 1 },
      text: "x",
      runProps: "inherit",
      revision: { id: 10, author: "B", date: "2026-03-04T05:00:01Z" },
      newIds: { revision: [11, 12] },
    });
    const deleted = applied(inserted.document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 0),
      to: at("00000001", 2),
      revision: { id: 20, author: "A", date: "2026-03-04T05:00:02Z" },
      newIds: { revision: [21, 22, 23, 24] },
    });
    const acceptFirst = resolved(
      resolved(deleted.document, [10, 11, 12], REVISION_DECISIONS.ACCEPT),
      [20, 21, 22, 23, 24],
      REVISION_DECISIONS.REJECT,
    );
    const rejectFirst = resolved(
      resolved(
        deleted.document,
        [20, 21, 22, 23, 24],
        REVISION_DECISIONS.REJECT,
      ),
      [10, 11, 12],
      REVISION_DECISIONS.ACCEPT,
    );
    expect(acceptFirst).toStrictEqual(rejectFirst);
    const para = acceptFirst.package.document.content[0];
    expect(para?.type === "paragraph" ? para.content.length : 0).toBe(1);
  });

  test("rejecting a nested deletion of another author and its insertion before rejecting an outer deletion keeps one link", () => {
    const document = documentOf(
      paragraph("00000001", [
        link([textRun("a"), textRun("a"), { type: "bookmarkEnd", id: 61 }]),
        textRun("a"),
      ]),
    );
    const inserted = applied(document, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { ...at("00000001", 2), zeroWidthBefore: 0 },
      text: "x",
      runProps: "inherit",
      revision: { id: 10, author: "A", date: "2026-03-04T05:00:01Z" },
      newIds: { revision: [11, 12] },
    });
    const innerDeleted = applied(inserted.document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 2),
      to: at("00000001", 3),
      revision: { id: 20, author: "A", date: "2026-03-04T05:00:02Z" },
      newIds: { revision: [21, 22] },
    });
    const outerDeleted = applied(innerDeleted.document, {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: at("00000001", 1),
      to: at("00000001", 4),
      revision: { id: 30, author: "C", date: "2026-03-04T05:00:03Z" },
      newIds: { revision: [31, 32, 33, 34] },
    });
    const step1 = resolved(
      outerDeleted.document,
      [20, 21, 22],
      REVISION_DECISIONS.REJECT,
    );
    const step2 = resolved(step1, [10, 11, 12], REVISION_DECISIONS.REJECT);
    const step3 = resolved(
      step2,
      [30, 31, 32, 33, 34],
      REVISION_DECISIONS.REJECT,
    );
    expect(step3).toStrictEqual(document);
    const para = step3.package.document.content[0];
    expect(para?.type === "paragraph" ? para.content.length : 0).toBe(2);
  });
});
