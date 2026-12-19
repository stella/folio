/**
 * Text that replaces words goes past the ends of the comments the range
 * reached, where the same edits made directly put it: a tracked replacement
 * reads its author's struck words as gone. A range those words alone hold
 * past the replaced ones is left; one that keeps a mark, the opening of a
 * range with words, or its paragraph's break past them takes the text.
 */
import { expect, test } from "bun:test";

import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { loadedAnchorKinds } from "../comments";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const DATE = "2026-01-01T00:00:00Z";
const IDS = [
  "12345678",
  "12345679",
  "1234567A",
  "1234567B",
  "1234567C",
] as const;

const run = (text: string) =>
  ({
    type: "run",
    content: [{ type: "text", text }],
  }) satisfies ParagraphContent;
const struck = (id: number, text: string): ParagraphContent => ({
  type: "deletion",
  info: { id, author: "A", date: DATE },
  content: [run(text)],
});
const openingOf = (id: number): ParagraphContent => ({
  type: "commentRangeStart",
  id,
});
const endingOf = (id: number): ParagraphContent[] => [
  { type: "commentRangeEnd", id },
  { type: "commentReference", id },
];
const closingOf = (id: number): ParagraphContent => ({
  type: "commentRangeEnd",
  id,
});
const referenceOf = (id: number): ParagraphContent => ({
  type: "commentReference",
  id,
});
const OPENING = openingOf(1);
const ENDING = endingOf(1);

const documentOf = (...contents: ParagraphContent[][]): Document => ({
  package: {
    document: {
      content: contents.map((content, index) => ({
        type: "paragraph",
        paraId: IDS[index] ?? "",
        content,
      })),
      comments: contents.flat().flatMap((node) =>
        node.type === "commentReference"
          ? [
              {
                id: node.id,
                author: "A",
                date: DATE,
                anchorKind: "range" as const,
                content: [
                  {
                    type: "paragraph" as const,
                    paraId: `0A00000${node.id}`,
                    content: [run("Note.")],
                  },
                ],
              },
            ]
          : [],
      ),
    },
  },
});

type ReplaceOptions = {
  document: Document;
  blockId: string;
  start?: number;
  /**
   * Markers at `start` the replaced words begin past; `"unstated"` leaves
   * `zeroWidthBefore` out, so the range begins past them all.
   */
  startPast?: number | "unstated";
  length: number;
  tracked: boolean;
  suggestionId?: string;
};
const replaceWords = ({
  document,
  blockId,
  start = 0,
  startPast = 0,
  length,
  tracked,
  suggestionId,
}: ReplaceOptions): Document => {
  const at = (offset: number) => ({ story: OP_STORIES.MAIN, blockId, offset });
  const intent = {
    type: "replaceText" as const,
    from:
      startPast === "unstated"
        ? at(start)
        : { ...at(start), zeroWidthBefore: startPast },
    to: at(start + length),
    text: "new",
  };
  const ids = allocateEditorIntentIds(document, intent);
  const { ops } = compileEditorIntent(document, {
    intent,
    mode: tracked
      ? {
          type: "suggesting",
          revision: {
            id: ids.revisionId,
            author: "A",
            date: DATE,
            ...(suggestionId === undefined ? {} : { suggestionId }),
          },
          newIds: ids.newIds,
        }
      : { type: "editing", newIds: ids.newIds },
  }).unwrap();
  return applyDocumentOps(document, ops).unwrap().document;
};

const textOf = (content: readonly unknown[]): string =>
  JSON.stringify(content)
    .matchAll(/"text":"([^"]*)"/gu)
    .toArray()
    .map(([, text]) => text)
    .join("");

/** Every pending change, resolved one way. */
const resolveAll = (document: Document, decision: RevisionDecision) =>
  applyDocumentOps(document, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: document.package.document.content.flatMap((block) =>
        block.type === "paragraph"
          ? block.content.flatMap((node) =>
              node.type === "insertion" || node.type === "deletion"
                ? [node.info.id]
                : [],
            )
          : [],
      ),
      decision,
    },
  ]).unwrap().document;

/** The paragraph's content in order: words, `-struck-`, `+inserted+`, `[`, `]`. */
const layout = (document: Document, index: number): string => {
  const block = document.package.document.content[index];
  if (block?.type !== "paragraph") throw new TypeError("Expected a paragraph");
  return block.content
    .map((node) => {
      if (node.type === "commentRangeStart") return "[";
      if (node.type === "commentRangeEnd") return "]";
      if (node.type === "deletion") return `-${textOf(node.content)}-`;
      if (node.type === "insertion") return `+${textOf(node.content)}+`;
      return node.type === "run" ? textOf(node.content) : "";
    })
    .join("");
};

test("a tracked replacement goes into a range an earlier paragraph opens, before a bookmark there", () => {
  const document = documentOf(
    [run("Before "), OPENING, struck(10, "old")],
    [
      run("last"),
      { type: "bookmarkStart", id: 20, name: "mark" },
      { type: "bookmarkEnd", id: 20 },
      struck(11, "gone"),
      ...ENDING,
      run(" after."),
    ],
  );
  const edited = replaceWords({
    document,
    blockId: IDS[1],
    length: 4,
    tracked: true,
  });
  expect([layout(edited, 0), layout(edited, 1)]).toEqual([
    "Before [-old-",
    "-last-+new+-gone-] after.",
  ]);
});

for (const tracked of [false, true])
  for (const startPast of [1, "unstated"] as const)
    // A range opening before the replaced words (`rangeEndAfterDeletion`).
    test(`a ${tracked ? "tracked" : "direct"} replacement of the words a range held up to the next paragraph's start, past its opening (${startPast}), leaves it`, () => {
      const document = documentOf([OPENING, run("T")], [...ENDING, run("x")]);
      const edited = replaceWords({
        document,
        blockId: IDS[0],
        startPast,
        length: 1,
        tracked,
      });
      const accepted = tracked
        ? resolveAll(edited, REVISION_DECISIONS.ACCEPT)
        : edited;
      expect([layout(accepted, 0), layout(accepted, 1)]).toEqual(["new", "x"]);
      expect(accepted.package.document.comments ?? []).toEqual([]);
      if (!tracked) return;
      expect(layout(edited, 0)).toBe("+new+[-T-");
      const rejected = resolveAll(edited, REVISION_DECISIONS.REJECT);
      expect([layout(rejected, 0), layout(rejected, 1)]).toEqual(["[T", "]x"]);
    });

for (const tracked of [false, true])
  // Another author's struck words keep the range in the author's accepted
  // view (`rangeEndAfterDeletion`).
  test(`a ${tracked ? "tracked" : "direct"} replacement of the words a range held, past its opening, goes into the range another author's deletion in the next paragraph keeps`, () => {
    const document = documentOf(
      [run("x "), OPENING, run("old")],
      [
        {
          type: "deletion",
          info: { id: 9, author: "B", date: DATE },
          content: [run("gone")],
        },
        ...ENDING,
        run(" after"),
      ],
    );
    const edited = replaceWords({
      document,
      blockId: IDS[0],
      start: 2,
      startPast: 1,
      length: 3,
      tracked,
    });
    const accepted = tracked
      ? applyDocumentOps(edited, [
          {
            type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
            story: OP_STORIES.MAIN,
            revisionIds: edited.package.document.content.flatMap((block) =>
              block.type === "paragraph"
                ? block.content.flatMap((node) =>
                    (node.type === "insertion" || node.type === "deletion") &&
                    node.info.author === "A"
                      ? [node.info.id]
                      : [],
                  )
                : [],
            ),
            decision: REVISION_DECISIONS.ACCEPT,
          },
        ]).unwrap().document
      : edited;
    expect([layout(accepted, 0), layout(accepted, 1)]).toEqual([
      "x [new",
      "-gone-] after",
    ]);
    expect(
      (accepted.package.document.comments ?? []).map(({ id }) => id),
    ).toEqual([1]);
  });

/** Every pending change of author A, resolved one way. */
const resolvedByA = (document: Document, decision: RevisionDecision) =>
  applyDocumentOps(document, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: document.package.document.content.flatMap((block) =>
        block.type === "paragraph"
          ? block.content.flatMap((node) =>
              (node.type === "insertion" || node.type === "deletion") &&
              node.info.author === "A"
                ? [node.info.id]
                : [],
            )
          : [],
      ),
      decision,
    },
  ]).unwrap().document;

for (const tracked of [false, true])
  // A range opening before the words that keeps nothing else would take
  // none of them, but its opening stands in a range that held nothing
  // (`rangeEndAfterDeletion`).
  test(`a ${tracked ? "tracked" : "direct"} replacement keeps its words out of a range that held nothing, so rejecting it keeps that range`, () => {
    const document = documentOf(
      [run("ab"), openingOf(2)],
      [OPENING, { type: "commentRangeEnd", id: 2 }, run("f")],
      [...ENDING, run("cde"), { type: "commentReference", id: 2 }],
    );
    const edited = replaceWords({
      document,
      blockId: IDS[1],
      startPast: "unstated",
      length: 1,
      tracked,
    });
    const accepted = tracked
      ? resolvedByA(edited, REVISION_DECISIONS.ACCEPT)
      : edited;
    expect([layout(accepted, 0), layout(accepted, 1)]).toEqual([
      "ab[",
      "[]new",
    ]);
    if (!tracked) return;
    const rejected = resolvedByA(edited, REVISION_DECISIONS.REJECT);
    expect(rejected.package.document.content).toEqual(
      document.package.document.content,
    );
    expect(rejected.package.document.comments).toEqual(
      document.package.document.comments,
    );
  });

/** `document` once saved and reloaded: its comments as a load reads them. */
const asLoaded = (document: Document): Document => {
  const { comments } = document.package.document;
  if (comments === undefined) return document;
  const kinds = loadedAnchorKinds(document);
  const loaded = [];
  for (const comment of comments) {
    const anchorKind = kinds.get(comment.id);
    loaded.push(
      anchorKind === undefined ? comment : { ...comment, anchorKind },
    );
  }
  return {
    ...document,
    package: {
      ...document.package,
      document: { ...document.package.document, comments: loaded },
    },
  };
};

// A load reads a range holding nothing as a point; the placement reads the
// markers, not that kind.
test("a tracked replacement keeps its words out of a range that held nothing in a reloaded document, so rejecting it after a reload keeps that range", () => {
  const built = documentOf(
    [run("ab"), openingOf(2)],
    [OPENING, { type: "commentRangeEnd", id: 2 }, run("f")],
    [...ENDING, run("cde"), { type: "commentReference", id: 2 }],
  );
  const document = asLoaded(built);
  const replaceIn = (source: Document) =>
    replaceWords({
      document: source,
      blockId: IDS[1],
      startPast: "unstated",
      length: 1,
      tracked: true,
    });
  const edited = asLoaded(replaceIn(document));
  expect(edited.package.document.content).toEqual(
    replaceIn(built).package.document.content,
  );
  const rejected = resolvedByA(edited, REVISION_DECISIONS.REJECT);
  expect(rejected.package.document.content).toEqual(
    document.package.document.content,
  );
  expect(
    (rejected.package.document.comments ?? []).map(({ id }) => id),
  ).toEqual([1, 2]);
});

// The author's earlier deletion sends the words past the end of the range
// they empty, where a range that held nothing is still open
// (`rangeEndAfterDeletion`).
test("a tracked replacement sent past a range's end keeps its words out of a range that held nothing there", () => {
  const document = documentOf([
    OPENING,
    {
      type: "deletion",
      info: { id: 11, author: "A", date: DATE },
      content: [run("prev")],
    },
    run("old"),
    openingOf(2),
    { type: "commentRangeEnd", id: 1 },
    { type: "commentRangeEnd", id: 2 },
    { type: "commentReference", id: 1 },
    { type: "commentReference", id: 2 },
  ]);
  const edited = replaceWords({
    document,
    blockId: IDS[0],
    start: 4,
    length: 3,
    tracked: true,
  });
  const rejected = resolvedByA(edited, REVISION_DECISIONS.REJECT);
  const restored = resolvedByA(document, REVISION_DECISIONS.REJECT);
  expect(rejected.package.document.content).toEqual(
    restored.package.document.content,
  );
  expect(rejected.package.document.comments).toEqual(
    restored.package.document.comments,
  );
  const view = resolvedByA(document, REVISION_DECISIONS.ACCEPT);
  const direct = replaceWords({
    document: view,
    blockId: IDS[0],
    startPast: 1,
    length: 3,
    tracked: false,
  });
  const accepted = resolvedByA(edited, REVISION_DECISIONS.ACCEPT);
  expect(layout(accepted, 0)).toBe(layout(direct, 0));
  expect(accepted.package.document.comments).toEqual(
    direct.package.document.comments,
  );
});

for (const tracked of [false, true])
  // A range opening among the replaced words keeps its marker before the
  // new words, so one opening before it takes them too
  // (`rangeEndAfterDeletion`).
  test(`a ${tracked ? "tracked" : "direct"} replacement starting between two openings keeps both ranges ending in the next paragraph`, () => {
    const document = documentOf(
      [OPENING, openingOf(2), run("T")],
      [...ENDING, ...endingOf(2), run("x")],
    );
    const edited = replaceWords({
      document,
      blockId: IDS[0],
      startPast: 1,
      length: 1,
      tracked,
    });
    const accepted = tracked
      ? resolveAll(edited, REVISION_DECISIONS.ACCEPT)
      : edited;
    expect(layout(accepted, 0)).toBe("[[new");
    expect(
      (accepted.package.document.comments ?? []).map(({ id }) => id),
    ).toEqual([1, 2]);
  });

for (const tracked of [false, true])
  // An opening among the replaced words (`rangeEndAfterDeletion`).
  test(`a ${tracked ? "tracked" : "direct"} replacement of a whole paragraph keeps an opening among its words before the new ones`, () => {
    const document = documentOf(
      [OPENING, run("T")],
      [run("he buyer pays."), ...ENDING],
    );
    const edited = replaceWords({
      document,
      blockId: IDS[0],
      length: 1,
      tracked,
    });
    expect(layout(edited, 0)).toBe(tracked ? "[-T-+new+" : "[new");
    expect(layout(edited, 1)).toBe("he buyer pays.]");
    if (!tracked) return;
    const accepted = resolveAll(edited, REVISION_DECISIONS.ACCEPT);
    expect(layout(accepted, 0)).toBe("[new");
    const rejected = resolveAll(edited, REVISION_DECISIONS.REJECT);
    expect([layout(rejected, 0), layout(rejected, 1)]).toEqual([
      "[T",
      "he buyer pays.]",
    ]);
  });

for (const tracked of [false, true])
  // A range among the replaced words that kept nothing else retires with
  // them; one holding struck words elsewhere stays (`rangeEndAfterDeletion`).
  test(`a ${tracked ? "tracked" : "direct"} replacement of a whole paragraph retires a range among its words that held nothing else`, () => {
    const document = documentOf(
      [openingOf(2), OPENING, run("last"), { type: "commentRangeEnd", id: 2 }],
      [
        {
          type: "deletion",
          info: { id: 10, author: "B", date: DATE },
          content: [run("old")],
        },
        ...ENDING,
        { type: "commentReference", id: 2 },
        run(" after."),
      ],
    );
    const edited = replaceWords({
      document,
      blockId: IDS[0],
      length: 4,
      tracked,
    });
    expect(layout(edited, 0)).toBe(tracked ? "[[-last-]+new+" : "[new");
    const accepted = tracked
      ? resolveAll(edited, REVISION_DECISIONS.ACCEPT)
      : edited;
    expect(
      (accepted.package.document.comments ?? []).map(({ id }) => id),
    ).toEqual([1]);
  });

for (const tracked of [false, true])
  test(`a ${tracked ? "tracked" : "direct"} replacement of a paragraph's words goes after an opening among them, whoever struck the words the range holds next`, () => {
    const document = documentOf(
      [OPENING, run("last")],
      [struck(10, "old"), ...ENDING, run(" after.")],
    );
    const edited = replaceWords({
      document,
      blockId: IDS[0],
      length: 4,
      tracked,
    });
    expect(layout(edited, 0)).toBe(tracked ? "[-last-+new+" : "[new");
  });

test("a direct replacement goes into a range that ends past it, beside another comment's opening", () => {
  const document = documentOf([
    OPENING,
    run("last"),
    openingOf(2),
    ...ENDING,
    run("kept"),
    ...endingOf(2),
  ]);
  const edited = replaceWords({
    document,
    blockId: IDS[0],
    length: 4,
    tracked: false,
  });
  expect(edited.package.document.comments?.map(({ id }) => id)).toEqual([1, 2]);
  expect(layout(edited, 0)).toBe("[new[]kept]");
});

test("a direct replacement keeps its text beside words struck in the range", () => {
  const edited = replaceWords({
    document: documentOf([OPENING, run("last"), struck(10, "old"), ...ENDING]),
    blockId: IDS[0],
    length: 4,
    tracked: false,
  });
  expect(layout(edited, 0)).toBe("[new-old-]");
});

test("a tracked replacement leaves a range that opens inside one an earlier paragraph opens", () => {
  const edited = replaceWords({
    document: documentOf(
      [OPENING, struck(10, "old")],
      [
        run("last"),
        openingOf(2),
        struck(11, "gone"),
        ...ENDING,
        struck(12, "more"),
        ...endingOf(2),
      ],
    ),
    blockId: IDS[1],
    length: 4,
    tracked: true,
  });
  expect(layout(edited, 1)).toBe("-last-[-gone-]-more-]+new+");
});

test("a range whose end stands in struck content stays closed past it", () => {
  const edited = replaceWords({
    document: documentOf([
      OPENING,
      struck(10, "old"),
      {
        type: "deletion",
        info: { id: 11, author: "B", date: DATE },
        content: ENDING,
      },
      run("kept"),
      struck(12, "gone"),
      run("last"),
    ]),
    blockId: IDS[0],
    start: 12,
    length: 4,
    tracked: true,
  });
  expect(layout(edited, 0)).toBe("[-old---kept-gonelast-+new+");
});

test("a tracked replacement leaves a range an earlier paragraph opens around its own range's opening", () => {
  const edited = replaceWords({
    document: documentOf(
      [openingOf(2), struck(10, "old")],
      [OPENING, ...endingOf(2), run("last"), ...ENDING, run(" after.")],
    ),
    blockId: IDS[1],
    start: 1,
    length: 4,
    tracked: true,
  });
  expect(layout(edited, 1)).toBe("[]-last-]+new+ after.");
});

test("a suggestion leaves a range its author's earlier deletion holds open as a tracked change does", () => {
  const options = {
    document: documentOf([
      OPENING,
      run("last"),
      struck(10, "old"),
      ...ENDING,
      run(" after."),
    ]),
    blockId: IDS[0],
    length: 4,
    tracked: true,
  };
  expect(layout(replaceWords({ ...options, suggestionId: "s1" }), 0)).toBe(
    "[-last--old-]+new+ after.",
  );
  expect(layout(replaceWords(options), 0)).toBe("[-lastold-]+new+ after.");
});

for (const tracked of [false, true])
  test(`a ${tracked ? "tracked" : "direct"} replacement of a whole paragraph keeps a range ending at the next one's start inside one the words emptied`, () => {
    const document = documentOf(
      [
        run("a"),
        openingOf(1),
        run("bc"),
        openingOf(2),
        run("def"),
        openingOf(3),
        { type: "commentRangeEnd", id: 1 },
      ],
      [
        ...endingOf(2),
        run("hello"),
        ...endingOf(3),
        { type: "commentReference", id: 1 },
      ],
    );
    const edited = replaceWords({
      document,
      blockId: IDS[0],
      length: 6,
      tracked,
    });
    const accepted = tracked
      ? resolveAll(edited, REVISION_DECISIONS.ACCEPT)
      : edited;
    // Every range opens among the replaced words; comment 1's end stands
    // past them, and comments 2 and 3 end in the next paragraph.
    expect(
      (accepted.package.document.comments ?? [])
        .map(({ id }) => id)
        .toSorted((left, right) => left - right),
    ).toEqual([1, 2, 3]);
  });

type Point = { blockId: string; offset: number; zeroWidthBefore?: number };

/** `document` with the words between `from` and `to` replaced by "new". */
const replaceSpan = (
  document: Document,
  { from, to }: { from: Point; to: Point },
  tracked: boolean,
): Document => {
  const intent = {
    type: "replaceText" as const,
    from: { story: OP_STORIES.MAIN, ...from },
    to: { story: OP_STORIES.MAIN, ...to },
    text: "new",
  };
  const ids = allocateEditorIntentIds(document, intent);
  const { ops } = compileEditorIntent(document, {
    intent,
    mode: tracked
      ? {
          type: "suggesting",
          revision: { id: ids.revisionId, author: "A", date: DATE },
          newIds: ids.newIds,
        }
      : { type: "editing", newIds: ids.newIds },
  }).unwrap();
  return applyDocumentOps(document, ops).unwrap().document;
};

const bookmark: ParagraphContent[] = [
  { type: "bookmarkStart", id: 9, name: "_Ref9" },
  { type: "bookmarkEnd", id: 9 },
];

/** Rejecting A's replacement gives what rejecting A's revisions gave. */
const expectRejectRestores = (document: Document, edited: Document) => {
  const rejected = resolvedByA(edited, REVISION_DECISIONS.REJECT);
  const restored = resolvedByA(document, REVISION_DECISIONS.REJECT);
  expect(rejected.package.document.comments).toEqual(
    restored.package.document.comments,
  );
  expect(
    rejected.package.document.content.map((_, index) =>
      layout(rejected, index),
    ),
  ).toEqual(
    restored.package.document.content.map((_, index) =>
      layout(restored, index),
    ),
  );
};

// The author's earlier deletion before the words decides nothing: the
// placement reads the paragraph without it (`authorViewOf`).
test("a tracked replacement past the author's earlier deletion keeps the comments the direct one keeps", () => {
  const document = documentOf(
    [run("ab"), openingOf(2)],
    [
      OPENING,
      { type: "commentRangeEnd", id: 2 },
      struck(11, "prev"),
      run("old"),
      ...bookmark,
      { type: "commentRangeEnd", id: 1 },
      { type: "commentReference", id: 1 },
      { type: "commentReference", id: 2 },
      run("tail"),
    ],
  );
  const edited = replaceSpan(
    document,
    {
      from: { blockId: IDS[1], offset: 4, zeroWidthBefore: 0 },
      to: { blockId: IDS[1], offset: 7, zeroWidthBefore: 0 },
    },
    true,
  );
  const direct = replaceSpan(
    resolvedByA(document, REVISION_DECISIONS.ACCEPT),
    {
      from: { blockId: IDS[1], offset: 0, zeroWidthBefore: 2 },
      to: { blockId: IDS[1], offset: 3, zeroWidthBefore: 0 },
    },
    false,
  );
  const accepted = resolvedByA(edited, REVISION_DECISIONS.ACCEPT);
  expect(accepted.package.document.comments).toEqual(
    direct.package.document.comments,
  );
  expect(textOf(accepted.package.document.content)).toBe(
    textOf(direct.package.document.content),
  );
  expectRejectRestores(document, edited);
});

// Where every gap the rule picks stands in a range that held nothing, the
// words go next to the content beside them (`rangeEndAfterDeletion`).
for (const { name, contents, span } of [
  {
    name: "across paragraphs, past a range holding only the paragraph mark",
    contents: [
      [run("foo"), openingOf(2)],
      [openingOf(3), closingOf(2), run("bar")],
      [closingOf(3), referenceOf(2), referenceOf(3)],
    ],
    span: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[1], offset: 0, zeroWidthBefore: 0 },
    },
  },
  {
    name: "across paragraphs, into an empty one a range spans",
    contents: [
      [run("foo"), openingOf(2)],
      [],
      [closingOf(2), run("baz"), referenceOf(2)],
    ],
    span: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[1], offset: 0, zeroWidthBefore: 0 },
    },
  },
  {
    name: "with its end stated past the opening of a range ending in the next paragraph",
    contents: [
      [run("foo"), openingOf(2)],
      [closingOf(2), run("x"), referenceOf(2)],
    ],
    span: {
      from: { blockId: IDS[0], offset: 0, zeroWidthBefore: 0 },
      to: { blockId: IDS[0], offset: 3, zeroWidthBefore: 1 },
    },
  },
])
  test(`a tracked replacement ${name} keeps its words out of a range that held nothing`, () => {
    const document = documentOf(...contents);
    expectRejectRestores(document, replaceSpan(document, span, true));
  });

/** Every paragraph in order, with comment ids: `[2`, `]2`, `^2`, `{}` per bookmark. */
const marked = (document: Document): string[] =>
  document.package.document.content.map((block) =>
    block.type === "paragraph"
      ? block.content
          .map((node) => {
            if (node.type === "commentRangeStart") return `[${node.id}`;
            if (node.type === "commentRangeEnd") return `]${node.id}`;
            if (node.type === "commentReference") return `^${node.id}`;
            if (node.type === "bookmarkStart") return "{";
            if (node.type === "bookmarkEnd") return "}";
            if (node.type === "deletion") return `-${textOf(node.content)}-`;
            if (node.type === "insertion") return `+${textOf(node.content)}+`;
            return node.type === "run" ? textOf(node.content) : "";
          })
          .join("")
      : "",
  );

const commentIdsOf = (document: Document) =>
  (document.package.document.comments ?? [])
    .map(({ id }) => id)
    .toSorted((left, right) => left - right);

type Span = { from: Point; to: Point };

/**
 * A's tracked replacement over `tracked`, accepted, gives the direct one over
 * `direct` in A's accepted view; rejected, it gives what rejecting A's
 * revisions gave.
 */
const expectLaws = (
  document: Document,
  { tracked, direct }: { tracked: Span; direct: Span },
) => {
  const edited = replaceSpan(document, tracked, true);
  const accepted = resolvedByA(edited, REVISION_DECISIONS.ACCEPT);
  const expected = replaceSpan(
    resolvedByA(document, REVISION_DECISIONS.ACCEPT),
    direct,
    false,
  );
  const rejected = resolvedByA(edited, REVISION_DECISIONS.REJECT);
  const restored = resolvedByA(document, REVISION_DECISIONS.REJECT);
  expect({
    accepted: { comments: commentIdsOf(accepted), layout: marked(accepted) },
    rejected: { comments: commentIdsOf(rejected), layout: marked(rejected) },
  }).toEqual({
    accepted: { comments: commentIdsOf(expected), layout: marked(expected) },
    rejected: { comments: commentIdsOf(restored), layout: marked(restored) },
  });
};

const deletedByA = (id: number, ...content: ParagraphContent[]) =>
  ({
    type: "deletion",
    info: { id, author: "A", date: DATE },
    content,
  }) satisfies ParagraphContent;

// Shapes on which the placement breaks a law: known to fail until the
// placement reads every paragraph the words span from one view.
const KNOWN_LAW_BREAKS: {
  name: string;
  contents: ParagraphContent[][];
  tracked: Span;
  direct: Span;
}[] = [
  {
    name: "over three paragraphs whose standing words sit in the middle one",
    contents: [
      [run("head"), openingOf(2)],
      [],
      [closingOf(2), run("mid"), openingOf(3)],
      [],
      [closingOf(3), run("tail"), referenceOf(2), referenceOf(3)],
    ],
    tracked: {
      from: { blockId: IDS[1], offset: 0 },
      to: { blockId: IDS[3], offset: 0, zeroWidthBefore: 0 },
    },
    direct: {
      from: { blockId: IDS[1], offset: 0 },
      to: { blockId: IDS[3], offset: 0, zeroWidthBefore: 0 },
    },
  },
  {
    name: "across paragraphs, past a range holding only the paragraph mark",
    contents: [
      [run("foo"), openingOf(2)],
      [openingOf(3), closingOf(2), run("bar")],
      [closingOf(3), referenceOf(2), referenceOf(3)],
    ],
    tracked: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[1], offset: 0, zeroWidthBefore: 0 },
    },
    direct: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[1], offset: 0, zeroWidthBefore: 0 },
    },
  },
  {
    name: "ending in a range of the author's struck words around an empty kept range",
    contents: [
      [
        run("x"),
        openingOf(2),
        deletedByA(10, run("old")),
        openingOf(3),
        closingOf(3),
        closingOf(2),
        run("y"),
        referenceOf(2),
        referenceOf(3),
      ],
    ],
    tracked: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[0], offset: 1, zeroWidthBefore: 1 },
    },
    direct: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[0], offset: 1, zeroWidthBefore: 0 },
    },
  },
  {
    name: "ending in a range of the author's struck words before another comment's reference",
    contents: [
      [
        run("x"),
        openingOf(2),
        deletedByA(10, run("old")),
        referenceOf(3),
        closingOf(2),
        run("y"),
        referenceOf(2),
      ],
    ],
    tracked: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[0], offset: 1, zeroWidthBefore: 1 },
    },
    direct: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[0], offset: 1, zeroWidthBefore: 0 },
    },
  },
  {
    name: "ending past the opening of a range that crosses another inside a range of the author's struck words",
    contents: [
      [
        run("a"),
        openingOf(1),
        run("old"),
        ...bookmark,
        openingOf(4),
        deletedByA(10, run("a")),
        openingOf(2),
        openingOf(3),
        closingOf(1),
        closingOf(4),
        run("y"),
        closingOf(2),
        closingOf(3),
        referenceOf(1),
        referenceOf(2),
        referenceOf(3),
        referenceOf(4),
      ],
    ],
    tracked: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[0], offset: 5, zeroWidthBefore: 1 },
    },
    direct: {
      from: { blockId: IDS[0], offset: 0 },
      to: { blockId: IDS[0], offset: 4, zeroWidthBefore: 3 },
    },
  },
  {
    name: "of the author's struck words alone, past the opening of a range that held nothing",
    contents: [
      [run("x"), openingOf(1)],
      [deletedByA(10, run("ab")), openingOf(2)],
      [closingOf(1), closingOf(2), run("y"), referenceOf(1), referenceOf(2)],
    ],
    tracked: {
      from: { blockId: IDS[1], offset: 0, zeroWidthBefore: 0 },
      to: { blockId: IDS[1], offset: 2, zeroWidthBefore: 1 },
    },
    direct: {
      from: { blockId: IDS[1], offset: 0, zeroWidthBefore: 0 },
      to: { blockId: IDS[1], offset: 0, zeroWidthBefore: 1 },
    },
  },
];

for (const { name, contents, tracked, direct } of KNOWN_LAW_BREAKS)
  test.failing(
    `a tracked replacement ${name}, accepted, gives the direct one and, rejected, restores the document`,
    () => {
      expectLaws(documentOf(...contents), { tracked, direct });
    },
  );

test("a range marker inside the author's struck words stands where accepting them leaves it", () => {
  const endInside = documentOf([
    openingOf(1),
    run("ab"),
    deletedByA(10, run("old"), closingOf(1)),
    run("cd"),
    referenceOf(1),
  ]);
  const startInside = documentOf([
    run("ab"),
    deletedByA(10, openingOf(1), run("old")),
    run("cd"),
    closingOf(1),
    referenceOf(1),
  ]);
  // "cd" stands at 5 past the struck "old", and at 2 once it is accepted.
  const cases: [Document, number, number][] = [
    [endInside, 0, 0],
    [endInside, 5, 2],
    [startInside, 0, 0],
    [startInside, 5, 2],
  ];
  for (const [document, offset, accepted] of cases) {
    const spanAt = (at: number) => ({
      from: { blockId: IDS[0], offset: at },
      to: { blockId: IDS[0], offset: at + 2 },
    });
    expectLaws(document, { tracked: spanAt(offset), direct: spanAt(accepted) });
  }
});
