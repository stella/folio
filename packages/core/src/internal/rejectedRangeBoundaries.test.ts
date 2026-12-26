import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";
import type { Command, EditorState } from "prosemirror-state";

import {
  applyDocumentOp,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
} from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createHarnessState } from "../__tests__/editorHarness";
import {
  acceptAllChanges,
  rejectAIEditRevision,
  rejectAllChanges,
} from "../__tests__/reference-editor/comments";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { extractTrackedChanges } from "../prosemirror/utils/extractTrackedChanges";
import type { Document, InlineSdt, Paragraph } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";

// Rejecting an insertion keeps the range boundaries it held where the
// insertion was, in the editor as in the engine.

const insertion = { id: 3, author: "A", date: "2026-03-04T05:00:03Z" };

const documentWith = (content: Paragraph["content"]): Document => {
  const document = createEmptyDocument();
  document.package.document.content = [
    { type: "paragraph", paraId: "00000001", content },
  ];
  return document;
};

/** The paragraph as its text and the range boundaries between it, in order. */
const outline = (content: readonly unknown[]): string[] => {
  const tokens: string[] = [];
  for (const token of JSON.stringify(content).match(
    /"type":"(?:bookmarkStart|bookmarkEnd|moveToRangeStart|moveToRangeEnd)","id":\d+|"text":"[^"]*"/gu,
  ) ?? []) {
    const text = /^"text":"([^"]*)"$/u.exec(token)?.[1];
    const previous = tokens.at(-1);
    if (text !== undefined && previous?.startsWith("text:") === true)
      tokens[tokens.length - 1] = `${previous}${text}`;
    else
      tokens.push(
        text === undefined ? token.replaceAll('"', "") : `text:${text}`,
      );
  }
  return tokens;
};

const firstParagraphContent = (document: Document) => {
  const first = document.package.document.content[0];
  return first?.type === "paragraph" ? first.content : [];
};

/** Each deletion's text and range boundaries, in order. */
const deletedOutline = (content: readonly Paragraph["content"][number][]) =>
  content.flatMap((item) =>
    item.type === "deletion" ? [outline(item.content)] : [],
  );

const rejectInState = (
  state: EditorState,
  document: Document,
  command: Command = rejectAllChanges(),
) => {
  let resolved = state;
  expect(
    command(state, (tr) => {
      resolved = state.apply(tr);
    }),
  ).toBe(true);
  return firstParagraphContent(
    fromProseDoc(resolved.doc, document, {
      stylesheetSource: { type: "package" },
    }),
  );
};

const rejectInEditor = (document: Document) =>
  rejectInState(createHarnessState(document, "editing"), document);

/** Whether the engine takes `document`'s revision records as they stand. */
const acceptsRecords = (document: Document): boolean => {
  const applied = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [insertion.id],
    decision: REVISION_DECISIONS.REJECT,
  });
  return applied.isOk() || applied.error.reason !== "duplicateRecordId";
};

const rejectInEngine = (document: Document) => {
  const applied = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [insertion.id],
    decision: REVISION_DECISIONS.REJECT,
  });
  if (applied.isErr()) throw applied.error;
  return firstParagraphContent(applied.value.document);
};

describe("rejecting an insertion keeps its range boundaries", () => {
  test("a bookmark inside inserted text stays where the insertion was, in both", () => {
    const document = documentWith([
      { type: "run", content: [{ type: "text", text: "a" }] },
      {
        type: "insertion",
        info: insertion,
        content: [
          { type: "run", content: [{ type: "text", text: "x" }] },
          { type: "bookmarkStart", id: 5, name: "_Ref5" },
          { type: "bookmarkEnd", id: 5 },
          { type: "run", content: [{ type: "text", text: "y" }] },
        ],
      },
      { type: "run", content: [{ type: "text", text: "b" }] },
    ]);
    const editor = outline(rejectInEditor(document));
    expect(editor).toEqual(outline(rejectInEngine(document)));
    expect(editor).toEqual([
      "text:a",
      "type:bookmarkStart,id:5",
      "type:bookmarkEnd,id:5",
      "text:b",
    ]);
  });

  test("an inserted move range end before its existing start moves after it, in both", () => {
    const document = documentWith([
      { type: "run", content: [{ type: "text", text: "one " }] },
      {
        type: "insertion",
        info: insertion,
        content: [{ type: "moveToRangeEnd", id: 6 }],
      },
      { type: "run", content: [{ type: "text", text: "two " }] },
      { type: "moveToRangeStart", id: 6, name: "move6", author: "A" },
      { type: "run", content: [{ type: "text", text: "three" }] },
    ]);
    const editor = outline(rejectInEditor(document));
    expect(editor).toEqual(outline(rejectInEngine(document)));
    expect(editor).toEqual([
      "text:one two ",
      "type:moveToRangeStart,id:6",
      "type:moveToRangeEnd,id:6",
      "text:three",
    ]);
  });

  test("of a kept start and end out of order, the later revision's moves, in both", () => {
    // An earlier, undated insertion holds a move range's end; a later one
    // holds its start after it. Rejecting both keeps both out of order: the
    // editor hands the planner each boundary's revision date, as the engine
    // does, so the start, kept from the later revision, moves before the end.
    const earlier = { id: 1, author: "A" };
    const document = documentWith([
      {
        type: "insertion",
        info: earlier,
        content: [{ type: "moveToRangeEnd", id: 6 }],
      },
      { type: "run", content: [{ type: "text", text: "one " }] },
      {
        type: "insertion",
        info: insertion,
        content: [
          { type: "moveToRangeStart", id: 6, name: "move6", author: "A" },
        ],
      },
      { type: "run", content: [{ type: "text", text: "two" }] },
    ]);
    const engine = applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [earlier.id, insertion.id],
      decision: REVISION_DECISIONS.REJECT,
    });
    if (engine.isErr()) throw engine.error;
    const editor = outline(rejectInEditor(document));
    expect(editor).toEqual(
      outline(firstParagraphContent(engine.value.document)),
    );
    expect(editor).toEqual([
      "type:moveToRangeStart,id:6",
      "type:moveToRangeEnd,id:6",
      "text:one two",
    ]);
  });

  test("an inserted copy of an existing move range start goes, in both", () => {
    const document = documentWith([
      {
        type: "insertion",
        info: insertion,
        content: [
          {
            type: "moveToRangeStart",
            id: 7,
            name: "move7",
            author: "A",
            copyOriginAncestors: [0],
          },
        ],
      },
      { type: "moveToRangeStart", id: 7, name: "move7", author: "A" },
      { type: "run", content: [{ type: "text", text: "two" }] },
      { type: "moveToRangeEnd", id: 7 },
    ]);
    const editor = outline(rejectInEditor(document));
    expect(editor).toEqual(outline(rejectInEngine(document)));
    expect(editor).toEqual([
      "type:moveToRangeStart,id:7",
      "text:two",
      "type:moveToRangeEnd,id:7",
    ]);
  });

  test("an inserted move range start that is no copy stays beside the standing one, in both", () => {
    // Without copy ancestry the inserted start is the range's own: rejecting
    // keeps it, as it keeps any boundary that is no copy, whatever else the
    // paragraph holds.
    const document = documentWith([
      {
        type: "insertion",
        info: insertion,
        content: [
          { type: "moveToRangeStart", id: 7, name: "move7", author: "A" },
        ],
      },
      { type: "moveToRangeStart", id: 7, name: "move7", author: "A" },
      { type: "run", content: [{ type: "text", text: "two" }] },
      { type: "moveToRangeEnd", id: 7 },
    ]);
    const editor = outline(rejectInEditor(document));
    expect(editor).toEqual(outline(rejectInEngine(document)));
    expect(editor).toEqual([
      "type:moveToRangeStart,id:7",
      "type:moveToRangeStart,id:7",
      "text:two",
      "type:moveToRangeEnd,id:7",
    ]);
  });

  test("rejecting an insertion inside a deletion keeps its bookmark inside the deletion, in both", () => {
    const deletion = { id: 20, author: "B", date: "2026-03-04T05:00:04Z" };
    const document = documentWith([
      { type: "run", content: [{ type: "text", text: "a" }] },
      {
        type: "deletion",
        info: deletion,
        content: [
          { type: "run", content: [{ type: "text", text: "d" }] },
          {
            type: "insertion",
            info: insertion,
            content: [
              { type: "run", content: [{ type: "text", text: "x" }] },
              { type: "bookmarkStart", id: 5, name: "_Ref5" },
              { type: "bookmarkEnd", id: 5 },
            ],
          },
          { type: "run", content: [{ type: "text", text: "e" }] },
        ],
      },
      { type: "run", content: [{ type: "text", text: "b" }] },
    ]);
    const state = createHarnessState(document, "editing");
    let resolved = state;
    expect(
      rejectAIEditRevision(insertion.id)(state, (tr) => {
        resolved = state.apply(tr);
      }),
    ).toBe(true);
    const editor = firstParagraphContent(
      fromProseDoc(resolved.doc, document, {
        stylesheetSource: { type: "package" },
      }),
    );
    /** Each deletion's text and range boundaries, in order. */
    const deleted = (content: Paragraph["content"]) =>
      content.flatMap((item) =>
        item.type === "deletion" ? [outline(item.content)] : [],
      );
    expect(deleted(editor)).toEqual(deleted(rejectInEngine(document)));
    expect(deleted(editor)).toEqual([
      ["text:d", "type:bookmarkStart,id:5", "type:bookmarkEnd,id:5", "text:e"],
    ]);
  });

  test("an inserted move range end moved after its start stays inside the deletion around both, in both", () => {
    const deletion = { id: 20, author: "B", date: "2026-03-04T05:00:04Z" };
    const document = documentWith([
      { type: "run", content: [{ type: "text", text: "a" }] },
      {
        type: "deletion",
        info: deletion,
        content: [
          { type: "run", content: [{ type: "text", text: "d" }] },
          {
            type: "insertion",
            info: insertion,
            content: [{ type: "moveToRangeEnd", id: 6 }],
          },
          { type: "run", content: [{ type: "text", text: "t" }] },
          { type: "moveToRangeStart", id: 6, name: "move6", author: "A" },
          { type: "run", content: [{ type: "text", text: "e" }] },
        ],
      },
      { type: "run", content: [{ type: "text", text: "b" }] },
    ]);
    const state = createHarnessState(document, "editing");
    let resolved = state;
    expect(
      rejectAIEditRevision(insertion.id)(state, (tr) => {
        resolved = state.apply(tr);
      }),
    ).toBe(true);
    const editor = firstParagraphContent(
      fromProseDoc(resolved.doc, document, {
        stylesheetSource: { type: "package" },
      }),
    );
    const deleted = (content: Paragraph["content"]) =>
      content.flatMap((item) =>
        item.type === "deletion" ? [outline(item.content)] : [],
      );
    expect(deleted(editor)).toEqual(deleted(rejectInEngine(document)));
    expect(deleted(editor)).toEqual([
      [
        "text:dt",
        "type:moveToRangeStart,id:6",
        "type:moveToRangeEnd,id:6",
        "text:e",
      ],
    ]);
  });

  test("a kept move range start beside a standing one leaves the next range alone, in both", () => {
    // The kept start sits right before another range's end, which comes
    // before its own start; only the range the rejection kept a boundary of
    // is repaired, and one with two starts is left as it is.
    const document = documentWith([
      {
        type: "insertion",
        info: insertion,
        content: [
          { type: "moveToRangeStart", id: 7, name: "move7", author: "A" },
        ],
      },
      { type: "moveToRangeEnd", id: 8 },
      { type: "run", content: [{ type: "text", text: "one" }] },
      { type: "moveToRangeStart", id: 8, name: "move8", author: "A" },
      { type: "moveToRangeStart", id: 7, name: "move7", author: "A" },
      { type: "run", content: [{ type: "text", text: "two" }] },
      { type: "moveToRangeEnd", id: 7 },
    ]);
    const editor = outline(rejectInEditor(document));
    expect(editor).toEqual(outline(rejectInEngine(document)));
    expect(editor).toEqual([
      "type:moveToRangeStart,id:7",
      "type:moveToRangeEnd,id:8",
      "text:one",
      "type:moveToRangeStart,id:8",
      "type:moveToRangeStart,id:7",
      "text:two",
      "type:moveToRangeEnd,id:7",
    ]);
  });

  test(
    "editor and engine reject generated insertions holding every boundary kind alike",
    async () => {
      const run = (text: string) => ({
        type: "run" as const,
        content: [{ type: "text" as const, text }],
      });
      const move = fc.integer({ min: 1, max: 3 }).chain((id) =>
        fc.constantFrom<InlineSdt["content"]>(
          [{ type: "moveToRangeStart", id, name: `move${id}`, author: "A" }],
          [{ type: "moveToRangeEnd", id }],
          // A point range: the editor holds both halves in one node.
          [
            { type: "moveToRangeStart", id, name: `move${id}`, author: "A" },
            { type: "moveToRangeEnd", id },
          ],
        ),
      );
      const moves = fc
        .array(move, { maxLength: 3 })
        .map((items) => items.flat());
      // One bookmark, paired and unique as the editor requires, in any of the
      // places a rejection treats differently.
      const bookmark = fc.constantFrom(
        "none",
        "outside",
        "inside",
        "startOutside",
        "endOutside",
      );
      // Where inline content controls stand: none, one holding what the
      // insertion holds (the rejection removes it whole), two nested so, or
      // one around the insertion (it stays, emptied).
      // Or a deletion inside the insertion holding what it holds: rejecting
      // the insertion leaves that deletion pending around the boundaries it
      // held.
      const controls = fc.constantFrom(
        "none",
        "inside",
        "nested",
        "around",
        "deletionInside",
      );
      // Whether the insertion, and the boundaries after it, sit inside a
      // deletion that stays: only the insertion is rejected then.
      const inDeletion = fc.boolean();
      const deletion = { id: 20, author: "B", date: "2026-03-04T05:00:04Z" };
      const control = (
        id: number,
        content: InlineSdt["content"],
      ): InlineSdt => ({
        type: "inlineSdt",
        properties: { sdtType: "richText", id },
        content: [run(`c${id}`), ...content],
      });
      await assertProperty(
        fc.property(
          moves,
          moves,
          moves,
          bookmark,
          controls,
          inDeletion,
          (before, inside, after, placement, wrapping, deleted) => {
            const start = {
              type: "bookmarkStart" as const,
              id: 9,
              name: "_Ref9",
            };
            const end = { type: "bookmarkEnd" as const, id: 9 };
            const held: InlineSdt["content"] = [
              ...(placement === "inside" || placement === "endOutside"
                ? [start]
                : []),
              ...inside,
              ...(placement === "inside" || placement === "startOutside"
                ? [end]
                : []),
            ];
            let inserted = held;
            if (wrapping === "inside") inserted = [control(41, held)];
            if (wrapping === "nested")
              inserted = [control(41, [control(42, held)])];
            if (wrapping === "deletionInside")
              inserted = [
                {
                  type: "deletion",
                  info: { ...deletion, id: 21 },
                  content: [run("r"), ...held],
                },
              ];
            const insertionNode: Paragraph["content"][number] = {
              type: "insertion",
              info: insertion,
              content: [run("x"), ...inserted, run("y")],
            };
            const document = documentWith([
              run("a"),
              ...(placement === "outside" || placement === "startOutside"
                ? [start]
                : []),
              ...before,
              ...(placement === "outside" ? [end] : []),
              ...(deleted
                ? [
                    {
                      type: "deletion" as const,
                      info: deletion,
                      content: [
                        run("p"),
                        wrapping === "around"
                          ? control(43, [insertionNode])
                          : insertionNode,
                        run("q"),
                        ...after,
                      ],
                    },
                  ]
                : [
                    wrapping === "around"
                      ? control(43, [insertionNode])
                      : insertionNode,
                  ]),
              run("b"),
              ...(placement === "endOutside" ? [end] : []),
              ...(deleted ? [] : after),
              run("c"),
            ]);
            let state: EditorState;
            try {
              state = createHarnessState(document, "editing");
            } catch {
              // A document the editor refuses on import holds nothing to reject.
              fc.pre(false);
              return;
            }
            // Both reject the document the editor holds: its import may
            // already have joined a range's two halves into one point.
            const imported = fromProseDoc(state.doc, document, {
              stylesheetSource: { type: "package" },
            });
            const editor = rejectInState(
              state,
              document,
              deleted || wrapping === "deletionInside"
                ? rejectAIEditRevision(insertion.id)
                : undefined,
            );
            // The editor writes a content control in an insertion nested in a
            // deletion back as one record per piece, which the engine reads
            // as copies of one record: it holds nothing both can reject.
            fc.pre(acceptsRecords(imported));
            const engine = rejectInEngine(imported);
            expect(outline(editor)).toEqual(outline(engine));
            expect(deletedOutline(editor)).toEqual(deletedOutline(engine));
          },
        ),
        {
          numRuns: 200,
          id: "editor and engine reject generated insertions holding every boundary kind alike",
        },
      );
    },
    propertyTestTimeout(60_000),
  );
});

describe("a pending deletion nested in a rejected insertion keeps its boundaries pending", () => {
  const deletion = { id: 20, author: "B", date: "2026-03-04T05:00:04Z" };
  const nested = (): Document =>
    documentWith([
      { type: "run", content: [{ type: "text", text: "a" }] },
      {
        type: "insertion",
        info: insertion,
        content: [
          {
            type: "deletion",
            info: deletion,
            content: [
              { type: "bookmarkStart", id: 5, name: "_Ref5" },
              { type: "bookmarkEnd", id: 5 },
            ],
          },
        ],
      },
      { type: "run", content: [{ type: "text", text: "b" }] },
    ]);
  const inEditor = (
    state: EditorState,
    document: Document,
    command: Command,
  ) => {
    let resolved = state;
    expect(
      command(state, (tr) => {
        resolved = state.apply(tr);
      }),
    ).toBe(true);
    return {
      state: resolved,
      content: firstParagraphContent(
        fromProseDoc(resolved.doc, document, {
          stylesheetSource: { type: "package" },
        }),
      ),
    };
  };
  const inEngine = (
    document: Document,
    ids: number[],
    decision: (typeof REVISION_DECISIONS)[keyof typeof REVISION_DECISIONS],
  ) => {
    const applied = applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: ids,
      decision,
    });
    if (applied.isErr()) throw applied.error;
    return applied.value.document;
  };

  test("rejecting the insertion leaves the deletion around the bookmark, in both", () => {
    const document = nested();
    const editor = inEditor(
      createHarnessState(document, "editing"),
      document,
      rejectAIEditRevision(insertion.id),
    );
    const engine = firstParagraphContent(
      inEngine(document, [insertion.id], REVISION_DECISIONS.REJECT),
    );
    expect(deletedOutline(editor.content)).toEqual(deletedOutline(engine));
    expect(deletedOutline(editor.content)).toEqual([
      ["type:bookmarkStart,id:5", "type:bookmarkEnd,id:5"],
    ]);
    expect(outline(editor.content)).toEqual(outline(engine));
    // The change list shows it as an ordinary pending deletion.
    expect(
      extractTrackedChanges(editor.state).entries.map(
        ({ type, revisionId }) => ({ type, revisionId }),
      ),
    ).toEqual([{ type: "deletion", revisionId: deletion.id }]);
  });

  test("a move range end in the deletion stays apart from its start outside it, in both", () => {
    const document = documentWith([
      { type: "moveToRangeStart", id: 1, name: "move1", author: "A" },
      {
        type: "insertion",
        info: insertion,
        content: [
          {
            type: "deletion",
            info: deletion,
            content: [{ type: "moveToRangeEnd", id: 1 }],
          },
        ],
      },
      { type: "run", content: [{ type: "text", text: "b" }] },
    ]);
    const editor = inEditor(
      createHarnessState(document, "editing"),
      document,
      rejectAIEditRevision(insertion.id),
    );
    const engine = firstParagraphContent(
      inEngine(document, [insertion.id], REVISION_DECISIONS.REJECT),
    );
    expect(deletedOutline(editor.content)).toEqual(deletedOutline(engine));
    expect(deletedOutline(editor.content)).toEqual([
      ["type:moveToRangeEnd,id:1"],
    ]);
  });

  test("accepting all then removes the bookmark and rejecting all keeps it, leaving no wrapper", () => {
    const document = nested();
    const rejected = inEditor(
      createHarnessState(document, "editing"),
      document,
      rejectAIEditRevision(insertion.id),
    );
    const accepted = inEditor(rejected.state, document, acceptAllChanges());
    expect(outline(accepted.content)).toEqual(["text:ab"]);
    expect(deletedOutline(accepted.content)).toEqual([]);
    const kept = inEditor(rejected.state, document, rejectAllChanges());
    expect(outline(kept.content)).toEqual([
      "text:a",
      "type:bookmarkStart,id:5",
      "type:bookmarkEnd,id:5",
      "text:b",
    ]);
    expect(deletedOutline(kept.content)).toEqual([]);
    const engineRejected = inEngine(
      document,
      [insertion.id],
      REVISION_DECISIONS.REJECT,
    );
    expect(
      outline(
        firstParagraphContent(
          inEngine(engineRejected, [deletion.id], REVISION_DECISIONS.ACCEPT),
        ),
      ),
    ).toEqual(outline(accepted.content));
    expect(
      outline(
        firstParagraphContent(
          inEngine(engineRejected, [deletion.id], REVISION_DECISIONS.REJECT),
        ),
      ),
    ).toEqual(outline(kept.content));
  });
});
