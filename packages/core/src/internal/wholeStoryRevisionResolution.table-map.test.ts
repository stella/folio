import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import type { Node as PMNode } from "prosemirror-model";
import { EditorState } from "prosemirror-state";
import { Step, Transform } from "prosemirror-transform";

import { requireMarkType, requireNodeType } from "../../../../test/schemaTypes";
import {
  acceptAIEditRevision,
  rejectAIEditRevision,
} from "../__tests__/reference-editor/comments";
import { resolveWholeStory } from "../__tests__/reference-editor/wholeStoryRevisionResolution";
import { readRangeAnchorAttrs } from "../prosemirror/rangeAnchorAttrs";
import { schema } from "../prosemirror/schema";
import { runParagraphIntoTable } from "../prosemirror/tableRunIn";

const paragraph = (text: string) =>
  schema.node("paragraph", null, text ? [schema.text(text)] : []);
const cell = (text: string, attrs?: Record<string, unknown>) =>
  schema.node("tableCell", attrs, [paragraph(text)]);
const row = (cells: PMNode[], attrs?: Record<string, unknown>) =>
  schema.node("tableRow", attrs, cells);
const table = (rows: PMNode[]) => schema.node("table", null, rows);
const deletedParagraphMark = {
  kind: "del",
  info: { id: 7, author: "Reviewer", date: "2026-10-19" },
} as const;

test.each(["accept", "reject"] as const)(
  "a no-op %s story preserves identity, maps and traversal count",
  (mode) => {
    for (const kind of ["plain", "commented"] as const) {
      const commentId = 7;
      const content =
        kind === "plain"
          ? [schema.text("Unchanged.")]
          : [
              schema.text("Unchanged.", [
                requireMarkType(schema, "comment").create({ commentId }),
              ]),
              requireNodeType(schema, "commentReference").create({ commentId }),
            ];
      const doc = schema.node("doc", null, [
        schema.node("paragraph", null, content),
      ]);
      const descendants = doc.descendants.bind(doc);
      let traversals = 0;
      Object.defineProperty(doc, "descendants", {
        configurable: true,
        value: (callback: Parameters<PMNode["descendants"]>[0]) => {
          traversals++;
          return descendants(callback);
        },
      });
      const result = resolveWholeStory({
        doc,
        mode,
        styleResolver: null,
        numbering: null,
      });
      expect(traversals).toBe(0);
      expect(result.resolved).toBe(doc);
      expect(result.steps).toEqual([]);
      for (let position = 0; position <= doc.content.size; position++) {
        for (const association of [-1, 1] as const) {
          expect(result.mapping.map(position, association)).toBe(position);
        }
      }
    }
  },
);

const paragraphPosition = (doc: PMNode, text: string): number => {
  let found: number | null = null;
  doc.descendants((node, position) => {
    if (node.type.name === "paragraph" && node.textContent === text) {
      found = position;
      return false;
    }
    return true;
  });
  if (found === null) throw new Error(`Missing paragraph: ${text}`);
  return found;
};

const nodePosition = (doc: PMNode, typeName: string): number => {
  let found: number | null = null;
  doc.descendants((node, position) => {
    if (node.type.name === typeName) {
      found = position;
      return false;
    }
    return true;
  });
  if (found === null) throw new Error(`Missing node: ${typeName}`);
  return found;
};

const textPosition = (doc: PMNode, text: string): number => {
  let found: number | null = null;
  doc.descendants((node, position) => {
    if (node.isText && node.text === text) {
      found = position;
      return false;
    }
    return true;
  });
  if (found === null) throw new Error(`Missing text: ${text}`);
  return found;
};

const anchorPosition = (doc: PMNode, commentId: number): number => {
  let found: number | null = null;
  doc.descendants((node, position) => {
    if (node.type.name !== "rangeAnchor") return true;
    const attrs = readRangeAnchorAttrs(node);
    if (
      attrs.ok &&
      attrs.value.markers.some((marker) => marker.id === commentId)
    ) {
      found = position;
      return false;
    }
    return true;
  });
  if (found === null) panic(`Missing comment anchor: ${commentId}`);
  return found;
};

type ResolveRevisionOptions = {
  state: EditorState;
  revisionId: number;
  mode: "accept" | "reject";
};

const resolveRevision = ({
  state,
  revisionId,
  mode,
}: ResolveRevisionOptions): EditorState => {
  let next: EditorState | undefined;
  const command =
    mode === "accept"
      ? acceptAIEditRevision(revisionId)
      : rejectAIEditRevision(revisionId);
  const accepted = command(state, (transaction) => {
    next = state.apply(transaction);
  });
  if (!accepted || next === undefined)
    panic(`Could not accept revision ${revisionId}`);
  return next;
};

test.each(["accept", "reject"] as const)(
  "%s resolves comment hosts across retiring predecessor chains",
  (mode) => {
    for (const text of ["", "kept"]) {
      for (const precedingHost of [false, true]) {
        const comment = schema.node("rangeAnchor", {
          markers: [
            { type: "commentRangeStart", id: 37 },
            { type: "commentRangeEnd", id: 37 },
          ],
        });
        const mark = (id: number) => ({
          pPrMark: {
            kind: mode === "accept" ? "del" : "ins",
            info: { id, author: "Reviewer" },
          },
        });
        const doc = schema.node("doc", null, [
          ...(precedingHost ? [paragraph("lead")] : []),
          schema.node("paragraph", mark(1), text ? [schema.text(text)] : []),
          schema.node("paragraph", mark(2), [comment]),
          table([row([cell("cell")])]),
          paragraph("tail"),
        ]);
        const wholeStory = resolveWholeStory({
          doc,
          mode,
          styleResolver: null,
          numbering: null,
        });
        expect(wholeStory.failed).toBe(false);
        for (const order of [
          [1, 2],
          [2, 1],
        ]) {
          let state = EditorState.create({ schema, doc });
          for (const revisionId of order) {
            state = resolveRevision({ state, revisionId, mode });
          }
          expect(state.doc.eq(wholeStory.resolved)).toBe(true);
        }
        const receivesOutside = precedingHost && text.length === 0;
        const host = receivesOutside
          ? wholeStory.resolved.firstChild
          : wholeStory.resolved.child(precedingHost ? 1 : 0).firstChild
              ?.firstChild?.firstChild;
        expect(host?.textContent).toBe(
          receivesOutside ? "lead" : `${text}cell`,
        );
        expect(
          host?.children.some((child) => {
            if (child.type.name !== "rangeAnchor") return false;
            const attrs = readRangeAnchorAttrs(child);
            return (
              attrs.ok && attrs.value.markers.some((marker) => marker.id === 37)
            );
          }),
        ).toBe(true);
      }
    }
  },
);

test("row marker clearance leaves table positions unchanged", () => {
  const doc = schema.node("doc", null, [
    table([
      row([cell("first")]),
      row([cell("second")], { trIns: { revisionId: 1, author: "Reviewer" } }),
    ]),
  ]);
  const result = resolveWholeStory({
    doc,
    mode: "accept",
    styleResolver: null,
    numbering: null,
  });
  const source = paragraphPosition(doc, "second");
  const final = paragraphPosition(result.resolved, "second");

  expect(result.mapping.map(source, 1)).toBe(final);
  expect(result.structuralMap.map(source, 1)).toBe(source);
});

test("cell deletion preserves positions in surviving cells", () => {
  const doc = schema.node("doc", null, [
    table([
      row([
        cell("left"),
        cell("deleted", {
          cellMarker: {
            kind: "del",
            info: { revisionId: 2, author: "Reviewer" },
          },
        }),
        cell("right"),
      ]),
    ]),
  ]);
  const result = resolveWholeStory({
    doc,
    mode: "accept",
    styleResolver: null,
    numbering: null,
  });
  const source = paragraphPosition(doc, "right");
  const final = paragraphPosition(result.resolved, "right");

  expect(result.mapping.map(source, 1)).toBe(final);
  expect(final).toBeLessThan(source);
});

test("nested table resolution preserves a following paragraph position", () => {
  const inner = table([
    row([cell("removed")], { trDel: { revisionId: 3, author: "Reviewer" } }),
    row([cell("kept")]),
  ]);
  const outerCell = schema.node("tableCell", null, [
    paragraph("before"),
    inner,
    paragraph("after"),
  ]);
  const doc = schema.node("doc", null, [table([row([outerCell])])]);
  const result = resolveWholeStory({
    doc,
    mode: "accept",
    styleResolver: null,
    numbering: null,
  });
  const source = paragraphPosition(doc, "after");
  const final = paragraphPosition(result.resolved, "after");

  expect(result.mapping.map(source, 1)).toBe(final);
  expect(final).toBeLessThan(source);
});

test("accepting an empty paragraph-mark deletion removes the paragraph before a table", () => {
  const following = table([row([cell("cell")])]);
  const doc = schema.node("doc", null, [
    schema.node("paragraph", { pPrMark: deletedParagraphMark }),
    following,
  ]);

  const result = resolveWholeStory({
    doc,
    mode: "accept",
    styleResolver: null,
    numbering: null,
  });

  expect(result.failed).toBe(false);
  expect(result.resolved.content.content).toEqual([following]);
});

test("an unhosted point comment runs into the first cell and preserves transaction mapping and inversion", () => {
  const comment = schema.node("rangeAnchor", {
    markers: [
      { type: "commentRangeStart", id: 19 },
      { type: "commentRangeEnd", id: 19 },
    ],
  });
  const cellParagraph = schema.node("paragraph", { paraId: "10000002" }, [
    schema.text("cell"),
  ]);
  const doc = schema.node("doc", null, [
    schema.node("paragraph", { pPrMark: deletedParagraphMark }, [comment]),
    table([row([schema.node("tableCell", null, [cellParagraph])])]),
    paragraph("tail"),
  ]);
  const transform = new Transform(doc);
  const runIn = runParagraphIntoTable({
    tr: transform,
    paragraphPos: 0,
    styleResolver: null,
  });
  if (runIn === null) panic("The unhosted point comment must run in.");
  const step = transform.steps.at(0);
  if (step === undefined) panic("The run-in must produce a step.");
  expect(
    Step.fromJSON(schema, step.toJSON()).apply(doc).doc?.eq(transform.doc),
  ).toBe(true);
  expect(step.invert(doc).apply(transform.doc).doc?.eq(doc)).toBe(true);
  const sourceCell = paragraphPosition(doc, "cell");
  const finalCell = paragraphPosition(transform.doc, "cell");
  expect(runIn.position).toBe(finalCell);
  expect(transform.mapping.map(sourceCell + 1, 1)).toBe(finalCell + 2);

  const result = resolveWholeStory({
    doc,
    mode: "accept",
    styleResolver: null,
    numbering: null,
  });
  expect(result.failed).toBe(false);
  expect(result.resolved.childCount).toBe(2);
  const receiver =
    result.resolved.firstChild?.firstChild?.firstChild?.firstChild;
  expect(receiver?.attrs["paraId"]).toBe("10000002");
  expect(receiver?.textContent).toBe("cell");
  expect(receiver?.firstChild?.attrs).toEqual(comment.attrs);
  expect(result.mapping.map(anchorPosition(doc, 19), 1)).toBe(
    anchorPosition(result.resolved, 19),
  );
});

test("whole-story acceptance matches accepting adjacent paragraph marks in turn", () => {
  const comment = schema.node("rangeAnchor", {
    markers: [
      { type: "commentRangeStart", id: 29 },
      { type: "commentRangeEnd", id: 29 },
    ],
  });
  const cellParagraph = schema.node("paragraph", { paraId: "10000003" }, [
    schema.text("cell"),
  ]);
  const insertionMark = schema.marks["insertion"];
  if (insertionMark === undefined) panic("The schema has an insertion mark.");
  const doc = schema.node("doc", null, [
    schema.node(
      "paragraph",
      {
        pPrMark: {
          kind: "del",
          info: { id: 2, author: "Reviewer", date: "2026-10-19" },
        },
      },
      [comment, schema.node("commentReference", { commentId: 29 })],
    ),
    schema.node(
      "paragraph",
      {
        pPrMark: {
          kind: "del",
          info: { id: 1, author: "Reviewer", date: "2026-10-19" },
        },
      },
      [
        schema.text("x", [
          insertionMark.create({
            revisionId: 3,
            author: "Reviewer",
            date: "2026-10-19",
          }),
        ]),
      ],
    ),
    table([row([schema.node("tableCell", null, [cellParagraph])])]),
    paragraph("tail"),
  ]);
  const wholeStory = resolveWholeStory({
    doc,
    mode: "accept",
    styleResolver: null,
    numbering: null,
  });
  let incremental = EditorState.create({ schema, doc });
  for (const revisionId of [2, 3, 1])
    incremental = resolveRevision({
      state: incremental,
      revisionId,
      mode: "accept",
    });
  expect(wholeStory.failed).toBe(false);
  expect(incremental.doc.toJSON()).toStrictEqual(wholeStory.resolved.toJSON());
  const receiver =
    wholeStory.resolved.firstChild?.firstChild?.firstChild?.firstChild;
  expect(receiver?.attrs["paraId"]).toBe("10000003");
  expect(receiver?.textContent).toBe("xcell");
  expect(receiver?.firstChild?.attrs).toEqual(comment.attrs);
});
for (const [order, nodes] of [
  [
    "bookmark before reference",
    [
      schema.node("bookmarkBoundary", {
        type: "start",
        id: 8,
        name: "kept",
      }),
      schema.node("commentReference", { commentId: 9 }),
    ],
  ],
  [
    "reference before bookmark",
    [
      schema.node("commentReference", { commentId: 9 }),
      schema.node("bookmarkBoundary", {
        type: "start",
        id: 8,
        name: "kept",
      }),
    ],
  ],
] as const) {
  test(`whole-story accept preserves ${order} before a table`, () => {
    const doc = schema.node("doc", null, [
      paragraph("before"),
      schema.node("paragraph", { pPrMark: deletedParagraphMark }, nodes),
      table([row([cell("cell")])]),
    ]);

    const result = resolveWholeStory({
      doc,
      mode: "accept",
      styleResolver: null,
      numbering: null,
    });

    expect(result.failed).toBe(false);
    expect(result.resolved.childCount).toBe(2);
    const host = result.resolved.firstChild;
    expect(host?.content.content.map((node) => node.type.name)).toEqual([
      "text",
      ...nodes.map((node) => node.type.name),
    ]);
    expect(host?.child(1).attrs).toEqual(nodes[0]?.attrs);
    expect(host?.child(2).attrs).toEqual(nodes[1]?.attrs);
    expect(result.resolved.child(1)?.type.name).toBe("table");
  });
}

test("accepting a non-empty paragraph-mark deletion runs its content into the table", () => {
  const cellParagraph = paragraph("cell");
  const following = table([
    row([schema.node("tableCell", null, [cellParagraph])]),
  ]);
  const doc = schema.node("doc", null, [
    schema.node("paragraph", { pPrMark: deletedParagraphMark }, [
      schema.text("kept"),
    ]),
    following,
  ]);

  const result = resolveWholeStory({
    doc,
    mode: "accept",
    styleResolver: null,
    numbering: null,
  });

  expect(result.failed).toBe(false);
  expect(result.resolved.childCount).toBe(1);
  const survivor =
    result.resolved.firstChild?.firstChild?.firstChild?.firstChild;
  expect(survivor?.textContent).toBe("keptcell");
  expect(survivor?.attrs["paraId"]).toBe(cellParagraph.attrs["paraId"]);
  expect(survivor?.attrs["pPrMark"]).toBeNull();
});

const insertedParagraphMark = {
  kind: "ins",
  info: { id: 8, author: "Reviewer", date: "2026-10-21" },
} as const;

test("rejecting an empty inserted final paragraph after a table keeps it as the terminator", () => {
  const terminator = schema.node("paragraph", {
    pPrMark: insertedParagraphMark,
  });
  const doc = schema.node("doc", null, [
    paragraph("before"),
    table([row([cell("cell")])]),
    terminator,
  ]);

  const result = resolveWholeStory({
    doc,
    mode: "reject",
    styleResolver: null,
    numbering: null,
  });

  expect(result.failed).toBe(false);
  expect(result.resolved.childCount).toBe(3);
  expect(result.resolved.lastChild?.type.name).toBe("paragraph");
});

test("rejecting a terminal-table carrier a paragraph joins removes both once", () => {
  const inserted = (text: string, attrs: Record<string, unknown>) =>
    schema.node("paragraph", attrs, [
      schema.text(text, [schema.mark("insertion")]),
    ]);
  const doc = schema.node("doc", null, [
    paragraph("before"),
    table([row([cell("cell")])]),
    inserted("Invoice.", { pPrMark: insertedParagraphMark }),
    inserted("Schedule.", { reviewCarrier: "terminal-table" }),
  ]);

  const result = resolveWholeStory({
    doc,
    mode: "reject",
    styleResolver: null,
    numbering: null,
  });

  expect(result.failed).toBe(false);
  expect(result.resolved.lastChild?.type.name).toBe("table");
  const replayed = new Transform(doc);
  for (const step of result.steps) replayed.step(step);
  expect(replayed.doc.eq(result.resolved)).toBe(true);
  // Every position maps into the resolved story, the end onto its end.
  for (let position = 0; position <= doc.content.size; position++) {
    for (const association of [-1, 1] as const) {
      expect(result.mapping.map(position, association)).toBeLessThanOrEqual(
        result.resolved.content.size,
      );
    }
  }
  expect(result.mapping.map(doc.content.size)).toBe(
    result.resolved.content.size,
  );
});

test("reject removes orphan comment references before resolving paragraph marks", () => {
  const liveCommentId = 44;
  const liveComment = schema.node("paragraph", null, [
    schema.text("live", [schema.mark("comment", { commentId: liveCommentId })]),
    schema.node("rangeAnchor", {
      markers: [
        { type: "commentRangeStart", id: liveCommentId },
        { type: "commentRangeEnd", id: liveCommentId },
      ],
    }),
    schema.node("commentReference", { commentId: liveCommentId }),
  ]);
  const removedCommentId = 45;
  const inserted = schema.node(
    "paragraph",
    { pPrMark: insertedParagraphMark },
    [
      schema.text("discarded", [
        schema.mark("insertion"),
        schema.mark("comment", { commentId: removedCommentId }),
      ]),
      schema.node("commentReference", { commentId: removedCommentId }),
    ],
  );
  const followingTable = table([row([cell("cell")])]);
  const followingParagraph = paragraph("following");
  const doc = schema.node("doc", null, [
    paragraph("before"),
    liveComment,
    inserted,
    followingTable,
    followingParagraph,
  ]);

  const result = resolveWholeStory({
    doc,
    mode: "reject",
    styleResolver: null,
    numbering: null,
  });
  const tableSource = nodePosition(doc, "table");
  const paragraphSource = paragraphPosition(doc, "following");
  const tableFinal = nodePosition(result.resolved, "table");
  const cellTextSource = textPosition(doc, "cell");
  const cellTextFinal = textPosition(result.resolved, "cell");
  const paragraphFinal = paragraphPosition(result.resolved, "following");
  const commentReferences: number[] = [];
  const rangeAnchorIds: number[] = [];
  result.resolved.descendants((node) => {
    if (node.type.name === "commentReference")
      commentReferences.push(node.attrs["commentId"]);
    if (node.type.name === "rangeAnchor") {
      const attrs = readRangeAnchorAttrs(node);
      if (attrs.ok)
        rangeAnchorIds.push(
          ...attrs.value.markers
            .filter((marker) => marker.type === "commentRangeStart")
            .map(({ id }) => id),
        );
    }
    return true;
  });

  expect(result.failed).toBe(false);
  expect(result.resolved.childCount).toBe(4);
  expect(result.resolved.child(2)?.type.name).toBe("table");
  expect(tableFinal).toBeLessThan(tableSource);
  expect(result.mapping.map(cellTextSource, 1)).toBe(cellTextFinal);
  expect(result.mapping.map(paragraphSource, 1)).toBe(paragraphFinal);
  expect(commentReferences).toEqual([liveCommentId]);
  expect(rangeAnchorIds).toEqual([liveCommentId]);
  let replay = doc;
  for (const step of result.steps) {
    const applied = step.apply(replay);
    if (!applied.doc) return panic(applied.failed ?? "Resolution step failed");
    replay = applied.doc;
  }
  expect(replay.eq(result.resolved)).toBe(true);
  const fixedPoint = resolveWholeStory({
    doc: result.resolved,
    mode: "reject",
    styleResolver: null,
    numbering: null,
  });
  expect(fixedPoint.steps).toHaveLength(0);
  expect(fixedPoint.resolved.eq(result.resolved)).toBe(true);
});

// An inserted break's section never stood in the original: it goes with it.
test("rejecting an inserted boundary after a table takes its section with it", () => {
  const sectionProperties = { sectionStart: "nextPage", pageWidth: 10_000 };
  const doc = schema.node("doc", null, [
    table([row([cell("cell")])]),
    schema.node(
      "paragraph",
      { pPrMark: insertedParagraphMark, _sectionProperties: sectionProperties },
      [schema.text("before")],
    ),
    paragraph("after"),
  ]);

  const result = resolveWholeStory({
    doc,
    mode: "reject",
    styleResolver: null,
    numbering: null,
  });

  expect(result.failed).toBe(false);
  expect(result.resolved.lastChild?.textContent).toBe("beforeafter");
  expect(result.resolved.lastChild?.attrs["_sectionProperties"]).toBeNull();
});

test("rejecting an empty inserted final paragraph in a cell leaves the paragraph before it last", () => {
  const terminator = schema.node("paragraph", {
    pPrMark: insertedParagraphMark,
  });
  const doc = schema.node("doc", null, [
    table([
      row([schema.node("tableCell", null, [paragraph("text"), terminator])]),
    ]),
    paragraph("after"),
  ]);

  const result = resolveWholeStory({
    doc,
    mode: "reject",
    styleResolver: null,
    numbering: null,
  });

  expect(result.failed).toBe(false);
  const resolvedCell = result.resolved.firstChild?.firstChild?.firstChild;
  expect(resolvedCell?.childCount).toBe(1);
  expect(resolvedCell?.lastChild?.textContent).toBe("text");
});

test("rejecting the only paragraph of a cell keeps it as the cell terminator", () => {
  const terminator = schema.node("paragraph", {
    pPrMark: insertedParagraphMark,
  });
  const doc = schema.node("doc", null, [
    table([row([schema.node("tableCell", null, [terminator])])]),
    paragraph("after"),
  ]);

  const result = resolveWholeStory({
    doc,
    mode: "reject",
    styleResolver: null,
    numbering: null,
  });

  expect(result.failed).toBe(false);
  const resolvedCell = result.resolved.firstChild?.firstChild?.firstChild;
  expect(resolvedCell?.childCount).toBe(1);
  expect(resolvedCell?.firstChild?.type.name).toBe("paragraph");
});

describe("what a paragraph whose mark goes runs on into", () => {
  const info = { id: 9, author: "Reviewer", date: "2026-10-19" };
  const insertedMark = { kind: "ins", info };
  const rowRevision = {
    revisionId: 10,
    author: "Reviewer",
    date: "2026-10-19",
  };
  const kept = () => paragraph("kept");
  const standing = (attrs?: Record<string, unknown>) =>
    table([row([cell("Term")], attrs), row([cell("Value")])]);
  const inserted = () => table([row([cell("Added")], { trIns: rowRevision })]);
  const withInsertedMark = (content: PMNode["content"] | PMNode[]) =>
    schema.node("paragraph", { pPrMark: insertedMark }, content);
  const resolved = (blocks: PMNode[], mode: "accept" | "reject") => {
    const doc = schema.node("doc", null, blocks);
    const result = resolveWholeStory({
      doc,
      mode,
      styleResolver: null,
      numbering: null,
    });
    const replayed = new Transform(doc);
    for (const step of result.steps) replayed.step(step);
    expect(replayed.doc.eq(result.resolved)).toBe(true);
    const texts: string[] = [];
    result.resolved.descendants((node) => {
      if (node.type.name !== "paragraph") return true;
      texts.push(node.textContent);
      return false;
    });
    return texts;
  };

  test("a table the rejection removes does not stand in the way", () => {
    const without = [
      withInsertedMark([schema.text("Words ")]),
      standing(),
      kept(),
    ];
    const between = [
      withInsertedMark([schema.text("Words ")]),
      inserted(),
      standing(),
      kept(),
    ];
    expect(resolved(between, "reject")).toEqual(resolved(without, "reject"));
    expect(resolved(between, "reject")).toEqual([
      "Words Term",
      "Value",
      "kept",
    ]);
  });

  test("a table the rejection removes does not keep a paragraph from the next one", () => {
    const without = [
      withInsertedMark([schema.text("Words ")]),
      paragraph("next"),
    ];
    const between = [
      withInsertedMark([schema.text("Words ")]),
      inserted(),
      paragraph("next"),
    ];
    expect(resolved(between, "reject")).toEqual(resolved(without, "reject"));
    expect(resolved(between, "reject")).toEqual(["Words next"]);
  });

  test("a deleted first row stays under a rejection and takes the words", () => {
    expect(
      resolved(
        [
          withInsertedMark([schema.text("Words ")]),
          standing({ trDel: rowRevision }),
          kept(),
        ],
        "reject",
      ),
    ).toEqual(["Words Term", "Value", "kept"]);
  });

  test("an inserted first row keeps the paragraph in its place under an acceptance", () => {
    expect(
      resolved(
        [
          schema.node("paragraph", { pPrMark: deletedParagraphMark }, [
            schema.text("Words "),
          ]),
          standing({ trIns: rowRevision }),
          kept(),
        ],
        "accept",
      ),
    ).toEqual(["Words ", "Term", "Value", "kept"]);
  });

  test("a first row that goes keeps the paragraph in its place", () => {
    expect(
      resolved(
        [
          withInsertedMark([schema.text("Words ")]),
          standing({ trIns: rowRevision }),
          kept(),
        ],
        "reject",
      ),
    ).toEqual(["Words ", "Value", "kept"]);
  });

  test("a paragraph a deletion nested in an insertion empties does not stand in the way", () => {
    const insertion = schema.mark("insertion", {
      revisionId: 11,
      author: "Reviewer",
    });
    const nested = schema.mark("deletion", {
      revisionId: 12,
      author: "Reviewer",
      _docxRevisionAncestors: [
        {
          type: "insertion",
          revisionId: 11,
          author: "Reviewer",
          outerWrapperCount: 0,
        },
      ],
    });
    const emptied = withInsertedMark([
      schema.text("A ", [insertion]),
      schema.text("new", [nested]),
      schema.text(" one", [insertion]),
    ]);
    const heading = () => withInsertedMark([schema.text("Heading ")]);
    expect(
      resolved([heading(), emptied, standing(), kept()], "reject"),
    ).toEqual(resolved([heading(), standing(), kept()], "reject"));
    expect(resolved([heading(), standing(), kept()], "reject")).toEqual([
      "Heading Term",
      "Value",
      "kept",
    ]);
  });
});
