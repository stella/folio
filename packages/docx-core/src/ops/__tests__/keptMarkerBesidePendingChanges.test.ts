/**
 * A range marker kept from a rejected insertion inside a link, a wrapper or a
 * content control, with other pending changes to that container beside it.
 * Whatever is decided on each change, every order of deciding them, one at a
 * time or as two batches, leaves the marker in the same place.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { KEPT_CUTS, projectReview } from "../../../../../test/reviewProjection";
import type {
  Document,
  Hyperlink,
  ParagraphContent,
  TextFormatting,
} from "../../model/document";
import { applyDocumentOp } from "../apply";
import { normalizeForOps } from "../contract";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const { ACCEPT, REJECT } = REVISION_DECISIONS;
const BLOCK = "00000001";
const NO_FORMATTING: TextFormatting = {};

/** Content every one of the containers holds. */
type Content = Hyperlink["children"][number];

const text = (value: string): Content => ({
  type: "run",
  content: [{ type: "text", text: value }],
});
const marker: Content = {
  type: "bookmarkStart",
  id: 1,
  name: "Range",
};

type Container = (content: Content[]) => ParagraphContent;

const link = (children: Content[]): ParagraphContent => ({
  type: "hyperlink",
  rId: "rId9",
  href: "https://example.org",
  children,
});
const wrapper = (content: Content[]): Content => ({
  type: "inlineWrapper",
  kind: "bidi",
  control: "embedding",
  content,
});
const control = (content: ParagraphContent[]): ParagraphContent => ({
  type: "inlineSdt",
  properties: { sdtType: "richText", id: 7 },
  content,
});

const CONTAINERS = [
  ["a link", link],
  ["a wrapper", wrapper],
  ["a content control", control],
  ["a wrapper in a link", (content) => link([wrapper(content)])],
  ["a link in a content control", (content) => control([link(content)])],
] as const satisfies readonly (readonly [string, Container])[];

type Edit = Extract<
  DocumentOp,
  {
    type:
      | typeof DOCUMENT_OP_TYPES.INSERT_TEXT
      | typeof DOCUMENT_OP_TYPES.INSERT_CONTENT
      | typeof DOCUMENT_OP_TYPES.DELETE_RANGE;
  }
>;

const at = (offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId: BLOCK,
  offset,
});
const typed = (offset: number, value: string): Edit => ({
  type: DOCUMENT_OP_TYPES.INSERT_TEXT,
  at: at(offset),
  text: value,
  runProps: NO_FORMATTING,
});
const inserted = (offset: number, content: ParagraphContent): Edit => ({
  type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
  at: at(offset),
  slice: { content: [content], openStart: 0, openEnd: 0 },
});
const deleted = (from: number, to: number): Edit => ({
  type: DOCUMENT_OP_TYPES.DELETE_RANGE,
  from: at(from),
  to: at(to),
});

const permutations = <T>(items: readonly T[]): T[][] =>
  items.length <= 1
    ? [[...items]]
    : items.flatMap((item, index) =>
        permutations(items.filter((_, other) => other !== index)).map((rest) =>
          [item].concat(rest),
        ),
      );

const stamp = (index: number) => ({
  id: index + 1,
  author: "C",
  date: `2026-03-04T05:00:0${index}Z`,
});

/** The ids of the revisions each operation of the run left, by operation. */
const idsByOperation = (document: Document, count: number): number[][] => {
  const ids = Array.from({ length: count }, () => new Set<number>());
  const dates = ids.map((_, index) => stamp(index).date);
  const visit = (value: unknown): void => {
    if (Array.isArray(value)) {
      for (const item of value) visit(item);
      return;
    }
    if (typeof value !== "object" || value === null) return;
    const info: unknown = Reflect.get(value, "info");
    if (typeof info === "object" && info !== null) {
      const id: unknown = Reflect.get(info, "id");
      const made = dates.findIndex(
        (date) => date === Reflect.get(info, "date"),
      );
      if (typeof id === "number") ids[made]?.add(id);
    }
    for (const child of Object.values(value)) visit(child);
  };
  visit(document.package.document.content);
  return ids.map((set) => Array.from(set));
};

const tracked = (
  content: ParagraphContent[],
  operations: readonly Edit[],
): Document => {
  let document = normalizeForOps({
    package: {
      document: { content: [{ type: "paragraph", paraId: BLOCK, content }] },
    },
  });
  for (const [index, operation] of operations.entries()) {
    const applied = applyDocumentOp(document, {
      ...operation,
      revision: stamp(index),
      newIds: {
        revision: Array.from({ length: 9 }, (_, id) => 100 * (index + 1) + id),
        control: [10 * (index + 1) + 1000, 10 * (index + 1) + 1001],
      },
    });
    if (applied.isErr()) throw applied.error;
    document = applied.value.document;
  }
  return document;
};

type Vector = readonly RevisionDecision[];

const vectorsOf = (length: number): Vector[] =>
  Array.from({ length: 2 ** length }, (_, mask) =>
    Array.from({ length }, (_unused, index) =>
      Math.floor(mask / 2 ** index) % 2 === 0 ? ACCEPT : REJECT,
    ),
  );

/** Every order of every decision in `vectors` gives one document each. */
const expectOneDocument = (
  pending: Document,
  vectors: readonly Vector[],
): void => {
  const count = vectors.at(0)?.length ?? panic("A run has decisions.");
  expect(idsByOperation(pending, count).every(({ length }) => length > 0)).toBe(
    true,
  );
  const decide = (
    document: Document,
    operations: readonly number[],
    decision: RevisionDecision,
  ): Document => {
    const ids = idsByOperation(document, count);
    const revisionIds = operations.flatMap((index) => ids[index] ?? []);
    if (revisionIds.length === 0) return document;
    const resolved = applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds,
      decision,
    });
    if (resolved.isErr()) throw resolved.error;
    return resolved.value.document;
  };
  const project = (document: Document) =>
    projectReview({ document, projection: "π′", keptCuts: KEPT_CUTS.COMPARED });
  for (const vector of vectors) {
    const deciding = (decision: RevisionDecision) =>
      vector.flatMap((made, index) => (made === decision ? [index] : []));
    const accepting = { operations: deciding(ACCEPT), decision: ACCEPT };
    const rejecting = { operations: deciding(REJECT), decision: REJECT };
    const single = vector.map((decision, index) => ({
      operations: [index],
      decision,
    }));
    const results = [
      [accepting, rejecting],
      [rejecting, accepting],
      ...permutations(single),
    ].map((order) => {
      let document = pending;
      for (const { operations, decision } of order)
        document = decide(document, operations, decision);
      return project(document);
    });
    const [first, ...rest] = results;
    for (const result of rest)
      expect({ vector, result }).toStrictEqual({ vector, result: first });
  }
};

describe("a marker kept between two pending deletions of its container", () => {
  const DELETIONS = [
    ["the first half, then the rest", deleted(0, 2), deleted(2, 4)],
    ["the second half, then the rest", deleted(2, 4), deleted(0, 2)],
    ["the first half, then all", deleted(0, 2), deleted(0, 4)],
    ["the second half, then all", deleted(2, 4), deleted(0, 4)],
  ] as const;
  for (const [name, container] of CONTAINERS.slice(0, 4))
    for (const [order, first, second] of DELETIONS)
      for (const place of [0, 1, 2])
        test(`${name}, deleting ${order}, the marker put in as change ${place + 1}`, () => {
          const operations = [first, second].toSpliced(
            place,
            0,
            inserted(2, container([marker])),
          );
          // With one deletion rejected, its piece of the container stands.
          const vectors = vectorsOf(operations.length).filter((vector) =>
            vector.some((made, index) => index !== place && made === REJECT),
          );
          expectOneDocument(
            tracked([container([text("abcd")])], operations),
            vectors,
          );
        });
});

describe("a marker kept beside text typed into its container, and text typed beside that", () => {
  for (const [name, container] of CONTAINERS)
    for (const side of ["before", "after"] as const)
      test(`${name}, typed ${side} it`, () => {
        const content = [text("a"), marker];
        const operations =
          side === "before"
            ? [
                typed(0, "x"),
                inserted(0, container(content)),
                typed(0, "x"),
                typed(0, "x"),
              ]
            : [
                typed(0, "x"),
                inserted(1, container(content.toReversed())),
                typed(2, "x"),
                typed(3, "x"),
              ];
        expectOneDocument(
          tracked([], operations),
          vectorsOf(operations.length),
        );
      });
});
