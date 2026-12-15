import { panic } from "better-result";
/**
 * A record that holds nothing, such as an empty link, is markup of its own.
 * Two tracked edits beside, around or of such records leave them standing
 * whatever is decided about the edits, in whichever order, one at a time or
 * at once: what must stand is read from the pending document and the
 * decisions, not from another resolution.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, ParagraphContent, Run } from "../../model/document";
import { applyDocumentOp } from "../apply";
import { childNodes, type InlineNode } from "../leaves";
import { isAddedRevision, isTrackedWrapper } from "../review";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

setDefaultTimeout(propertyTestTimeout(60_000));

const BLOCK_ID = "00000001";
const DATES = ["2026-03-04T05:00:00Z", "2026-03-04T05:00:01Z"] as const;

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const RECORDS = {
  link: (content: Run[], _id: number): ParagraphContent => ({
    type: "hyperlink",
    rId: "rId9",
    href: "https://example.org",
    children: content,
  }),
  "text-direction wrapper": (content: Run[]): ParagraphContent => ({
    type: "inlineWrapper",
    kind: "bidi",
    control: "embedding",
    content,
  }),
  "content control": (content: Run[], id: number): ParagraphContent => ({
    type: "inlineSdt",
    properties: { sdtType: "richText", id, tag: "clause" },
    content,
  }),
} as const;
type RecordOf = (content: Run[], id: number) => ParagraphContent;

const SOURCES: readonly ((record: RecordOf) => ParagraphContent[])[] = [
  (record) => [run("t"), record([], 1), record([run("ab")], 2)],
  (record) => [record([run("ab")], 1), record([], 2), run("t")],
  (record) => [record([run("ab")], 1), record([], 2), record([run("cd")], 3)],
  (record) => [run("t"), record([run("ab")], 1)],
];

type Edit =
  | { kind: "delete"; from: number; to: number }
  | { kind: "type"; at: number }
  | { kind: "insertEmpty"; at: number };

const offset = fc.integer({ min: 0, max: 4 });
const editArbitrary: fc.Arbitrary<Edit> = fc.oneof(
  fc
    .tuple(offset, offset)
    .filter(([from, to]) => from < to)
    .map(([from, to]): Edit => ({ kind: "delete", from, to })),
  offset.map((at): Edit => ({ kind: "type", at })),
  offset.map((at): Edit => ({ kind: "insertEmpty", at })),
);

const opFor = (edit: Edit, index: number, record: RecordOf): DocumentOp => {
  const at = (position: number) => ({
    story: OP_STORIES.MAIN,
    blockId: BLOCK_ID,
    offset: position,
  });
  const tracked = {
    newIds: {
      revision: Array.from({ length: 12 }, (_, id) => 1000 + index * 100 + id),
      control: Array.from({ length: 6 }, (_, id) => 5000 + index * 100 + id),
    },
    revision: {
      id: index + 1,
      author: "Reviewer",
      date: DATES[index] ?? panic("Each edit has a date."),
    },
  };
  switch (edit.kind) {
    case "delete":
      return {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: at(edit.from),
        to: at(edit.to),
        ...tracked,
      };
    case "type":
      return {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: at(edit.at),
        text: index === 0 ? "x" : "y",
        runProps: {},
        ...tracked,
      };
    case "insertEmpty":
      return {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: at(edit.at),
        slice: {
          content: [record([], 100 + index)],
          openStart: 0,
          openEnd: 0,
        },
        ...tracked,
      };
    default: {
      const unhandled: never = edit;
      return unhandled;
    }
  }
};

const contentOf = (document: Document): readonly InlineNode[] => {
  const paragraph = document.package.document.content.at(0);
  return paragraph?.type === "paragraph"
    ? paragraph.content
    : panic("The document holds its paragraph.");
};

type Standing = {
  /** Every character with the records around it. */
  text: string[];
  /** How many empty records stand after that many characters. */
  empty: Map<string, number>;
};

/** What stands of `nodes` once each change is decided as `decided` says. */
const standingIn = (
  nodes: readonly InlineNode[],
  decided: ReadonlyMap<string, RevisionDecision>,
): Standing => {
  const standing: Standing = { text: [], empty: new Map() };
  const visit = (node: InlineNode, around: string): void => {
    if (isTrackedWrapper(node)) {
      const decision =
        decided.get(node.info.date ?? "") ?? panic("Every change is decided.");
      const accepted = decision === REVISION_DECISIONS.ACCEPT;
      if (isAddedRevision(node) !== accepted) return;
      for (const child of node.content) visit(child, around);
      return;
    }
    if (node.type === "text") {
      for (const character of node.text)
        standing.text.push(`${around} ${character}`);
      return;
    }
    const children = childNodes(node) ?? [];
    const path = node.type === "run" ? around : `${around}/${node.type}`;
    if (children.length === 0) {
      const place = `${standing.text.length}${path}`;
      standing.empty.set(place, (standing.empty.get(place) ?? 0) + 1);
    }
    for (const child of children) visit(child, path);
  };
  for (const node of nodes) visit(node, "");
  return standing;
};

const resolved = (
  document: Document,
  edits: readonly number[],
  decision: RevisionDecision,
): Document => {
  const dates = new Set<string | undefined>(edits.map((edit) => DATES[edit]));
  const ids = new Set<number>();
  const collect = (node: InlineNode): void => {
    if (isTrackedWrapper(node) && dates.has(node.info.date))
      ids.add(node.info.id);
    for (const child of childNodes(node) ?? []) collect(child);
  };
  for (const node of contentOf(document)) collect(node);
  if (ids.size === 0) return document;
  return applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [...ids],
    decision,
  }).unwrap().document;
};

const DECISIONS = Object.values(REVISION_DECISIONS);

const expectKept = (
  kind: keyof typeof RECORDS,
  source: (record: RecordOf) => ParagraphContent[],
  edits: readonly [Edit, Edit],
): void => {
  const record: RecordOf = RECORDS[kind];
  let pending: Document = {
    package: {
      document: {
        content: [
          { type: "paragraph", paraId: BLOCK_ID, content: source(record) },
        ],
      },
    },
  };
  for (const [index, edit] of edits.entries()) {
    const applied = applyDocumentOp(pending, opFor(edit, index, record));
    if (applied.isErr()) return;
    pending = applied.value.document;
  }
  for (const first of DECISIONS)
    for (const second of DECISIONS) {
      const expected = standingIn(
        contentOf(pending),
        new Map([
          [DATES[0], first],
          [DATES[1], second],
        ]),
      );
      const results = {
        "first, then second": resolved(
          resolved(pending, [0], first),
          [1],
          second,
        ),
        "second, then first": resolved(
          resolved(pending, [1], second),
          [0],
          first,
        ),
        ...(first === second
          ? { "at once": resolved(pending, [0, 1], first) }
          : {}),
      };
      for (const [order, result] of Object.entries(results)) {
        const standing = standingIn(contentOf(result), new Map());
        const lost = [...expected.empty].filter(
          ([place, count]) => (standing.empty.get(place) ?? 0) < count,
        );
        expect({ order, first, second, text: standing.text, lost }).toEqual({
          order,
          first,
          second,
          text: expected.text,
          lost: [],
        });
      }
    }
};

const PROPERTY =
  "two edits, every decision, order and batching: no empty link, text-direction wrapper or content control is lost, and no character leaves its records";

test(PROPERTY, () => {
  assertProperty(
    fc.property(
      fc.constantFrom("link", "text-direction wrapper", "content control"),
      fc.constantFrom(...SOURCES),
      fc.tuple(editArbitrary, editArbitrary),
      expectKept,
    ),
    { id: PROPERTY, numRuns: 400 },
  );
});
