import { panic } from "better-result";
/**
 * A record that holds nothing, such as an empty link, is markup of its own.
 * Two tracked edits of one paragraph leave it standing whatever is decided
 * about them, in either order or at once: what must stand is read from the
 * pending document and the decisions, not from another resolution.
 *
 * Covered: typed text with the formatting beside it or its own, an inserted
 * record (empty or filled; like the paragraph's, with other attributes or of
 * another kind), a deletion and a formatting change, at every offset and place
 * among the records without text there. Not covered: an insertion of several
 * records or one left open, an empty record at the edge of a nested one, and
 * two authored empty records side by side.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, ParagraphContent, Run } from "../../model/document";
import { applyDocumentOp } from "../apply";
import { childNodes, type InlineNode, zeroWidthLeavesAt } from "../leaves";
import { paragraphLength } from "../offsets";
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

const run = (text: string, hidden = false): Run => ({
  type: "run",
  ...(hidden ? { formatting: { hidden } } : {}),
  content: [{ type: "text", text }],
});

type RecordOf = (...content: Run[]) => ParagraphContent;

const link =
  (rId: string, href: string): RecordOf =>
  (...children) => ({ type: "hyperlink", rId, href, children });
const direction =
  (control: "embedding" | "override"): RecordOf =>
  (...content) => ({ type: "inlineWrapper", kind: "bidi", control, content });
const control =
  (tag: string): RecordOf =>
  (...content) => ({
    type: "inlineSdt",
    properties: { sdtType: "richText", tag },
    content,
  });

const ALIKE_LINK = link("rId9", "https://example.org");
const ALIKE_DIRECTION = direction("embedding");

type Records = Record<"alike" | "otherAttributes" | "otherKind", RecordOf>;

const RECORDS = {
  link: {
    alike: ALIKE_LINK,
    otherAttributes: link("rId8", "https://example.com"),
    otherKind: ALIKE_DIRECTION,
  },
  "text-direction wrapper": {
    alike: ALIKE_DIRECTION,
    otherAttributes: direction("override"),
    otherKind: ALIKE_LINK,
  },
  "content control": {
    alike: control("clause"),
    otherAttributes: control("other"),
    otherKind: ALIKE_LINK,
  },
} as const satisfies Record<string, Records>;

const SOURCES: readonly ((records: Records) => ParagraphContent[])[] = [
  ({ alike }) => [run("t"), alike(), alike(run("ab"))],
  ({ alike }) => [alike(run("ab")), alike(), run("t")],
  ({ alike }) => [alike(run("ab")), alike(), alike(run("cd"))],
  ({ alike }) => [run("t"), alike(run("ab")), run("u")],
  ({ alike }) => [alike(run("abc"))],
  ({ alike }) => [alike(run("a"), run("b", true)), run("t")],
  ({ alike, otherKind }) => [alike(run("ab")), otherKind(), alike(run("c"))],
  ({ alike, otherAttributes }) => [
    alike(run("ab")),
    otherAttributes(),
    run("t"),
  ],
  ({ alike }) => [run("t"), alike(), run("u")],
];

/** An offset, and how many of the records without text there stand before. */
type Place = { offset: number; before: number };
type Edit =
  | { kind: "delete" | "format"; from: Place; to: Place }
  | { kind: "type"; at: Place; ownFormatting: boolean }
  | { kind: "insert"; at: Place; record: keyof Records; filled: boolean };

const place: fc.Arbitrary<Place> = fc.record({
  offset: fc.nat({ max: 5 }),
  before: fc.nat({ max: 2 }),
});
const editArbitrary: fc.Arbitrary<Edit> = fc.oneof(
  fc.record({
    kind: fc.constantFrom("delete", "delete", "format"),
    from: place,
    to: place,
  }),
  fc.record({
    kind: fc.constant("type"),
    at: place,
    ownFormatting: fc.boolean(),
  }),
  fc.record({
    kind: fc.constant("insert"),
    at: place,
    record: fc.constantFrom("alike", "alike", "otherAttributes", "otherKind"),
    filled: fc.boolean(),
  }),
);

const contentOf = (document: Document): readonly InlineNode[] => {
  const paragraph = document.package.document.content.at(0);
  return paragraph?.type === "paragraph"
    ? paragraph.content
    : panic("The document holds its paragraph.");
};

const opFor = (
  document: Document,
  edit: Edit,
  index: number,
  records: Records,
): DocumentOp => {
  const paragraph = document.package.document.content.at(0);
  if (paragraph?.type !== "paragraph")
    return panic("The document holds its paragraph.");
  const length = paragraphLength(paragraph);
  const placed = ({ offset, before }: Place): Place => {
    const at = offset % (length + 1);
    const places = zeroWidthLeavesAt(paragraph.content, at).length + 1;
    return { offset: at, before: before % places };
  };
  const at = ({ offset, before }: Place) => ({
    story: OP_STORIES.MAIN,
    blockId: BLOCK_ID,
    offset,
    zeroWidthBefore: before,
  });
  const tracked = {
    newIds: {
      revision: Array.from({ length: 24 }, (_, id) => 1000 + index * 100 + id),
      control: Array.from({ length: 12 }, (_, id) => 5000 + index * 100 + id),
    },
    revision: {
      id: index + 1,
      author: "Reviewer",
      date: DATES[index] ?? panic("Each edit has a date."),
    },
  };
  const typed = index === 0 ? "x" : "y";
  switch (edit.kind) {
    case "delete":
    case "format": {
      const [from, to] = [placed(edit.from), placed(edit.to)].toSorted(
        (a, b) => a.offset - b.offset || a.before - b.before,
      );
      if (from === undefined || to === undefined)
        return panic("A range has two ends.");
      return edit.kind === "delete"
        ? {
            type: DOCUMENT_OP_TYPES.DELETE_RANGE,
            from: at(from),
            to: at(to),
            ...tracked,
          }
        : {
            type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
            from: at(from),
            to: at(to),
            patch: { bold: true },
            ...tracked,
          };
    }
    case "type":
      return {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: at(placed(edit.at)),
        text: typed,
        runProps: edit.ownFormatting ? { hidden: true } : {},
        ...tracked,
      };
    case "insert":
      return {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: at(placed(edit.at)),
        slice: {
          content: [records[edit.record](...(edit.filled ? [run(typed)] : []))],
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

type Standing = {
  /** Every character with the records around it. */
  text: string[];
  /** How many empty records stand after that many characters. */
  empty: Map<string, number>;
};

/** A record by what makes two of them alike. */
const recordName = (node: InlineNode): string => {
  switch (node.type) {
    case "hyperlink":
      return `${node.type} ${node.href}`;
    case "inlineWrapper":
      return `${node.type} ${node.kind === "bidi" ? node.control : node.kind}`;
    case "inlineSdt":
      return `${node.type} ${node.properties.tag}`;
    default:
      return node.type;
  }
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
    if (node.type === "run") {
      for (const child of children) visit(child, around);
      return;
    }
    const path = `${around}/${recordName(node)}`;
    if (children.length === 0) {
      const at = `${standing.text.length}${path}`;
      standing.empty.set(at, (standing.empty.get(at) ?? 0) + 1);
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
    if (node.type === "run")
      for (const { info } of node.propertyChanges ?? [])
        if (dates.has(info.date)) ids.add(info.id);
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
  source: (records: Records) => ParagraphContent[],
  edits: readonly [Edit, Edit],
): void => {
  const records = RECORDS[kind];
  let pending: Document = {
    package: {
      document: {
        content: [
          { type: "paragraph", paraId: BLOCK_ID, content: source(records) },
        ],
      },
    },
  };
  for (const [index, edit] of edits.entries()) {
    const applied = applyDocumentOp(
      pending,
      opFor(pending, edit, index, records),
    );
    // An empty range, or one a pending change refuses, makes no case.
    fc.pre(applied.isOk());
    pending = applied.unwrap().document;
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
          ([at, count]) => (standing.empty.get(at) ?? 0) < count,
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

test("two edits of one paragraph, each of one record, text, deletion or formatting: no empty link, text-direction wrapper or content control is lost in any decision, order or batching", async () => {
  await assertProperty(
    fc.property(
      fc.constantFrom("link", "text-direction wrapper", "content control"),
      fc.constantFrom(...SOURCES),
      fc.tuple(editArbitrary, editArbitrary),
      expectKept,
    ),
    {
      id: "two edits of one paragraph, each of one record, text, deletion or formatting: no empty link, text-direction wrapper or content control is lost in any decision, order or batching",
      numRuns: 1500,
    },
  );
});
