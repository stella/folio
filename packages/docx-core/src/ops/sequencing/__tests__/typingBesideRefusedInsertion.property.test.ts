/**
 * A paragraph inserted after one a concurrent edit deletes is refused, which
 * decides nothing about typing the same peer has pending in the paragraph that
 * follows: it fares as it would without the insertion, whatever wrappers and
 * range markers stand around them. Undoing the insertion gives back the
 * document exactly, with and without the typing.
 */
import { panic } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../../test/arbitraryValue";
import { coverageSample } from "../../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import {
  type BlockContent,
  type Document,
  NO_READER_CAPTURES,
  type Paragraph,
} from "../../../model/document";
import { applyDocumentOps } from "../../apply";
import { equalForStaleness } from "../../equality";
import { formatParaId, type IdLease, type IdLeaseKind } from "../../idLease";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
} from "../../types";
import { createClient } from "../client";
import type { DocumentBatch } from "../envelope";
import { createSequencer } from "../sequencer";

const ANCHOR = "10000003";
const NEIGHBOUR = "10000004";

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const wrapped = (
  kind: "sdt" | "customXml",
  content: BlockContent[],
): BlockContent =>
  kind === "sdt"
    ? { type: "blockSdt", properties: { sdtType: "richText" }, content }
    : {
        type: "blockCustomXml",
        openingXml: '<w:customXml w:element="clause">',
        closingXml: "</w:customXml>",
        content,
      };

const marker = (id: number): BlockContent[] => [
  { type: "bookmarkStart", id, name: `mark${String(id)}` },
  { type: "bookmarkEnd", id },
];

const holder = fc.constantFrom("body", "sdt", "customXml");
const scenario = fc.record({
  anchorIn: holder,
  neighbourIn: holder,
  /** What stands between the anchor and its neighbour, in order. */
  between: fc.array(fc.constantFrom("marker", "sdt", "customXml"), {
    maxLength: 2,
  }),
  markerEndsWrapper: fc.boolean(),
  /** Whether the paragraph before the anchor has a pending mark. */
  afterPendingMark: fc.boolean(),
  closed: fc.boolean(),
  tracked: fc.boolean(),
  typingTracked: fc.boolean(),
  inFlight: fc.boolean(),
  offset: fc.nat({ max: 9 }),
});
type Scenario = ArbitraryValue<typeof scenario>;

const baseOf = (picked: Scenario): Document => {
  const first: Paragraph = {
    ...paragraph("10000002", "First"),
    ...(picked.afterPendingMark
      ? { pPrMark: { kind: "del", info: { id: 5, author: "Editor" } } }
      : {}),
  };
  const anchored: BlockContent[] = [
    first,
    paragraph(ANCHOR, "Anchor"),
    ...(picked.markerEndsWrapper ? marker(1) : []),
  ];
  const neighbour = paragraph(NEIGHBOUR, "Neighbour");
  return {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: {
        content: [
          paragraph("10000001", "Opening"),
          ...(picked.anchorIn === "body"
            ? anchored
            : [wrapped(picked.anchorIn, anchored)]),
          ...picked.between.flatMap((kind, index) =>
            kind === "marker" ? marker(index + 2) : [wrapped(kind, [])],
          ),
          ...(picked.neighbourIn === "body"
            ? [neighbour]
            : [wrapped(picked.neighbourIn, [neighbour])]),
          ...(picked.closed ? [paragraph("10000005", "Closing")] : []),
        ],
      },
    },
  };
};

const leasedStart = (lease: IdLease, kind: IdLeaseKind): number =>
  lease.blocks.find((block) => block.kind === kind)?.start ??
  panic(`The edit needs its ${kind} lease.`);

const batchOf = (
  opId: string,
  actor: string,
  ops: readonly DocumentOp[],
): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId,
  actor,
  baseRev: 0,
  ops,
});

const DELETION: DocumentOp = {
  type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
  story: OP_STORIES.MAIN,
  blockIds: [ANCHOR],
};

const editsOf = (picked: Scenario, lease: IdLease) => {
  const revision = leasedStart(lease, "revision");
  const stamp = (id: number) => ({
    id,
    author: "Writer",
    date: "2026-01-02T00:00:00.000Z",
  });
  const insertion: DocumentOp = {
    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
    story: OP_STORIES.MAIN,
    at: { type: "after", blockId: ANCHOR },
    blocks: [
      paragraph(formatParaId(leasedStart(lease, "paragraph")), "Inserted"),
    ],
    ...(picked.tracked
      ? {
          revision: stamp(revision),
          newIds: {
            revision: Array.from({ length: 16 }, (_, at) => revision + 1 + at),
            control: [],
          },
        }
      : {}),
  };
  const typing: DocumentOp = {
    type: DOCUMENT_OP_TYPES.INSERT_TEXT,
    at: {
      story: OP_STORIES.MAIN,
      blockId: NEIGHBOUR,
      offset: picked.offset,
    },
    text: "typed",
    runProps: INHERIT_RUN_PROPS,
    ...(picked.typingTracked ? { revision: stamp(revision + 20) } : {}),
  };
  return { insertion, typing };
};

/**
 * What a peer holds once the deletion of the anchor reaches it, with its
 * typing pending after the insertion or alone.
 */
const afterDeletion = (
  picked: Scenario,
  pending: "insertionAndTyping" | "typing",
) => {
  const base = baseOf(picked);
  const authority = createSequencer(base);
  const lease = authority.grantIdLease("writer").unwrap();
  const { insertion, typing } = editsOf(picked, lease);
  const client = createClient(base);
  if (pending === "insertionAndTyping")
    client.enqueue(batchOf("insertion", "writer", [insertion])).unwrap();
  client.enqueue(batchOf("typing", "writer", [typing])).unwrap();
  const sent = picked.inFlight ? client.nextSubmission() : undefined;
  const deleted = authority.submit(batchOf("deletion", "other", [DELETION]));
  if (deleted.type !== "ack") throw deleted.reason;
  const answer = sent === undefined ? undefined : authority.submit(sent);
  for (const broadcast of authority.broadcasts)
    client.receiveBroadcast(broadcast).unwrap();
  if (answer?.type === "reject") client.receiveReject(answer);
  if (answer?.type === "ack") client.receiveAck(answer);
  const next = client.nextSubmission();
  if (next !== undefined) {
    const typed = authority.submit(next);
    if (typed.type !== "ack") throw typed.reason;
  }
  return {
    refused: client.notices.map(({ opId }) => opId),
    local: client.document,
    sequenced: authority.document,
  };
};

const keepsTyping = (picked: Scenario): void => {
  const alone = afterDeletion(picked, "typing");
  const beside = afterDeletion(picked, "insertionAndTyping");
  // An insertion in flight is answered after the typing pending behind it.
  expect(beside.refused.toSorted()).toEqual(["insertion", ...alone.refused]);
  expect(equalForStaleness(beside.sequenced, alone.sequenced)).toBe(true);
  expect(equalForStaleness(beside.local, beside.sequenced)).toBe(true);
};

const undoesExactly = (picked: Scenario): void => {
  const base = baseOf(picked);
  const lease = createSequencer(base).grantIdLease("writer").unwrap();
  const { insertion, typing } = editsOf(picked, lease);
  const inserted = applyDocumentOps(base, [insertion]).unwrap();
  const undone = applyDocumentOps(inserted.document, inserted.inverse).unwrap();
  expect(undone.document).toStrictEqual(base);
  expect(
    applyDocumentOps(undone.document, undone.inverse).unwrap().document,
  ).toStrictEqual(inserted.document);

  const typed = applyDocumentOps(inserted.document, [typing]).unwrap().document;
  const withTyping = applyDocumentOps(typed, inserted.inverse).unwrap();
  expect(withTyping.document).toStrictEqual(
    applyDocumentOps(base, [typing]).unwrap().document,
  );
  expect(
    applyDocumentOps(withTyping.document, withTyping.inverse).unwrap().document,
  ).toStrictEqual(typed);
};

test(
  "a refused insertion leaves typing beside it as it would fare alone",
  async () => {
    await assertProperty(fc.property(scenario, keepsTyping), {
      numRuns: 300,
      id: "a refused insertion leaves typing beside it alone",
    });
  },
  propertyTestTimeout(30_000),
);

test(
  "undoing the insertion is exact with and without typing beside it",
  async () => {
    await assertProperty(fc.property(scenario, undoesExactly), {
      numRuns: 300,
      id: "undoing an insertion beside typing is exact",
    });
  },
  propertyTestTimeout(30_000),
);

test("the cases reach every wrapper, marker and insertion kind", async () => {
  const sample = await coverageSample(scenario, 200);
  for (const place of ["anchorIn", "neighbourIn"] as const)
    expect(new Set(sample.map((picked) => picked[place])).size).toBe(3);
  expect(new Set(sample.flatMap(({ between }) => between)).size).toBe(3);
  for (const flag of [
    "markerEndsWrapper",
    "afterPendingMark",
    "closed",
    "tracked",
    "typingTracked",
    "inFlight",
  ] as const)
    expect(new Set(sample.map((picked) => picked[flag])).size).toBe(2);
  // Deleting the anchor moves a marker right after it into the neighbour, which
  // refuses typing there by itself; past a wrapper's end or another block it
  // does not.
  const kept = sample.filter(
    (picked) => afterDeletion(picked, "typing").refused.length === 0,
  );
  expect(kept.length).toBeGreaterThan(sample.length / 2);
  expect(kept.some(({ between }) => between.includes("marker"))).toBe(true);
  expect(kept.some(({ markerEndsWrapper }) => markerEndsWrapper)).toBe(true);
});
