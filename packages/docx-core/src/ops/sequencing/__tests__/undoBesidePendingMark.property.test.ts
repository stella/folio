/**
 * Undoing an insertion while other peers delete the paragraph it followed and
 * mark the one before can leave a pending mark on the paragraph that ends its
 * container. Every peer holds the same document whatever the order, and the
 * mark is decided with no text lost and undone and redone exactly.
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
import { applyDocumentOp, applyDocumentOps } from "../../apply";
import {
  hasContainerFinalParagraphMark,
  storyBody,
  storyParagraphs,
} from "../../blocks";
import { validateOpsDocument } from "../../contract";
import { equalForStaleness } from "../../equality";
import { formatParaId } from "../../idLease";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  type OpStory,
  REVISION_DECISIONS,
} from "../../types";
import { createClient } from "../client";
import { createSequencer } from "../sequencer";

const MARKED = "10000002";
const ANCHOR = "10000003";
const PLACES = ["body", "control", "cell", "footnote"] as const;
type Place = (typeof PLACES)[number];

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const scenario = fc.record({
  place: fc.constantFrom(...PLACES),
  kind: fc.constantFrom("ins", "del"),
  /** Whether the mark is there from the start or another peer adds it. */
  mark: fc.constantFrom("standing", "concurrent"),
  order: fc.shuffledSubarray(["undo", "deletion", "mark"] as const, {
    minLength: 3,
  }),
  decision: fc.constantFrom(
    REVISION_DECISIONS.ACCEPT,
    REVISION_DECISIONS.REJECT,
  ),
});
type Scenario = ArbitraryValue<typeof scenario>;

const storyOf = (place: Place): OpStory =>
  place === "footnote" ? { kind: "footnote", id: 1 } : OP_STORIES.MAIN;

const documentOf = (place: Place, blocks: BlockContent[]): Document => {
  const opening = paragraph("10000001", "Opening");
  switch (place) {
    case "body":
      return {
        package: {
          readerCaptures: NO_READER_CAPTURES,
          document: { content: [opening, ...blocks] },
        },
      };
    case "control":
      return {
        package: {
          readerCaptures: NO_READER_CAPTURES,
          document: {
            content: [
              opening,
              {
                type: "blockSdt",
                properties: { sdtType: "richText", id: 70 },
                content: blocks,
              },
            ],
          },
        },
      };
    case "cell":
      return {
        package: {
          readerCaptures: NO_READER_CAPTURES,
          document: {
            content: [
              {
                type: "table",
                rows: [
                  {
                    type: "tableRow",
                    cells: [{ type: "tableCell", content: blocks }],
                  },
                ],
              },
              opening,
            ],
          },
        },
      };
    case "footnote":
      return {
        package: {
          readerCaptures: NO_READER_CAPTURES,
          document: {
            content: [
              {
                ...opening,
                content: [
                  { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
                ],
              },
            ],
          },
          footnotes: [{ type: "footnote", id: 1, content: blocks }],
        },
      };
    default:
      return place satisfies never;
  }
};

/** The document every peer ends with, and whether a final mark is pending. */
const settle = (picked: Scenario) => {
  const { place, kind, mark, order } = picked;
  const story = storyOf(place);
  const info = (id: number) => ({
    id,
    author: "Editor",
    date: "2026-01-02T00:00:00.000Z",
  });
  const marked: Paragraph = {
    ...paragraph(MARKED, "Marked"),
    ...(mark === "standing" ? { pPrMark: { kind, info: info(7) } } : {}),
  };
  const base = documentOf(place, [marked, paragraph(ANCHOR, "Anchor")]);
  const authority = createSequencer(base);
  const leasedStart = (
    actor: string,
    wanted: "paragraph" | "revision",
  ): number =>
    authority
      .grantIdLease(actor)
      .unwrap()
      .blocks.find((block) => block.kind === wanted)?.start ??
    panic(`The edit needs its ${wanted} lease.`);
  const insertion: DocumentOp = {
    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
    story,
    at: { type: "after", blockId: ANCHOR },
    blocks: [
      paragraph(formatParaId(leasedStart("undo", "paragraph")), "Inserted"),
    ],
  };
  const { inverse } = applyDocumentOp(base, insertion).unwrap();
  const inserted = authority.submit({
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    opId: "insertion",
    actor: "undo",
    baseRev: 0,
    ops: [insertion],
  });
  if (inserted.type !== "ack") throw inserted.reason;

  const markId = mark === "standing" ? 7 : leasedStart("mark", "revision");
  const edits = {
    undo: inverse,
    deletion: [
      { type: DOCUMENT_OP_TYPES.DELETE_BLOCKS, story, blockIds: [ANCHOR] },
    ],
    mark: [
      {
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
        story,
        blockId: MARKED,
        expected: {},
        review: { pPrMark: { kind, info: info(markId) } },
      },
    ],
  } satisfies Record<string, readonly DocumentOp[]>;
  const peers = order
    .filter((actor) => actor !== "mark" || mark === "concurrent")
    .map((actor) => {
      const client = createClient(base);
      for (const broadcast of authority.broadcasts)
        client.receiveBroadcast(broadcast).unwrap();
      client
        .enqueue({
          schema: DOCUMENT_OP_SCHEMA_VERSION,
          opId: actor,
          actor,
          baseRev: client.headRev,
          ops: edits[actor],
        })
        .unwrap();
      return { actor, client };
    });
  const answered = peers.map(({ actor, client }) => ({
    actor,
    client,
    answer: authority.submit(
      client.nextSubmission() ?? panic("The edit was not sent."),
    ),
  }));
  for (const { client, answer } of answered) {
    for (const broadcast of authority.broadcasts)
      client.receiveBroadcast(broadcast).unwrap();
    if (answer.type === "reject") client.receiveReject(answer);
    else client.receiveAck(answer);
  }
  const { document } = authority;
  const body = storyBody(document, story);
  return {
    story,
    document,
    peers: answered.map(({ client }) => client.document),
    /** The undo is taken whatever else was sequenced before it. */
    undone: answered.some(
      ({ actor, answer }) => actor === "undo" && answer.type === "ack",
    ),
    markId,
    endsPending: storyParagraphs(body).some((location) =>
      hasContainerFinalParagraphMark(body, location),
    ),
  };
};

const textIn = (document: Document, story: OpStory): string =>
  storyParagraphs(storyBody(document, story))
    .flatMap(({ paragraph: { content } }) =>
      content.flatMap((node) =>
        node.type === "run"
          ? node.content.flatMap((leaf) =>
              leaf.type === "text" ? [leaf.text] : [],
            )
          : [],
      ),
    )
    .join("");

test(
  "peers agree on a mark an undo leaves at the end, and it is decided exactly",
  async () => {
    await assertProperty(
      fc.property(scenario, (picked) => {
        const settled = settle(picked);
        expect(settled.undone).toBe(true);
        for (const peer of settled.peers)
          expect(equalForStaleness(peer, settled.document)).toBe(true);
        expect(validateOpsDocument(settled.document).isOk()).toBe(true);
        if (!settled.endsPending) return;
        const { document, story, markId } = settled;
        const decided = applyDocumentOp(document, {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story,
          revisionIds: [markId],
          decision: picked.decision,
        }).unwrap();
        expect(textIn(decided.document, story)).toBe(textIn(document, story));
        const undone = applyDocumentOps(
          decided.document,
          decided.inverse,
        ).unwrap();
        expect(undone.document).toStrictEqual(document);
        expect(
          applyDocumentOps(undone.document, undone.inverse).unwrap().document,
        ).toStrictEqual(decided.document);
      }),
      { numRuns: 300, id: "an undo beside a pending mark settles" },
    );
  },
  propertyTestTimeout(30_000),
);

test("the cases leave a standing and a concurrent mark at the end of every container", async () => {
  const ended = (await coverageSample(scenario, 300)).filter(
    (picked) => settle(picked).endsPending,
  );
  expect(new Set(ended.map(({ place, mark }) => `${place} ${mark}`)).size).toBe(
    PLACES.length * 2,
  );
  expect(new Set(ended.map(({ kind }) => kind)).size).toBe(2);
});
