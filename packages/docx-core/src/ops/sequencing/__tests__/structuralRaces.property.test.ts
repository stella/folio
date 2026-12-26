/**
 * Two peers racing on the structure of one document: splits of a paragraph
 * and of what those splits leave, section settings beside the removal of a
 * section break, and comments created, answered and deleted at once, with
 * undo and redo between them. Batches reach the authority in any order and
 * answers arrive delayed and reordered.
 *
 * After every batch the authority sequences:
 * - the split paragraph's text is whole and in order;
 * - a section setting is on the section its author chose, or nowhere;
 * - every comment is held once, with its reference, a reply beside its
 *   parent, and no comment takes an id another one had.
 * Every peer ends on the authority's document.
 */
import { panic } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../../test/arbitraryValue";
import { itemAt } from "../../../../../../test/itemAt";
import { checkCoverageSample } from "../../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import {
  type Document,
  NO_READER_CAPTURES,
  type Paragraph,
} from "../../../model/document";
import { sectionBreaks } from "../../../model/sectionGroups";
import { applyDocumentOps } from "../../apply";
import { storyBody, storyParagraphs } from "../../blocks";
import {
  compileEditorIntent,
  createEditorIntentIdAllocator,
} from "../../editorIntent";
import { equalForStaleness } from "../../equality";
import { introducedIds, leasedIdCensus, trimIdLease } from "../../idLease";
import { leafSpans } from "../../leaves";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
} from "../../types";
import { createClient } from "../client";
import type { DocumentBatch, SequencedBatch } from "../envelope";
import { type BatchSubmission, createSequencer } from "../sequencer";
import { compileCanonicalEdit, type EditAuthor } from "./canonicalEdits";

const PEERS = 2;
const SPLIT_TEXT = "0123456789";
const FINAL_SECTION = "final";
const BREAKS = ["10000002", "10000004"] as const;

const paragraph = (
  paraId: string,
  text: string,
  marginTop?: number,
): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
  ...(marginTop === undefined ? {} : { sectionProperties: { marginTop } }),
});

/** Three sections; only the first paragraph holds digits. */
const base = (): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        paragraph("10000001", SPLIT_TEXT),
        paragraph(BREAKS[0], "First end", 1),
        paragraph("10000003", "Second"),
        paragraph(BREAKS[1], "Second end", 2),
        paragraph("10000005", "Last"),
      ],
      finalSectionProperties: { marginTop: 3 },
    },
  },
});

const KINDS = [
  "split",
  "split",
  "section",
  "section",
  "removeBreak",
  "comment",
  "reply",
  "deleteComment",
  "undo",
] as const;
type Kind = (typeof KINDS)[number];

const stepArbitrary = fc.oneof(
  {
    weight: 5,
    arbitrary: fc.record({
      type: fc.constant("edit" as const),
      peer: fc.nat({ max: PEERS - 1 }),
      kind: fc.constantFrom(...KINDS),
      a: fc.nat({ max: 1000 }),
      b: fc.nat({ max: 1000 }),
    }),
  },
  {
    weight: 3,
    arbitrary: fc.record({
      type: fc.constant("submit" as const),
      peer: fc.nat({ max: PEERS - 1 }),
    }),
  },
  {
    weight: 4,
    arbitrary: fc.record({
      type: fc.constant("deliver" as const),
      seed: fc.nat({ max: 1000 }),
    }),
  },
);
type Step = ArbitraryValue<typeof stepArbitrary>;

type Peer = {
  author: EditAuthor;
  client: ReturnType<typeof createClient>;
  /** What undoes this peer's last edit, while nothing followed it. */
  last: { inverse: readonly DocumentOp[]; left: Document } | undefined;
};
type Delivery = { peer: number } & (
  | { type: "result"; result: BatchSubmission }
  | { type: "broadcast"; batch: SequencedBatch }
);
/** The section a setting was made for, and the value it set. */
type SectionChoice = { endpoint: string; marginTop: number };

type Coverage = Record<
  "splits" | "sections" | "comments",
  { concurrent: number }
>;
const emptyCoverage = (): Coverage => ({
  splits: { concurrent: 0 },
  sections: { concurrent: 0 },
  comments: { concurrent: 0 },
});

const sectionsOf = (document: Document) => [
  ...sectionBreaks(document.package.document.content).map(
    ({ paragraph: { paraId }, properties }) => ({
      endpoint: paraId ?? panic("Every section end has an id."),
      marginTop: properties.marginTop,
    }),
  ),
  {
    endpoint: FINAL_SECTION,
    marginTop: document.package.document.finalSectionProperties?.marginTop,
  },
];

const leavesOf = (document: Document) =>
  storyParagraphs(storyBody(document, OP_STORIES.MAIN)).flatMap(
    ({ paragraph: { content } }) => leafSpans(content).map(({ node }) => node),
  );

const digitsOf = (document: Document): string =>
  storyParagraphs(storyBody(document, OP_STORIES.MAIN))
    .flatMap(({ paragraph: { content } }) =>
      content.flatMap((item) =>
        item.type === "run"
          ? item.content.map((leaf) => (leaf.type === "text" ? leaf.text : ""))
          : [],
      ),
    )
    .join("")
    .replaceAll(/\D/gu, "");

const wire = <T>(value: T): T => structuredClone(value);

/** The operations of one edit, and the section it chose if it sets one. */
const compile = (
  { client, author, last }: Peer,
  { kind, a, b }: Extract<Step, { type: "edit" }>,
  serial: number,
): { ops: readonly DocumentOp[]; choice?: SectionChoice } | undefined => {
  const { document } = client;
  switch (kind) {
    case "split":
    case "comment":
    case "reply":
    case "deleteComment": {
      const ops = compileCanonicalEdit(
        document,
        author,
        {
          kind,
          a,
          b,
          suggest: false,
          // Two in three splits cut the first piece of the split paragraph.
          ...(kind === "split" && b % 3 > 0 ? { focus: true as const } : {}),
        },
        serial,
      );
      return ops === undefined ? undefined : { ops };
    }
    case "section": {
      const sections = sectionsOf(document);
      const sectionIndex = a % sections.length;
      const chosen = sections.at(sectionIndex);
      if (chosen === undefined) return panic("The index is in range.");
      const marginTop = 1000 + serial;
      return {
        ops: [
          {
            type: DOCUMENT_OP_TYPES.SET_SECTION_PROPS,
            sectionIndex,
            patch: { marginTop },
          },
        ],
        choice: { endpoint: chosen.endpoint, marginTop },
      };
    }
    case "removeBreak": {
      const intent = {
        type: "deleteParagraphs" as const,
        story: OP_STORIES.MAIN,
        blockIds: [BREAKS[a % BREAKS.length] ?? BREAKS[0]],
      };
      const leased =
        author.lease === undefined ? {} : { idLease: author.lease };
      const { newIds } = author
        .allocate(document, intent, author.lease)
        .unwrap();
      const compiled = compileEditorIntent(document, {
        intent,
        mode: { type: "editing", newIds, ...leased },
      });
      return compiled.isOk() ? { ops: compiled.value.ops } : undefined;
    }
    case "undo":
      return last?.left === document ? { ops: last.inverse } : undefined;
    default: {
      const exhaustive: never = kind;
      return exhaustive;
    }
  }
};

const simulate = (steps: readonly Step[], coverage: Coverage): void => {
  const document = base();
  const sequencer = createSequencer(document);
  const team = Array.from({ length: PEERS }, (_, index): Peer => {
    const actor = `actor-${index}`;
    return {
      author: {
        actor,
        tag: String(index),
        lease: sequencer.grantIdLease(actor).unwrap(),
        allocate: createEditorIntentIdAllocator(),
      },
      client: createClient(document),
      last: undefined,
    };
  });
  const deliveries: Delivery[] = [];
  const kinds = new Map<string, Kind>();
  const choices = new Map<string, SectionChoice>();
  const commentDates = new Map<number, string | undefined>();
  let serial = 10;

  const check = (opId: string): void => {
    const { document: current } = sequencer;
    expect(digitsOf(current)).toBe(SPLIT_TEXT);
    const choice = choices.get(opId);
    if (choice !== undefined)
      expect(
        sectionsOf(current).filter(
          ({ marginTop }) => marginTop === choice.marginTop,
        ),
      ).toEqual([choice]);
    const comments = current.package.document.comments ?? [];
    const ids = comments.map(({ id }) => id).toSorted((x, y) => x - y);
    expect(new Set(ids).size).toBe(ids.length);
    expect(
      leavesOf(current)
        .flatMap((node) => (node.type === "commentReference" ? [node.id] : []))
        .toSorted((x, y) => x - y),
    ).toEqual(ids);
    for (const { id, date, parentId } of comments) {
      if (parentId !== undefined) expect(ids).toContain(parentId);
      if (commentDates.has(id)) expect(date).toBe(commentDates.get(id));
      commentDates.set(id, date);
    }
  };

  const submit = (index: number): void => {
    const batch = team.at(index)?.client.nextSubmission();
    if (batch === undefined) return;
    const tail = sequencer.broadcasts.slice(batch.baseRev);
    const result = sequencer.submit(wire(batch));
    deliveries.push({ peer: index, type: "result", result });
    const familyOf = (opId: string): keyof Coverage | undefined => {
      switch (kinds.get(opId)) {
        case "split":
          return "splits";
        case "section":
        case "removeBreak":
          return "sections";
        case "comment":
        case "reply":
        case "deleteComment":
          return "comments";
        default:
          return undefined;
      }
    };
    const family = familyOf(batch.opId);
    if (
      family !== undefined &&
      tail.some(({ opId }) => familyOf(opId) === family)
    )
      coverage[family].concurrent += 1;
    if (result.type === "reject") return;
    check(batch.opId);
    const broadcast = sequencer.broadcasts.at(-1);
    if (broadcast === undefined) return panic("The batch was sequenced.");
    for (let peer = 0; peer < PEERS; peer += 1)
      deliveries.push({ peer, type: "broadcast", batch: wire(broadcast) });
  };

  const deliver = (seed: number): void => {
    const event = deliveries.splice(seed % deliveries.length, 1).at(0);
    const client = team.at(event?.peer ?? PEERS)?.client;
    if (event === undefined || client === undefined) return;
    if (event.type === "broadcast")
      client.receiveBroadcast(event.batch).unwrap();
    else if (event.result.type === "ack") client.receiveAck(event.result);
    else client.receiveReject(event.result);
  };

  const edit = (step: Extract<Step, { type: "edit" }>): void => {
    const peer = itemAt(team, step.peer);
    const compiled = compile(peer, step, serial);
    if (compiled === undefined || compiled.ops.length === 0) return;
    const batch: DocumentBatch = {
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      opId: `edit-${serial++}`,
      actor: peer.author.actor,
      baseRev: peer.client.headRev,
      ops: compiled.ops,
    };
    const before = peer.client.document;
    const queued = peer.client.enqueue(wire(batch)).unwrap();
    const left = peer.client.document;
    kinds.set(batch.opId, step.kind);
    if (compiled.choice !== undefined) choices.set(batch.opId, compiled.choice);
    peer.last = {
      inverse: applyDocumentOps(before, queued.ops).unwrap().inverse,
      left,
    };
    if (peer.author.lease !== undefined)
      peer.author = {
        ...peer.author,
        lease: trimIdLease(
          peer.author.lease,
          introducedIds(leasedIdCensus(before), leasedIdCensus(left)),
        ),
      };
  };

  for (const step of steps) {
    switch (step.type) {
      case "edit":
        edit(step);
        break;
      case "submit":
        submit(step.peer);
        break;
      case "deliver":
        if (deliveries.length > 0) deliver(step.seed);
        break;
      default: {
        const exhaustive: never = step;
        return exhaustive;
      }
    }
  }
  for (
    let rounds = 0;
    deliveries.length > 0 ||
    team.some(({ client }) => client.pending.length > 0);
    rounds += 1
  ) {
    expect(rounds).toBeLessThan(10_000);
    for (let index = 0; index < PEERS; index += 1) submit(index);
    if (deliveries.length > 0) deliver(rounds * 7919);
  }
  for (const { client } of team)
    expect(equalForStaleness(client.document, sequencer.document)).toBe(true);
};

const law = (coverage: Coverage) =>
  fc.property(
    fc.array(stepArbitrary, { minLength: 8, maxLength: 40 }),
    (steps) => simulate(steps, coverage),
  );

const edit = (peer: number, kind: Kind, a = 0, b = 0): Step => ({
  type: "edit",
  peer,
  kind,
  a,
  b,
});
const submit = (peer: number): Step => ({ type: "submit", peer });
const DELIVER_ALL: readonly Step[] = Array.from({ length: 12 }, () => ({
  type: "deliver",
  seed: 0,
}));

const EXAMPLES: [Step[]][] = [
  // Each peer splits the paragraph, then a piece its own split left.
  [
    [
      edit(0, "split", 4, 1),
      edit(0, "split", 2, 1),
      edit(1, "split", 7, 1),
      edit(1, "split", 3, 1),
      submit(1),
      submit(0),
    ],
  ],
  // The first break goes while the other peer sets the section after it.
  [[edit(0, "removeBreak", 0), edit(1, "section", 1), submit(0), submit(1)]],
  [[edit(0, "removeBreak", 0), edit(1, "section", 1), submit(1), submit(0)]],
  // Both peers set one section.
  [[edit(0, "section", 1), edit(1, "section", 1), submit(0), submit(1)]],
  // A thread is deleted while the other peer answers it.
  [
    [
      edit(0, "comment", 2),
      submit(0),
      ...DELIVER_ALL,
      edit(0, "deleteComment"),
      edit(1, "reply"),
      submit(0),
      submit(1),
    ],
  ],
  // A comment goes, its author adds another, and the deletion is undone.
  [
    [
      edit(0, "comment", 2),
      submit(0),
      ...DELIVER_ALL,
      edit(1, "deleteComment"),
      submit(1),
      ...DELIVER_ALL,
      edit(0, "comment", 4),
      edit(1, "undo"),
      submit(0),
      submit(1),
    ],
  ],
];

test(
  "racing splits, section settings and comments keep what each peer chose",
  async () => {
    await assertProperty(law(emptyCoverage()), {
      numRuns: 120,
      examples: EXAMPLES,
      id: "structural races between two peers",
    });
    const coverage = emptyCoverage();
    await checkCoverageSample(law(coverage), 24, {
      map: ([steps], index) => {
        const [race] = itemAt(EXAMPLES, index % EXAMPLES.length);
        return [[...race, ...steps]] satisfies [Step[]];
      },
    });
    expect(coverage.splits.concurrent).toBeGreaterThan(0);
    expect(coverage.sections.concurrent).toBeGreaterThan(0);
    expect(coverage.comments.concurrent).toBeGreaterThan(0);
  },
  propertyTestTimeout(60_000),
);
