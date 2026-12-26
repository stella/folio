/**
 * Two people edit one short paragraph at once, one of them splitting it, each
 * edit one batch, as replacing a selection is. In both orders each client
 * ends on the sequencer's document, and the one sequenced last shows it
 * before its own answer arrives. Two operations sent as one batch also land
 * as the same two sent one after the other.
 *
 * Either half of a split may take the new id here, or the split says nothing
 * of it and the place in the paragraph decides; the editor's Enter gives
 * it to the first, so a room of editors reaches only that one.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { itemAt } from "../../../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import { NO_READER_CAPTURES } from "../../../model/content";
import type { Document } from "../../../model/document";
import { storyParagraphs } from "../../blocks";
import { formatParaId } from "../../ids";
import { paragraphLength } from "../../offsets";
import { storyBody } from "../../stories";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  SPLIT_HALVES,
  type SplitHalf,
} from "../../types";
import { applyBatch } from "../applyBatch";
import { createClient } from "../client";
import type { DocumentBatch } from "../envelope";
import { createSequencer } from "../sequencer";
import { transformBatch } from "../transform";

const PARAGRAPH = "10000001";
const story = OP_STORIES.MAIN;

const base = (text: string): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        {
          type: "paragraph",
          paraId: PARAGRAPH,
          content:
            text === ""
              ? []
              : [{ type: "run", content: [{ type: "text", text }] }],
        },
      ],
    },
  },
});

const at = (blockId: string, offset: number) => ({
  story,
  blockId,
  offset,
  zeroWidthBefore: 0,
});

const upTo = (end: number) => Array.from({ length: end + 1 }, (_, k) => k);

type Alphabet = { letter: string; newBlockId: string };

/** Every insertion, deletion and split a person can make in `document`. */
const editsOf = (
  document: Document,
  { letter, newBlockId }: Alphabet,
): DocumentOp[] =>
  storyParagraphs(storyBody(document, story)).flatMap(({ paragraph }) => {
    const blockId = paragraph.paraId ?? panic("Every paragraph has an id.");
    const offsets = upTo(paragraphLength(paragraph));
    const insertions = offsets.map((offset): DocumentOp => ({
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: at(blockId, offset),
      slice: {
        content: [{ type: "run", content: [{ type: "text", text: letter }] }],
        openStart: 0,
        openEnd: 0,
      },
    }));
    const breaks = offsets.flatMap((offset) =>
      [{}, ...Object.values(SPLIT_HALVES).map((newHalf) => ({ newHalf }))].map(
        ({ newHalf }: { newHalf?: SplitHalf }): DocumentOp => {
          const split = {
            type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
            at: at(blockId, offset),
            newBlockId,
          };
          return newHalf === undefined
            ? split
            : Object.assign(split, { newHalf });
        },
      ),
    );
    const deletions = offsets.flatMap((offset) =>
      offsets.slice(offset + 1).map((end): DocumentOp => ({
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: at(blockId, offset),
        to: at(blockId, end),
      })),
    );
    return insertions.concat(breaks, deletions);
  });

type Edit = readonly DocumentOp[];

const oneOperation = (document: Document, alphabet: Alphabet): Edit[] =>
  editsOf(document, alphabet).map((op) => [op]);

const twoOperations = (document: Document, alphabet: Alphabet): Edit[] =>
  editsOf(document, alphabet).flatMap((first) =>
    editsOf(applyBatch(document, [first]).unwrap().document, {
      ...alphabet,
      letter: alphabet.letter.toLowerCase(),
    })
      .filter(
        ({ type }) =>
          type !== DOCUMENT_OP_TYPES.SPLIT_BLOCK || type !== first.type,
      )
      .map((second) => [first, second]),
  );

const splits = (edit: Edit) =>
  edit.some(({ type }) => type === DOCUMENT_OP_TYPES.SPLIT_BLOCK);

const shown = (document: Document) =>
  storyParagraphs(storyBody(document, story)).map(({ paragraph }) => [
    paragraph.paraId,
    paragraph.content,
  ]);

type Difference = {
  text: string;
  edits: readonly [Edit, Edit];
  shows: unknown;
  held: unknown;
};

/**
 * Where a client and the sequencer differ once both edits are answered, or
 * where the client whose edit came second showed another document than it got
 * before its own edit was answered.
 */
const differences = (text: string, edits: readonly [Edit, Edit]) => {
  const document = base(text);
  const found: Difference[] = [];
  for (const order of [
    [0, 1],
    [1, 0],
  ] as const) {
    const sequencer = createSequencer(document);
    const people = edits.map((ops, index) => {
      sequencer.grantIdLease(`person-${index}`).unwrap();
      const batch: DocumentBatch = {
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: `edit-${index}`,
        actor: `person-${index}`,
        baseRev: 0,
        ops,
      };
      const client = createClient(document);
      client.enqueue(batch).unwrap();
      return { batch, client, sent: client.nextSubmission() };
    });
    let expected: ReturnType<typeof shown> | undefined;
    for (const index of order) {
      const { client, sent } = itemAt(people, index);
      if (index === order[1] && client.notices.length === 0)
        expected = shown(client.document);
      const before = sequencer.headRev;
      const answer = sequencer.submit(sent ?? panic("The edit is sent."));
      const sequenced = sequencer.broadcasts.at(-1);
      if (sequencer.headRev > before && sequenced !== undefined)
        for (const person of people)
          person.client.receiveBroadcast(sequenced).unwrap();
      if (answer.type === "ack") client.receiveAck(answer);
      else {
        client.receiveReject(answer);
        expected = undefined;
      }
    }
    const held = shown(sequencer.document);
    if (expected !== undefined && !Bun.deepEquals(expected, held))
      found.push({
        text,
        edits,
        shows: expected,
        held,
      });
    for (const { client } of people)
      if (!Bun.deepEquals(shown(client.document), held))
        found.push({
          text,
          edits,
          shows: shown(client.document),
          held,
        });
  }
  return found;
};

/**
 * Where an edit of two operations moves over another edit differently than
 * the two made one after the other do.
 */
const sequencedApart = (
  text: string,
  [mine, theirs]: readonly [Edit, Edit],
): Difference[] => {
  const document = base(text);
  const documents = [[mine], mine.map((op) => [op])].map((batches) => {
    const sequencer = createSequencer(document);
    const submit = (actor: string, ops: Edit, name: string, baseRev = 0) =>
      sequencer.submit({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: `${actor}-${name}`,
        actor,
        baseRev,
        ops,
      }).type === "ack";
    for (const actor of ["person-0", "person-1"])
      sequencer.grantIdLease(actor).unwrap();
    const client = createClient(document);
    for (const [index, ops] of batches.entries())
      client
        .enqueue({
          schema: DOCUMENT_OP_SCHEMA_VERSION,
          opId: `person-0-${index}`,
          actor: "person-0",
          baseRev: 0,
          ops,
        })
        .unwrap();
    if (!submit("person-1", theirs, "other")) return undefined;
    client.receiveBroadcast(itemAt(sequencer.broadcasts, -1)).unwrap();
    return client.notices.length === 0 ? shown(client.document) : undefined;
  });
  const [once, apart] = documents;
  return once === undefined ||
    apart === undefined ||
    Bun.deepEquals(once, apart)
    ? []
    : [
        {
          text,
          edits: [mine, theirs],
          shows: once,
          held: apart,
        },
      ];
};

const alphabets = (document: Document): [Alphabet, Alphabet] => {
  const sequencer = createSequencer(document);
  const leased = (actor: string) =>
    formatParaId(
      sequencer
        .grantIdLease(actor)
        .unwrap()
        .blocks.find(({ kind }) => kind === "paragraph")?.start ??
        panic("A lease holds paragraph ids."),
    );
  return [
    { letter: "P", newBlockId: leased("person-0") },
    { letter: "V", newBlockId: leased("person-1") },
  ];
};

for (const text of ["", "a", "ab"])
  test(`both clients follow the sequencer from ${JSON.stringify(text)}`, () => {
    const document = base(text);
    const [mine, theirs] = alphabets(document);
    const found: Difference[] = [];
    for (const edit of [
      ...oneOperation(document, mine),
      ...twoOperations(document, mine),
    ])
      for (const other of oneOperation(document, theirs))
        if (splits(edit) || splits(other))
          found.push(
            ...differences(text, [edit, other]),
            ...sequencedApart(text, [edit, other]),
          );
    expect(found).toEqual([]);
  }, 30_000);

/** The half the split of `edit` makes in `document`. */
const madeHalf = (document: Document, edit: Edit): SplitHalf => {
  const effect = applyBatch(document, edit)
    .unwrap()
    .effects.find(({ type }) => type === DOCUMENT_OP_TYPES.SPLIT_BLOCK);
  return effect?.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK
    ? effect.newHalf
    : panic("The edit splits a paragraph.");
};

const statingHalf = (edit: Edit, newHalf: SplitHalf): Edit =>
  edit.map((op) =>
    op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK
      ? { type: op.type, at: op.at, newBlockId: op.newBlockId, newHalf }
      : op,
  );

/**
 * Where `edit` lands when rebased over `other`, or undefined if refused. A
 * split that states no half keeps the one it made where it was written: read
 * again where it lands, it could mean the other. So the sequencer refuses a
 * late one, and a client states the half before it keeps an edit pending.
 */
const landing = (
  document: Document,
  edit: Edit,
  other: Edit,
  half: SplitHalf,
) => {
  const applied = applyBatch(document, other).unwrap();
  const batch = (actor: string, ops: Edit): DocumentBatch => ({
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    opId: actor,
    actor,
    baseRev: 0,
    ops,
  });
  const moved = transformBatch(
    batch("person-0", edit),
    [{ ...batch("person-1", other), revision: 1, effects: applied.effects }],
    { splitLengths: [applied.splitLengths] },
  );
  if (moved.isErr()) return undefined;
  const landed = applyBatch(
    applied.document,
    statingHalf(moved.value.ops, half),
  );
  return landed.isOk() ? shown(landed.value.document) : undefined;
};

for (const text of ["", "a", "ab"])
  test(`a split naming no half lands as one that states it from ${JSON.stringify(text)}`, () => {
    const document = base(text);
    const [mine, theirs] = alphabets(document);
    const found: unknown[] = [];
    let landed = 0;
    for (const edit of twoOperations(document, mine)) {
      if (
        !edit.some(
          (op) =>
            op.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK &&
            op.newHalf === undefined,
        )
      )
        continue;
      const half = madeHalf(document, edit);
      for (const other of oneOperation(document, theirs)) {
        const lands = landing(document, edit, other, half);
        const expected = landing(
          document,
          statingHalf(edit, half),
          other,
          half,
        );
        if (lands === undefined) continue;
        landed += 1;
        if (!Bun.deepEquals(lands, expected))
          found.push({ edit, other, lands, expected });
      }
    }
    expect(found).toEqual([]);
    expect(landed).toBeGreaterThan(0);
  }, 30_000);

/** An edit of as many operations as `choices` holds, each made in turn. */
const editBy = (
  start: Document,
  alphabet: Alphabet,
  choices: readonly number[],
): Edit => {
  const edit: DocumentOp[] = [];
  let document = start;
  for (const [index, choice] of choices.entries()) {
    const open = editsOf(document, {
      ...alphabet,
      letter: String.fromCodePoint(
        (alphabet.letter.codePointAt(0) ?? 0) + index,
      ),
    }).filter(
      ({ type }) => type !== DOCUMENT_OP_TYPES.SPLIT_BLOCK || !splits(edit),
    );
    const op =
      open[choice % open.length] ?? panic("Every document takes text.");
    edit.push(op);
    document = applyBatch(document, [op]).unwrap().document;
  }
  return edit;
};

const law = fc.property(
  fc.constantFrom("", "a", "ab", "abc"),
  fc.array(fc.nat(60), { minLength: 1, maxLength: 4 }),
  fc.array(fc.nat(60), { minLength: 1, maxLength: 3 }),
  (text, first, second) => {
    const document = base(text);
    const [mine, theirs] = alphabets(document);
    const edits = [
      editBy(document, mine, first),
      editBy(document, theirs, second),
    ] as const;
    expect(differences(text, edits)).toEqual([]);
  },
);

test(
  "both clients follow the sequencer over longer edits",
  async () => {
    await assertProperty(law, {
      id: "both clients follow the sequencer over longer edits",
      numRuns: 300,
    });
  },
  propertyTestTimeout(20_000),
);
