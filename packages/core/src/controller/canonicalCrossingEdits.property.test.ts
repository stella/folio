/**
 * Two or three people type and delete in one paragraph, directly or as
 * suggestions, while what they send crosses in any order. Every character
 * typed is one of a kind, so a lost or doubled one shows by itself.
 *
 * They also split it and type over a selection as one edit.
 *
 * What nobody took away again stands once in every editor and in the room,
 * every editor shows the same text, letters typed one after another keep
 * their order, and the caret of a person whose last edit
 * was typing stands right after it.
 */

import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  type CrossingPeer,
  openCrossingRoom,
  paragraphDocument,
  type PeerMode,
} from "./__tests__/crossingPeers";

setDefaultTimeout(propertyTestTimeout(60_000));

const SEED = "............";
/** Typed characters, each used once. */
const LETTERS = Array.from({ length: 52 }, (_, index) =>
  String.fromCodePoint((index < 26 ? 65 : 97 - 26) + index),
);

type Step =
  | { type: "type"; peer: number; at: number | "caret" }
  /** Type over a selection, as one edit. */
  | { type: "replace"; peer: number; at: number; length: number }
  | { type: "backspace"; peer: number }
  | { type: "enter"; peer: number; at: "caret" | "end" }
  | { type: "delete"; peer: number; at: number; length: number }
  | { type: "deliver"; hop: number }
  | { type: "deliverAll" };

const stepArbitrary: fc.Arbitrary<Step> = fc.oneof(
  {
    weight: 6,
    arbitrary: fc.record({
      type: fc.constant("type" as const),
      peer: fc.nat(2),
      at: fc.constant("caret" as const),
    }),
  },
  {
    weight: 3,
    arbitrary: fc.record({
      type: fc.constant("type" as const),
      peer: fc.nat(2),
      at: fc.nat(40),
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("backspace" as const),
      peer: fc.nat(2),
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("enter" as const),
      peer: fc.nat(2),
      at: fc.constantFrom("caret" as const, "end"),
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("replace" as const),
      peer: fc.nat(2),
      // Often everything, as "select all" does.
      at: fc.oneof(fc.constant(0), fc.nat(40)),
      length: fc.oneof(fc.constant(40), fc.integer({ min: 1, max: 40 })),
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("delete" as const),
      peer: fc.nat(2),
      at: fc.nat(40),
      length: fc.integer({ min: 1, max: 5 }),
    }),
  },
  {
    weight: 4,
    arbitrary: fc.record({
      type: fc.constant("deliver" as const),
      hop: fc.nat(8),
    }),
  },
  {
    weight: 1,
    arbitrary: fc.constant({ type: "deliverAll" as const }),
  },
);

/** Edits made and delivered as `steps` say, then everything delivered. */
const typesAcross = async (
  modes: readonly PeerMode[],
  steps: readonly Step[],
  seed = SEED,
): Promise<void> => {
  const room = await openCrossingRoom({ document: paragraphDocument(seed) });
  const people: CrossingPeer[] = [];
  for (const [index, mode] of modes.entries())
    people.push(await room.join(`person-${index}`, mode));
  const typed: string[] = [];
  const typedBy = new Map<string, string>();
  const taken = new Set<string>();
  /** Letters typed one right after another, by the one before. */
  const typedAfter = new Map<string, string>();
  const lastTyped = new Map<CrossingPeer, string>();
  /** The text a person sees now. */
  const shownTo = (person: CrossingPeer): string =>
    itemAt(room.texts(), people.indexOf(person) + 1);
  const removeRange = (person: CrossingPeer, from: number, to: number) => {
    const before = shownTo(person);
    room.input(person, { type: "select", from, to });
    room.input(person, { type: "backspace" });
    // Striking struck text changes nothing and leaves it selected: typing
    // on is no replacement here.
    room.input(person, {
      type: "select",
      from: room.selectionOf(person).anchor.offset,
    });
    const after = shownTo(person);
    for (const letter of typed)
      if (before.includes(letter) && !after.includes(letter)) taken.add(letter);
    lastTyped.delete(person);
  };
  /**
   * Deliver one hop. Where everybody types directly, a person's own edit
   * coming back sequenced moves nothing they see: their editor already showed
   * it where the room put it. Beside a suggestion the room may settle a
   * letter elsewhere than each editor on the way did.
   */
  const isDirect = modes.every((mode) => mode === "direct");
  const deliverHop = async (hop: number): Promise<void> => {
    if (!isDirect) {
      await room.deliverAt(hop);
      return;
    }
    const before = people.map((person) => ({
      person,
      shown: shownTo(person),
      rev: person.collaboration.headRev,
      refused: room.refusals().length,
    }));
    await room.deliverAt(hop);
    for (const { person, shown, rev, refused } of before) {
      const { headRev } = person.collaboration;
      const own = room.room.journal
        .slice(rev, headRev)
        .every(({ actor }) => actor === person.actor);
      if (headRev > rev && own && room.refusals().length === refused)
        expect(shownTo(person)).toBe(shown);
    }
  };
  const deliverEvery = async (): Promise<void> => {
    await room.deliver(deliverHop);
  };
  for (const step of steps) {
    if (step.type === "deliver") {
      if (room.queued > 0) await deliverHop(step.hop);
      continue;
    }
    if (step.type === "deliverAll") {
      await deliverEvery();
      continue;
    }
    const person = itemAt(people, step.peer % people.length);
    const { length } = room.homeTextOf(person);
    if (step.type === "type") {
      const letter = itemAt(LETTERS, typed.length);
      if (step.at !== "caret")
        room.input(person, { type: "select", from: step.at % (length + 1) });
      room.input(person, { type: "text", text: letter });
      typed.push(letter);
      typedBy.set(letter, person.actor);
      const previous = lastTyped.get(person);
      if (step.at === "caret" && previous !== undefined)
        typedAfter.set(letter, previous);
      lastTyped.set(person, letter);
    } else if (step.type === "enter") {
      if (step.at === "end")
        room.input(person, { type: "select", from: length });
      room.input(person, { type: "enter" });
      lastTyped.delete(person);
    } else if (step.type === "replace") {
      // A suggested replacement strikes the selection, and one that another
      // person's letter parts needs an id only its author can give.
      if (modes[people.indexOf(person)] === "suggesting") continue;
      const before = shownTo(person);
      const letter = itemAt(LETTERS, typed.length);
      const from = step.at % (length + 1);
      room.input(person, {
        type: "select",
        from,
        to: Math.min(length, from + step.length),
      });
      room.input(person, { type: "text", text: letter });
      const after = shownTo(person);
      for (const other of typed)
        if (before.includes(other) && !after.includes(other)) taken.add(other);
      typed.push(letter);
      typedBy.set(letter, person.actor);
      lastTyped.set(person, letter);
    } else if (step.type === "backspace") {
      const { offset, blockId } = room.selectionOf(person).head;
      if (offset > 0 && blockId === room.home)
        removeRange(person, offset - 1, offset);
    } else if (length > 0) {
      const from = step.at % length;
      removeRange(person, from, Math.min(length, from + step.length));
    }
  }
  await deliverEvery();
  const late = await room.join("late", "direct");
  await room.deliver();

  const texts = room.texts();
  const text = itemAt(texts, 0);
  expect(new Set(texts)).toEqual(new Set([text]));
  const [held, ...shownBy] = room.contents();
  for (const content of shownBy) expect(content).toEqual(held ?? []);
  expect(
    [...people, late].flatMap(({ events }) =>
      events.filter((event) => event.type === "stopped"),
    ),
  ).toEqual([]);
  const count = (letter: string) => text.split(letter).length - 1;
  // Splitting a paragraph, or typing over a selection, may be refused beside
  // another person's edit; its author is told what typed text went with it.
  const mayBeRefused = steps.some(
    ({ type }) => type === "enter" || type === "replace",
  );
  const refusals = room.refusals();
  const isReported = (letter: string) =>
    mayBeRefused &&
    refusals.some(
      ({ actor, ops }) =>
        actor === typedBy.get(letter) &&
        JSON.stringify(ops).includes(`"text":"${letter}"`),
    );
  expect(
    typed.filter(
      (letter) =>
        !taken.has(letter) && count(letter) !== 1 && !isReported(letter),
    ),
  ).toEqual([]);
  expect(typed.filter((letter) => count(letter) > 1)).toEqual([]);
  expect(
    [...typedAfter].filter(
      ([letter, previous]) =>
        text.includes(letter) &&
        text.includes(previous) &&
        text.indexOf(letter) < text.indexOf(previous),
    ),
  ).toEqual([]);
  for (const [person, letter] of lastTyped)
    if (text.includes(letter))
      expect(room.textBeforeCaret(person).at(-1)).toBe(letter);
};

const law = fc.property(
  fc.array(fc.constantFrom<PeerMode>("direct", "suggesting"), {
    minLength: 2,
    maxLength: 3,
  }),
  fc.array(stepArbitrary, { minLength: 4, maxLength: 24 }),
  fc.constantFrom(SEED, "..", ""),
  typesAcross,
);

const typeAt = (peer: number, at: number | "caret" = "caret"): Step => ({
  type: "type",
  peer,
  at,
});
const remove = (peer: number, at: number, length: number): Step => ({
  type: "delete",
  peer,
  at,
  length,
});
const deliver = (hop: number): Step => ({ type: "deliver", hop });
const DELIVER_ALL: Step = { type: "deliverAll" };

const replace = (peer: number, at: number, length: number): Step => ({
  type: "replace",
  peer,
  at,
  length,
});
const enter = (peer: number, at: "caret" | "end" = "caret"): Step => ({
  type: "enter",
  peer,
  at,
});

const PINNED: readonly [string, readonly PeerMode[], readonly Step[]][] = [
  [
    "typing over a whole paragraph the other splits in the middle",
    ["direct", "direct"],
    [typeAt(1, 6), DELIVER_ALL, enter(1), replace(0, 0, 40), typeAt(0)],
  ],
  [
    "typing over a whole paragraph the other ends with Enter",
    ["direct", "direct"],
    [enter(1, "end"), replace(0, 0, 40), typeAt(0)],
  ],
  [
    "typing after one's own unsent deletion of a suggestion the other continues",
    ["direct", "direct", "suggesting"],
    [
      typeAt(2, 14),
      DELIVER_ALL,
      typeAt(2),
      remove(0, 14, 2),
      typeAt(0, 0),
      typeAt(0),
      typeAt(0, 0),
    ],
  ],
  [
    "typing where two suggested deletions of one person meet",
    ["suggesting", "direct", "direct"],
    [
      typeAt(0, 1),
      DELIVER_ALL,
      typeAt(1, 1),
      remove(0, 0, 3),
      deliver(3),
      typeAt(0),
      deliver(0),
      deliver(0),
      { type: "backspace", peer: 0 },
    ],
  ],
  [
    "typing after a deletion extends one's own suggested deletion",
    ["direct", "suggesting", "direct"],
    [
      remove(1, 5, 1),
      typeAt(0, 0),
      deliver(0),
      deliver(6),
      typeAt(1),
      typeAt(2),
      remove(1, 7, 1),
      deliver(4),
      deliver(0),
      typeAt(1),
      deliver(3),
      typeAt(0, 38),
      deliver(0),
    ],
  ],
  [
    "typing on after a suggested deletion the room takes back",
    ["direct", "direct", "suggesting"],
    [
      typeAt(2),
      typeAt(2, 0),
      typeAt(0, 18),
      remove(2, 20, 2),
      typeAt(2),
      typeAt(2),
      DELIVER_ALL,
      typeAt(0),
      deliver(0),
    ],
  ],
  [
    "typing on after a backspace in text that moves",
    ["direct", "suggesting"],
    [
      typeAt(0, 0),
      remove(1, 0, 2),
      typeAt(0, 16),
      typeAt(0),
      { type: "backspace", peer: 0 },
      typeAt(0),
      typeAt(0),
    ],
  ],
  [
    "a letter the room settles elsewhere than its writer first showed it",
    ["suggesting", "direct", "direct"],
    [
      typeAt(1, 0),
      remove(0, 32, 1),
      DELIVER_ALL,
      { type: "backspace", peer: 0 },
      typeAt(2),
      deliver(3),
      typeAt(2, 25),
      typeAt(0),
      remove(1, 20, 2),
      typeAt(0),
    ],
  ],
  [
    "a caret in moved text between suggested deletions",
    ["suggesting", "suggesting"],
    [
      remove(1, 0, 1),
      remove(1, 13, 1),
      typeAt(1),
      typeAt(0),
      remove(0, 14, 2),
      typeAt(0, 0),
      typeAt(0, 0),
      typeAt(0, 0),
      typeAt(0),
    ],
  ],
];

test.each(PINNED)("%s", async (_, modes, steps) => {
  await typesAcross(modes, steps);
});

test(
  "typed text stands once in every editor whatever crosses it",
  async () => {
    await assertProperty(law, {
      id: "typed text stands once in every editor whatever crosses it",
      numRuns: 150,
    });
  },
  propertyTestTimeout(60_000),
);
