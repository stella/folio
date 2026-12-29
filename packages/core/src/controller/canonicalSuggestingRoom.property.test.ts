/**
 * Two or three editors in one room type, suggest, delete, press Enter, accept,
 * reject, undo and lose the connection, in any order, while what they send
 * crosses. Every character typed is one of a kind.
 *
 * At the end every editor and the room hold the same document. A typed
 * character stands in it once, unless somebody took it away or its author was
 * told, and no refusal that says the text was typed again leaves it missing.
 * Nothing stands struck in the name of somebody who did not strike it, and
 * undoing what a refusal put back leaves the document as it was before.
 */

import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { DOCUMENT_OP_TYPES, type DocumentOp } from "@stll/docx-core/ops";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { readModel } from "../types/documentModel";
import {
  type CrossingPeer,
  openCrossingRoom,
  paragraphDocument,
  type PeerInput,
  type PeerMode,
} from "./__tests__/crossingPeers";
import { refusingTransport } from "./__tests__/refusingTransport";

setDefaultTimeout(propertyTestTimeout(60_000));

/** Characters of the document, each there once. */
const SEED = "0123456789-+";
/** Typed characters, each used once. */
const LETTERS = Array.from({ length: 52 }, (_, index) =>
  String.fromCodePoint((index < 26 ? 65 : 97 - 26) + index),
);

type Step =
  | { type: "type"; peer: number; at: number | "caret" }
  | { type: "replace"; peer: number; at: number; length: number }
  | { type: "delete"; peer: number; at: number; length: number }
  | { type: "bold"; peer: number; at: number; length: number }
  | {
      type: "decide";
      peer: number;
      resolution: "accept" | "reject";
      index: number;
    }
  | {
      type:
        | "backspace"
        | "enter"
        | "undo"
        | "redo"
        | "disconnect"
        /** The room refuses the next edit the person sends. */
        | "refuse";
      peer: number;
    }
  | { type: "deliver"; hop: number }
  | { type: "deliverAll" };

const peer = fc.nat(2);
const at = fc.nat(40);
const length = fc.integer({ min: 1, max: 5 });

const stepArbitrary: fc.Arbitrary<Step> = fc.oneof(
  {
    weight: 6,
    arbitrary: fc.record({
      type: fc.constant("type" as const),
      peer,
      at: fc.constant("caret" as const),
    }),
  },
  {
    weight: 4,
    arbitrary: fc.record({ type: fc.constant("type" as const), peer, at }),
  },
  {
    weight: 4,
    arbitrary: fc.record({
      type: fc.constantFrom("replace" as const, "replace", "delete", "bold"),
      peer,
      at,
      length,
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({
      type: fc.constant("decide" as const),
      peer,
      resolution: fc.constantFrom("accept" as const, "reject"),
      index: fc.nat(8),
    }),
  },
  {
    weight: 5,
    arbitrary: fc.record({
      type: fc.constantFrom(
        "backspace" as const,
        "enter",
        "undo",
        "redo",
        "disconnect",
        "refuse",
        "refuse",
      ),
      peer,
    }),
  },
  {
    weight: 6,
    arbitrary: fc.record({
      type: fc.constant("deliver" as const),
      hop: fc.nat(8),
    }),
  },
  { weight: 1, arbitrary: fc.constant({ type: "deliverAll" as const }) },
);

/** Every text a model value holds. */
const textsOf = (value: unknown): string => {
  if (typeof value !== "object" || value === null) return "";
  if (Array.isArray(value)) return value.map(textsOf).join("");
  return Object.entries(value)
    .map(([key, held]) =>
      key === "text" && typeof held === "string" ? held : textsOf(held),
    )
    .join("");
};

/** Every character a value holds struck, after whose suggestion it is. */
const strikesIn = (value: unknown): Set<string> => {
  const strikes = new Set<string>();
  const read = (held: unknown): void => {
    if (typeof held !== "object" || held === null) return;
    if (
      "type" in held &&
      held.type === "deletion" &&
      "info" in held &&
      typeof held.info === "object" &&
      held.info !== null &&
      "author" in held.info
    )
      for (const char of textsOf(held))
        strikes.add(`${String(held.info.author)}: ${char}`);
    for (const inner of Object.values(held)) read(inner);
  };
  read(value);
  return strikes;
};

/** The text operations put in. */
const textPutIn = (ops: readonly DocumentOp[]): string =>
  ops
    .map((op) => {
      switch (op.type) {
        case DOCUMENT_OP_TYPES.INSERT_TEXT:
          return op.text;
        case DOCUMENT_OP_TYPES.INSERT_CONTENT:
          return textsOf(op.slice);
        case DOCUMENT_OP_TYPES.REPLACE_INLINE:
          return textsOf(op.content);
        default:
          return "";
      }
    })
    .join("");

const editsTogether = async (
  modes: readonly PeerMode[],
  steps: readonly Step[],
): Promise<void> => {
  const room = await openCrossingRoom({ document: paragraphDocument(SEED) });
  const people: CrossingPeer[] = [];
  const refusals = modes.map(() => {
    const refusedByOpId = new Map<string, boolean>();
    const next = { refused: false };
    // An edit sent again meets what was decided when it was first sent.
    const transport = refusingTransport(({ opId }) => {
      const decided = refusedByOpId.get(opId);
      if (decided !== undefined) return decided;
      const { refused } = next;
      next.refused = false;
      refusedByOpId.set(opId, refused);
      return refused;
    });
    return { next, transport };
  });
  for (const [index, mode] of modes.entries())
    people.push(
      await room.join(`person-${index}`, mode, {
        through: itemAt(refusals, index).transport.through,
      }),
    );
  /** Deliver and answer until nothing is left to send. */
  const deliverAll = async (): Promise<void> => {
    await room.deliver();
    while (refusals.some(({ transport }) => transport.waiting > 0)) {
      for (const { transport } of refusals) transport.answer();
      await room.deliver();
    }
  };
  const typed: string[] = [];
  const taken = new Set<string>();
  const struck = new Set<string>();
  const strikesShownTo = (person: CrossingPeer) =>
    strikesIn(room.contentOf(readModel(person.session.document)));
  const shownTo = (person: CrossingPeer): string =>
    itemAt(room.texts(), people.indexOf(person) + 1);
  /** An edit that may take letters away from the person making it. */
  const change = (person: CrossingPeer, edits: readonly PeerInput[]) => {
    const before = shownTo(person);
    // What a person strikes is theirs; a strike of another only comes back.
    const own = `person-${people.indexOf(person)}: `;
    for (const edit of edits) {
      const standing = strikesShownTo(person);
      room.input(person, edit);
      for (const strike of strikesShownTo(person))
        if (!standing.has(strike) && strike.startsWith(own)) struck.add(strike);
    }
    const after = shownTo(person);
    for (const letter of typed)
      if (before.includes(letter) && !after.includes(letter)) taken.add(letter);
  };
  const select = (person: CrossingPeer, from: number, width = 0): PeerInput => {
    const { length: end } = room.homeTextOf(person);
    const start = from % (end + 1);
    return { type: "select", from: start, to: Math.min(end, start + width) };
  };
  for (const step of steps) {
    if (step.type === "deliver") {
      if (step.hop === 0)
        for (const { transport } of refusals) transport.answer();
      if (room.queued > 0) await room.deliverAt(step.hop);
      continue;
    }
    if (step.type === "deliverAll") {
      await deliverAll();
      continue;
    }
    const person = itemAt(people, step.peer % people.length);
    switch (step.type) {
      case "type": {
        const letter = itemAt(LETTERS, typed.length);
        typed.push(letter);
        change(person, [
          ...(step.at === "caret" ? [] : [select(person, step.at)]),
          { type: "text", text: letter },
        ]);
        break;
      }
      case "replace": {
        const letter = itemAt(LETTERS, typed.length);
        typed.push(letter);
        change(person, [
          select(person, step.at, step.length),
          { type: "text", text: letter },
        ]);
        break;
      }
      case "delete":
      case "bold": {
        const range = select(person, step.at, step.length);
        if (range.type !== "select" || range.from === range.to) break;
        change(person, [
          range,
          { type: step.type === "bold" ? "bold" : "backspace" },
        ]);
        break;
      }
      case "decide":
        change(person, [
          { type: "decide", resolution: step.resolution, index: step.index },
        ]);
        break;
      case "backspace": {
        const { anchor, head } = room.selectionOf(person);
        if (anchor.offset === head.offset && head.offset === 0) break;
        change(person, [{ type: "backspace" }]);
        break;
      }
      case "enter":
      case "undo":
      case "redo":
        change(person, [{ type: step.type }]);
        break;
      case "refuse":
        itemAt(refusals, people.indexOf(person)).next.refused = true;
        break;
      case "disconnect":
        if (person.connection.connected) person.connection.disconnect();
        else person.connection.reconnect();
        break;
      default: {
        const exhaustive: never = step;
        return exhaustive;
      }
    }
  }
  for (const { connection } of people) connection.reconnect();
  await deliverAll();
  await room.join("late", "direct");
  await room.deliver();

  const [held, ...shownBy] = room.contents();
  for (const content of shownBy) expect(content).toEqual(held ?? []);
  expect(
    room.peers.flatMap(({ events }) =>
      events.filter((event) => event.type === "stopped"),
    ),
  ).toEqual([]);
  expect(room.peers.map(({ collaboration }) => collaboration.pending)).toEqual(
    room.peers.map(() => []),
  );
  const text = itemAt(room.texts(), 0);
  const count = (letter: string) => text.split(letter).length - 1;
  expect([...SEED, ...typed].filter((char) => count(char) > 1)).toEqual([]);
  expect([...strikesIn(held)].filter((strike) => !struck.has(strike))).toEqual(
    [],
  );
  for (const { returns } of room.peers)
    for (const { before, undone } of returns)
      expect(room.contentOf(undone)).toEqual(room.contentOf(before));
  const reported = room
    .refusals()
    .filter(({ textReturned }) => !textReturned)
    .map(({ ops }) => textPutIn(ops))
    .join("");
  expect(
    typed.filter(
      (letter) =>
        count(letter) === 0 && !taken.has(letter) && !reported.includes(letter),
    ),
  ).toEqual([]);
};

const law = fc.property(
  fc.array(fc.constantFrom<PeerMode>("direct", "suggesting"), {
    minLength: 2,
    maxLength: 3,
  }),
  fc.array(stepArbitrary, { minLength: 4, maxLength: 24 }),
  editsTogether,
);

test(
  "nothing typed in a room with suggestions goes missing unreported",
  async () => {
    await assertProperty(law, {
      id: "nothing typed in a room with suggestions goes missing unreported",
      numRuns: 100,
    });
  },
  propertyTestTimeout(60_000),
);

test.each(["accept", "reject"] as const)(
  "a late %s leaves a detached continuation open for review",
  async (resolution) => {
    const room = await openCrossingRoom({ document: paragraphDocument("0") });
    const author = await room.join("author", "suggesting");
    const reviewer = await room.join("reviewer", "direct");
    const editor = await room.join("editor", "direct");
    room.input(author, { type: "select", from: 0 });
    room.input(author, { type: "text", text: "A" });
    await room.deliver();

    // All three still see A. The replacement reaches the room first.
    room.input(editor, { type: "select", from: 0, to: 2 });
    room.input(editor, { type: "text", text: "B" });
    room.input(author, { type: "text", text: "C" });
    room.input(reviewer, { type: "decide", index: 0, resolution });
    await room.deliver();

    expect(room.refusals().map(({ actor }) => actor)).toEqual(["reviewer"]);
    for (const text of room.texts()) expect(text).toBe("CB");
    for (const content of room.contents()) {
      const first = itemAt(itemAt(content, 0).content, 0);
      expect(first.type).toBe("insertion");
      expect(textsOf(first)).toBe("C");
    }
  },
);

test.each([
  ["accept", "decision"],
  ["reject", "decision"],
  ["accept", "typing"],
  ["reject", "typing"],
] as const)(
  "retrying %s all alongside typing in another paragraph, %s sequenced first",
  async (resolution, first) => {
    const document = paragraphDocument("0");
    document.package.document.content.unshift(
      ...paragraphDocument("1").package.document.content,
    );
    const room = await openCrossingRoom({
      document,
      target: { story: "main", paragraph: 1 },
    });
    const author = await room.join("author", "suggesting");
    const reviewer = await room.join("reviewer", "direct");
    const editor = await room.join("editor", "direct");
    const all = { type: "decide", index: "all", resolution } as const;
    room.input(author, { type: "select", from: 1 });
    room.input(author, { type: "text", text: "Z" });
    room.input(author, { type: "select", from: 0 });
    room.input(author, { type: "text", text: "A" });
    await room.deliver();

    room.input(editor, { type: "select", from: 0, to: 2 });
    room.input(editor, { type: "text", text: "B" });
    room.input(author, { type: "text", text: "C" });
    room.input(reviewer, all);
    await room.deliver();
    expect(room.refusals().map(({ actor }) => actor)).toEqual(["reviewer"]);
    expect(reviewer.state.doc.textContent).toBe("1CBZ");
    expect(room.homeTextOf(reviewer)).toBe("CBZ");
    const current = room.contentOf(readModel(reviewer.session.document));
    expect(
      itemAt(current, 1)
        .content.filter((node) => node.type === "insertion")
        .map(textsOf),
    ).toEqual(["C", "Z"]);

    room.input(author, { type: "select", above: true, from: 0 });
    // Only a sequenced decision names the paragraphs it touched. A pending
    // decision crossing tracked typing still requires a fresh review.
    if (first === "decision") room.input(reviewer, all);
    room.input(author, { type: "text", text: "D" });
    if (first === "typing") room.input(reviewer, all);
    await room.deliver();
    if (first === "typing") {
      expect(room.refusals().map(({ actor }) => actor)).toEqual([
        "reviewer",
        "reviewer",
      ]);
      expect(reviewer.state.doc.textContent).toBe("D1CBZ");
      for (const text of room.texts()) expect(text).toBe("D1\nCBZ");
      return;
    }
    expect(room.refusals()).toHaveLength(1);
    for (const text of room.texts())
      expect(text).toBe(resolution === "accept" ? "D1\nCBZ" : "D1\nB");
    for (const content of room.contents()) {
      expect(
        itemAt(content, 1).content.some((node) => node.type === "insertion"),
      ).toBe(false);
      expect(itemAt(itemAt(content, 0).content, 0).type).toBe("insertion");
    }
  },
);
