/**
 * Text a refused edit typed is typed again where its place is now: once, in
 * its order, as its author typed it, as one step to undo.
 *
 * The room refuses some edits by itself. Where a test needs one particular
 * edit refused, the writer's transport answers for the room.
 */

import { Result } from "better-result";
import { describe, expect, test } from "bun:test";

import {
  BATCH_REJECTION_REASONS,
  type BatchRejectionReason,
  type DocumentBatch,
  OP_STORIES,
  storyBody,
  storyParagraphs,
} from "@stll/docx-core/ops";

import { itemAt } from "../../../../test/itemAt";
import type { ParagraphContent } from "../types/document";
import {
  type CrossingPeer,
  type CrossingRoomOptions,
  openCrossingRoom,
  paragraphDocument,
  type PeerMode,
} from "./__tests__/crossingPeers";
import { crossingPlaces } from "./__tests__/crossingPlaces";
import { refusingTransport } from "./__tests__/refusingTransport";

const holds = (letter: string) => (batch: DocumentBatch) =>
  JSON.stringify(batch.ops).includes(`"text":"${letter}"`);

const TEXT = "....";

/** A writer whose edits holding one of `letters` are refused the first time. */
const openRefused = async ({
  letters,
  mode = "direct",
  times = 1,
  reason,
  options = { document: paragraphDocument(TEXT) },
}: {
  letters: string | readonly string[];
  options?: CrossingRoomOptions;
  mode?: PeerMode;
  times?: number;
  reason?: BatchRejectionReason;
}) => {
  const room = await openCrossingRoom(options);
  const refusing = refusingTransport(
    (batch, refused) =>
      refused < times && [...letters].some((letter) => holds(letter)(batch)),
    reason,
  );
  const writer = await room.join("writer", mode, { through: refusing.through });
  const other = await room.join("other", "direct");
  /** Deliver and answer until nothing is left to send. */
  const settleAll = async (): Promise<void> => {
    await room.deliver();
    while (refusing.waiting > 0) {
      refusing.answer();
      await room.deliver();
    }
  };
  const type = (person: CrossingPeer, text: string, at?: number) => {
    if (at !== undefined) room.input(person, { type: "select", from: at });
    for (const letter of text)
      room.input(person, { type: "text", text: letter });
  };
  return { room, refusing, writer, other, settleAll, type };
};

type Opened = Awaited<ReturnType<typeof openRefused>>;

const expectText = ({ room }: Pick<Opened, "room">, text: string): void => {
  expect(room.texts()).toEqual(room.texts().map(() => text));
  const [held, ...shown] = room.contents();
  for (const content of shown) expect(content).toEqual(held ?? []);
};

const reports = ({ room }: Pick<Opened, "room">) =>
  room.refusals().map(({ actor, textReturned }) => ({ actor, textReturned }));

/** The tracked insertions and runs a room holds in its first paragraph. */
const contentOf = ({ room }: Pick<Opened, "room">) =>
  itemAt(storyParagraphs(storyBody(room.room.document, OP_STORIES.MAIN)), 0)
    .paragraph.content;

describe("text of a refused edit", () => {
  test("typed over a selection someone types in", async () => {
    const room = await openCrossingRoom({ document: paragraphDocument(TEXT) });
    const typist = await room.join("typist", "direct");
    const writer = await room.join("writer", "suggesting");
    room.input(typist, { type: "select", from: 2 });
    room.input(typist, { type: "text", text: "A" });
    room.input(writer, { type: "select", from: 0, to: 4 });
    room.input(writer, { type: "text", text: "B" });
    await room.deliver();
    expect(reports({ room })).toEqual([
      { actor: "writer", textReturned: true },
    ]);
    const text = itemAt(room.texts(), 0);
    expect([...text].toSorted().join("")).toBe("....AB");
    expectText({ room }, text);
  });

  test("stands where its place is now", async () => {
    const opened = await openRefused({ letters: "b" });
    const { writer, other, type, settleAll, refusing, room } = opened;
    type(writer, "b", 2);
    type(other, "X", 0);
    await room.deliver();
    expect(refusing.waiting).toBe(1);
    await settleAll();
    expectText(opened, "X..b..");
    expect(reports(opened)).toEqual([{ actor: "writer", textReturned: true }]);
    expect(writer.collaboration.pending).toEqual([]);
  });
});

describe("text comes back where it was typed", () => {
  for (const [place, options] of Object.entries(crossingPlaces(TEXT)))
    for (const mode of ["direct", "suggesting"] as const)
      test(`${mode}, in ${place}`, async () => {
        const opened = await openRefused({ letters: "b", mode, options });
        const { room, writer, other, type, settleAll } = opened;
        type(writer, "b", 2);
        type(other, "X", 0);
        await settleAll();
        expect(room.homeTextOf(writer)).toBe("X..b..");
        expectText(opened, itemAt(room.texts(), 0));
        expect(reports(opened)).toEqual([
          { actor: "writer", textReturned: true },
        ]);
        room.input(writer, { type: "undo" });
        await settleAll();
        expect(room.homeTextOf(writer)).toBe("X....");
        expectText(opened, itemAt(room.texts(), 0));
      });
});

describe("one person's letters keep their order", () => {
  test.each(["a", "b", "c", "ab", "bc", "ac", "abc"])(
    "typing abc with %s refused",
    async (letters) => {
      const opened = await openRefused({ letters, times: letters.length });
      opened.type(opened.writer, "abc", 2);
      await opened.settleAll();
      expectText(opened, "..abc..");
      expect(opened.writer.collaboration.pending).toEqual([]);
    },
  );

  test("typed after the answer, before the text is back in the room", async () => {
    const opened = await openRefused({ letters: "b" });
    const { writer, type, settleAll, room, refusing } = opened;
    type(writer, "ab", 2);
    await room.deliver();
    type(writer, "c");
    refusing.answer();
    await room.deliverAt(0);
    type(writer, "d");
    await settleAll();
    expectText(opened, "..abcd..");
  });

  test("with someone else typing at the same place", async () => {
    const opened = await openRefused({ letters: "b" });
    const { writer, other, type, settleAll } = opened;
    type(writer, "abc", 2);
    type(other, "X", 2);
    await settleAll();
    const text = itemAt(opened.room.texts(), 0);
    expectText(opened, text);
    expect(text.replace("X", "")).toBe("..abc..");
  });
});

describe("selection in text typed again", () => {
  for (const [from, to] of [
    [1, 1],
    [2, 2],
    [3, 3],
    [5, 5],
    [6, 6],
    [4, 2],
    [3, 6],
  ] as const)
    test(`two refusals with selection ${from} to ${to}`, async () => {
      const opened = await openRefused({ letters: ["aba"], times: 2 });
      const { room, writer, settleAll, refusing } = opened;
      room.input(writer, { type: "select", from: 2 });
      room.input(writer, { type: "text", text: "aba" });
      room.input(writer, { type: "select", from, to });
      await settleAll();
      expect(refusing.refused).toBe(2);
      expectText(opened, "..aba..");
      const { anchor, head } = room.selectionOf(writer);
      expect([anchor.offset, head.offset]).toEqual([from, to]);
    });

  test("identical pieces in different places keep their own ends", async () => {
    const opened = await openRefused({ letters: ["aba"], times: 2 });
    const { room, writer, other, type, settleAll, refusing } = opened;
    for (const from of [1, 6]) {
      room.input(writer, { type: "select", from });
      room.input(writer, { type: "text", text: "aba" });
    }
    room.input(writer, { type: "select", from: 8, to: 2 });
    type(other, "X", 2);
    await settleAll();
    expect(refusing.refused).toBe(2);
    expectText(opened, ".aba.X.aba.");
    const { anchor, head } = room.selectionOf(writer);
    expect([anchor.offset, head.offset]).toEqual([9, 2]);
  });

  test("a click while the room still owes an answer supersedes a held caret", async () => {
    const opened = await openRefused({ letters: ["aba"], mode: "suggesting" });
    const { room, writer, other, type, settleAll, refusing } = opened;
    room.input(writer, { type: "select", from: 0, to: 4 });
    room.input(writer, { type: "text", text: "aba" });
    room.input(writer, {
      type: "select",
      from: room.homeTextOf(writer).indexOf("aba") + 1,
    });
    type(other, "X", 2);
    await room.deliver();
    expect(refusing.waiting).toBe(1);
    expect(room.homeTextOf(writer)).toBe("..X..");
    room.input(writer, { type: "select", from: 4 });
    await settleAll();
    expect(writer.returns).toHaveLength(1);
    expect(room.textBeforeCaret(writer)).toBe("..X.");
  });

  test("redo restores the caret inside the second submission", async () => {
    const opened = await openRefused({ letters: ["aba"], times: 2 });
    const { room, writer, settleAll, refusing } = opened;
    room.input(writer, { type: "select", from: 2 });
    room.input(writer, { type: "text", text: "aba" });
    room.input(writer, { type: "select", from: 3 });
    await room.deliver();
    refusing.answer();
    await room.deliver();
    expect(refusing.refused).toBe(2);
    expect(room.textBeforeCaret(writer)).toBe("..a");
    room.input(writer, { type: "select", from: 4 });
    await settleAll();
    expect(room.textBeforeCaret(writer)).toBe("..ab");
    room.input(writer, { type: "undo" });
    await settleAll();
    expectText(opened, TEXT);
    room.input(writer, { type: "redo" });
    await settleAll();
    expectText(opened, "..aba..");
    expect(room.textBeforeCaret(writer)).toBe("..ab");
  });
});

describe("the text stands once", () => {
  test("when the refusal is lost and the writer reconnects", async () => {
    const room = await openCrossingRoom({ document: paragraphDocument(TEXT) });
    const typist = await room.join("typist", "direct");
    const writer = await room.join("writer", "suggesting");
    room.input(typist, { type: "select", from: 2 });
    room.input(typist, { type: "text", text: "A" });
    room.input(writer, { type: "select", from: 0, to: 4 });
    room.input(writer, { type: "text", text: "B" });
    // Both reach the room, which refuses the second.
    await room.deliverAt(0);
    await room.deliverAt(0);
    expect(room.room.headRev).toBe(1);
    writer.connection.disconnect();
    expect(room.refusals()).toEqual([]);
    writer.connection.reconnect();
    await room.deliver();
    expect(reports({ room })).toEqual([
      { actor: "writer", textReturned: true },
    ]);
    const text = itemAt(room.texts(), 0);
    expect([...text].toSorted().join("")).toBe("....AB");
    expectText({ room }, text);
  });

  test("when the acceptance is lost and the writer reconnects", async () => {
    const opened = await openRefused({ letters: "" });
    const { room, writer, type } = opened;
    type(writer, "b", 2);
    await room.deliverAt(0);
    expect(room.room.headRev).toBe(1);
    writer.connection.disconnect();
    writer.connection.reconnect();
    await room.deliver();
    expectText(opened, "..b..");
    expect(reports(opened)).toEqual([]);
  });

  test("when the writer reloads after the text went back", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, type, refusing } = opened;
    type(writer, "b", 2);
    await room.deliver();
    refusing.answer();
    await room.deliverAt(0);
    writer.collaboration.leave();
    room.peers.splice(room.peers.indexOf(writer), 1);
    await room.deliver();
    await room.join("writer", "direct");
    await room.deliver();
    expectText(opened, "..b..");
  });

  test("when the writer reloads with the text unsent", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, type, refusing } = opened;
    type(writer, "b", 2);
    await room.deliver();
    writer.connection.disconnect();
    refusing.answer();
    await room.deliver();
    expect(room.homeTextOf(writer)).toBe("..b..");
    writer.collaboration.leave();
    room.peers.splice(room.peers.indexOf(writer), 1);
    await room.join("writer", "direct");
    await room.deliver();
    // Like any edit not sent yet, it goes with the page.
    expectText(opened, TEXT);
  });

  test("for one person with two tabs open", async () => {
    const opened = await openRefused({ letters: "b", mode: "suggesting" });
    const { room, writer, type, settleAll } = opened;
    const second = await room.join("writer", "suggesting");
    await room.deliver();
    type(writer, "b", 1);
    type(second, "c", 3);
    await settleAll();
    expectText(opened, ".b..c.");
    expect(reports(opened)).toEqual([{ actor: "writer", textReturned: true }]);
  });
});

describe("undo", () => {
  test("takes the returned text away in one step, and nobody else's", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, other, type, settleAll } = opened;
    type(writer, "b", 2);
    type(other, "X", 2);
    await settleAll();
    type(other, "Y", 0);
    await settleAll();
    expect(writer.session.canUndo).toBe(true);
    room.input(writer, { type: "undo" });
    await settleAll();
    expectText(opened, "Y..X..");
    expect(writer.session.canUndo).toBe(false);
    room.input(writer, { type: "redo" });
    await settleAll();
    const text = itemAt(room.texts(), 0);
    expectText(opened, text);
    expect(text.replace("b", "")).toBe("Y..X..");
    expect(text).toContain("b");
  });

  test("leaves no step of the refused edit", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, type, settleAll } = opened;
    type(writer, "a", 0);
    type(writer, "b", 3);
    await settleAll();
    expectText(opened, "a..b..");
    room.input(writer, { type: "undo" });
    await settleAll();
    expectText(opened, "a....");
    // A refusal drops the steps made before the refused edit.
    expect(writer.session.canUndo).toBe(false);
  });

  test("before the refusal is known leaves nothing to return", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, type, settleAll } = opened;
    type(writer, "b", 2);
    room.input(writer, { type: "undo" });
    await settleAll();
    expectText(opened, TEXT);
  });
});

describe("the text comes back as it was typed", () => {
  test("pasted into its paragraph", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, settleAll } = opened;
    room.input(writer, { type: "select", from: 2 });
    room.input(writer, { type: "paste", paragraphs: ["b"] });
    await settleAll();
    expectText(opened, "..b..");
    expect(reports(opened)).toEqual([{ actor: "writer", textReturned: true }]);
  });

  test("a suggestion as a suggestion of its author, edited directly since", async () => {
    const opened = await openRefused({ letters: "b", mode: "suggesting" });
    const { room, writer, type, settleAll } = opened;
    type(writer, "b", 2);
    await room.deliver();
    writer.session.setMode({ type: "editing" });
    await settleAll();
    expectText(opened, "..b..");
    expect(contentOf(opened)).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          type: "insertion",
          info: expect.objectContaining({ author: "writer" }),
        }),
      ]),
    );
  });

  test("direct text as direct text, suggested since", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, type, settleAll } = opened;
    type(writer, "b", 2);
    await room.deliver();
    writer.session.setMode({ type: "suggesting", author: "writer" });
    await settleAll();
    expectText(opened, "..b..");
    expect(contentOf(opened).map((item) => item.type)).not.toContain(
      "insertion",
    );
    expect(writer.session.canUndo).toBe(true);
  });

  test("in the formatting it had", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, other, type, settleAll } = opened;
    room.input(writer, { type: "select", from: 1, to: 3 });
    room.input(writer, { type: "bold" });
    await settleAll();
    type(writer, "b", 2);
    room.input(other, { type: "select", from: 0, to: 1 });
    room.input(other, { type: "bold" });
    await settleAll();
    expectText(opened, "..b..");
    const typed = contentOf(opened).find((item) =>
      JSON.stringify(item).includes("b."),
    );
    expect(typed).toMatchObject({ type: "run", formatting: { bold: true } });
  });

  test("keeps the caret behind it", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, type, settleAll } = opened;
    type(writer, "b", 2);
    await settleAll();
    expect(room.textBeforeCaret(writer)).toBe("..b");
  });
});

describe("text refused again and again", () => {
  test("is typed again three times, then reported", async () => {
    const opened = await openRefused({ letters: "b", times: Infinity });
    const { writer, type, settleAll, refusing } = opened;
    type(writer, "b", 2);
    await settleAll();
    expect(refusing.sent.filter(holds("b"))).toHaveLength(4);
    expectText(opened, TEXT);
    expect(reports(opened).at(-1)).toEqual({
      actor: "writer",
      textReturned: false,
    });
    expect(writer.collaboration.pending).toEqual([]);
  });

  test("ends with two people refused in turn", async () => {
    const opened = await openRefused({ letters: "b", times: Infinity });
    const { room, writer, type, settleAll, refusing } = opened;
    const second = refusingTransport(holds("c"));
    const rival = await room.join("rival", "suggesting", {
      through: second.through,
    });
    type(writer, "b", 2);
    type(rival, "c", 2);
    for (let round = 0; round < 6; round += 1) {
      await settleAll();
      second.answer();
    }
    await settleAll();
    expect([refusing.waiting, second.waiting]).toEqual([0, 0]);
    expect(refusing.refused).toBe(4);
    expect(second.refused).toBe(4);
    expectText(opened, TEXT);
  });
});

describe("the text is not typed again", () => {
  test("while its writer composes, only after", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, type, refusing, settleAll } = opened;
    type(writer, "b", 2);
    await room.deliver();
    room.input(writer, { type: "select", from: 2 });
    const composing = writer.state;
    expect(writer.session.beginComposition()).toEqual(Result.ok(undefined));
    refusing.answer();
    await room.deliver();
    expect(refusing.sent).toHaveLength(1);
    expect(room.refusals()).toEqual([]);
    expect(writer.state).toBe(composing);
    writer.session.endComposition();
    writer.collaboration.flush();
    await settleAll();
    expect(room.textBeforeCaret(writer)).toBe("..");
    expectText(opened, "..b..");
    expect(reports(opened)).toEqual([{ actor: "writer", textReturned: true }]);
  });

  test("for a person the room no longer admits", async () => {
    const opened = await openRefused({
      letters: "b",
      reason: BATCH_REJECTION_REASONS.NOT_ADMITTED,
    });
    const { writer, type, settleAll, refusing } = opened;
    type(writer, "b", 2);
    await settleAll();
    expect(refusing.sent).toHaveLength(1);
    expectText(opened, TEXT);
    expect(reports(opened)).toEqual([{ actor: "writer", textReturned: false }]);
  });

  test("while its writer may only view the document", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, other, type, settleAll, refusing } = opened;
    type(writer, "b", 1);
    type(writer, "c", 3);
    writer.viewing = true;
    type(other, "X", 0);
    await settleAll();
    // The other pending edit was made before, and still goes to the room.
    expectText(opened, "X..c..");
    expect(refusing.sent).toHaveLength(2);
    expect(writer.collaboration.pending).toEqual([]);
    expect(reports(opened)).toEqual([{ actor: "writer", textReturned: false }]);
    writer.viewing = false;
    type(other, "Y", 0);
    await settleAll();
    expectText(opened, "YX..c..");
    expect(room.refusals()).toHaveLength(1);
  });

  test("when the host put it in, who may make the edit again", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, settleAll } = opened;
    room.input(writer, { type: "select", from: 2 });
    room.input(writer, { type: "hostText", text: "b" });
    await settleAll();
    expectText(opened, TEXT);
    expect(reports(opened)).toEqual([{ actor: "writer", textReturned: false }]);
    room.input(writer, { type: "hostText", text: "b" });
    await settleAll();
    expectText(opened, "..b..");
  });

  test("when it was pasted with whole paragraphs", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, settleAll } = opened;
    room.input(writer, { type: "select", from: 2 });
    room.input(writer, { type: "paste", paragraphs: ["a", "b", "c"] });
    await settleAll();
    expectText(opened, TEXT);
    expect(reports(opened)).toEqual([{ actor: "writer", textReturned: false }]);
  });

  test("when what it stood in was deleted by its writer", async () => {
    const opened = await openRefused({ letters: "b" });
    const { room, writer, type, settleAll } = opened;
    type(writer, "b", 2);
    room.input(writer, { type: "backspace" });
    await settleAll();
    expectText(opened, TEXT);
  });
});

/** The characters of the first paragraph a tracked deletion holds. */
const struckIn = (opened: Pick<Opened, "room">): string => {
  const textIn = (items: readonly ParagraphContent[]): string =>
    items
      .map((item) => {
        if (item.type === "run")
          return item.content
            .map((held) => (held.type === "text" ? held.text : ""))
            .join("");
        return item.type === "deletion" || item.type === "insertion"
          ? textIn(item.content)
          : "";
      })
      .join("");
  const strikes = (items: readonly ParagraphContent[]): string =>
    items
      .map((item) => {
        if (item.type === "deletion") return textIn(item.content);
        return item.type === "insertion" ? strikes(item.content) : "";
      })
      .join("");
  return strikes(contentOf(opened));
};

describe("a refused suggested replacement", () => {
  const WORD = { document: paragraphDocument("01234567") };
  const replace = (
    { room }: Pick<Opened, "room">,
    person: CrossingPeer,
    [from, to]: readonly [number, number],
    text: string,
  ): void => {
    room.input(person, { type: "select", from, to });
    room.input(person, { type: "text", text });
  };
  const strike = (
    { room }: Pick<Opened, "room">,
    person: CrossingPeer,
    [from, to]: readonly [number, number],
  ): void => {
    room.input(person, { type: "select", from, to });
    room.input(person, { type: "backspace" });
  };

  test("strikes the old text again, in one step to undo", async () => {
    const opened = await openRefused({
      letters: "B",
      mode: "suggesting",
      options: WORD,
    });
    const { room, writer, other, type, settleAll, refusing } = opened;
    const before = contentOf(opened);
    replace(opened, writer, [2, 5], "B");
    await settleAll();
    expectText(opened, "01234B567");
    expect(struckIn(opened)).toBe("234");
    expect(reports(opened)).toEqual([{ actor: "writer", textReturned: true }]);
    // One batch: the room takes the strike with the text or neither.
    expect(refusing.sent).toHaveLength(2);
    const ids = refusing.sent.map((batch) =>
      batch.ops.flatMap((op) =>
        "revision" in op && op.revision !== undefined ? [op.revision.id] : [],
      ),
    );
    expect(itemAt(ids, 1).length).toBe(itemAt(ids, 0).length);
    expect(itemAt(ids, 1).filter((id) => itemAt(ids, 0).includes(id))).toEqual(
      [],
    );
    room.input(writer, { type: "undo" });
    await settleAll();
    expect(contentOf(opened)).toEqual(before);
    type(other, "X", 0);
    await settleAll();
    expectText(opened, "X01234567");
  });

  test("leaves what others typed in between", async () => {
    const opened = await openRefused({
      letters: "B",
      mode: "suggesting",
      options: WORD,
    });
    const { writer, other, type, settleAll, room } = opened;
    replace(opened, writer, [2, 6], "B");
    type(other, "X", 4);
    await settleAll();
    expect(struckIn(opened)).toBe("2345");
    expect(itemAt(room.texts(), 0).replace("B", "")).toBe("0123X4567");
    expectText(opened, itemAt(room.texts(), 0));
    room.input(writer, { type: "undo" });
    await settleAll();
    expect(struckIn(opened)).toBe("");
    expectText(opened, "0123X4567");
  });

  test("leaves what somebody else struck to them", async () => {
    const opened = await openRefused({
      letters: "B",
      mode: "suggesting",
      options: WORD,
    });
    const { writer, room, settleAll } = opened;
    const third = await room.join("third", "suggesting");
    replace(opened, writer, [2, 6], "B");
    strike(opened, third, [3, 5]);
    await settleAll();
    expect(struckIn(opened)).toBe("2345");
    room.input(writer, { type: "undo" });
    await settleAll();
    expect(struckIn(opened)).toBe("34");
    expectText(opened, "01234567");
  });

  test("leaves what somebody decided to keep", async () => {
    const opened = await openRefused({
      letters: "B",
      mode: "suggesting",
      options: WORD,
    });
    const { writer, other, room, settleAll } = opened;
    const third = await room.join("third", "suggesting");
    strike(opened, third, [3, 5]);
    await settleAll();
    replace(opened, writer, [2, 6], "B");
    room.input(other, { type: "decide", resolution: "reject", index: 0 });
    await settleAll();
    expect(struckIn(opened)).not.toMatch(/[34]/u);
    expectText(opened, itemAt(room.texts(), 0));
  });

  test("goes back without the strike the last time", async () => {
    const opened = await openRefused({
      letters: "B",
      mode: "suggesting",
      times: 3,
      options: WORD,
    });
    replace(opened, opened.writer, [2, 5], "B");
    await opened.settleAll();
    expect(opened.refusing.sent).toHaveLength(4);
    expect(struckIn(opened)).toBe("");
    const text = itemAt(opened.room.texts(), 0);
    expect(text.replace("B", "")).toBe("01234567");
    expectText(opened, text);
  });

  test("strikes nothing when its text was taken away again", async () => {
    const opened = await openRefused({
      letters: "B",
      mode: "suggesting",
      options: WORD,
    });
    replace(opened, opened.writer, [2, 5], "B");
    opened.room.input(opened.writer, { type: "backspace" });
    await opened.settleAll();
    expect(struckIn(opened)).toBe("");
    expectText(opened, "01234567");
  });

  test("made directly gets its text back and deletes nothing", async () => {
    const opened = await openRefused({ letters: "B", options: WORD });
    replace(opened, opened.writer, [2, 5], "B");
    await opened.settleAll();
    const text = itemAt(opened.room.texts(), 0);
    expect(text.replace("B", "")).toBe("01234567");
    expectText(opened, text);
  });
});
