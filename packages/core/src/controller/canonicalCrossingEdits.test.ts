/**
 * Two people editing one paragraph at once, the writer or both suggesting.
 * Every pair of edits runs with either one reaching the room first.
 */

import { describe, expect, test } from "bun:test";

import {
  OP_STORIES,
  paragraphLogicalText,
  storyBody,
  storyParagraphs,
} from "@stll/docx-core/ops";

import type { Document, Paragraph } from "../types/document";
import {
  type CrossingRoomOptions,
  openCrossingRoom,
  paragraphDocument,
  type PeerInput,
  type PeerMode,
} from "./__tests__/crossingPeers";

const TEXT = "Some text here";
const MODES: readonly PeerMode[] = ["direct", "suggesting"];

const type = (text: string): PeerInput => ({ type: "text", text });
const select = (from: number, to = from): PeerInput => ({
  type: "select",
  from,
  to,
});
const BACKSPACE: PeerInput = { type: "backspace" };
const ENTER: PeerInput = { type: "enter" };
const BOLD: PeerInput = { type: "bold" };

type Crossing = {
  room?: CrossingRoomOptions;
  modes: { writer: PeerMode; peer: PeerMode };
  first: "writer" | "peer";
  /** What each did before, seen by both. */
  before?: { writer?: readonly PeerInput[]; peer?: readonly PeerInput[] };
  writer: readonly PeerInput[];
  peer: readonly PeerInput[];
};

/** The room once both edits and a third person who joins are in. */
const crossedRoom = async ({
  room = { document: paragraphDocument(TEXT) },
  modes,
  first,
  before = {},
  writer: writes,
  peer: edits,
}: Crossing) => {
  const opened = await openCrossingRoom(room);
  const writer = await opened.join("writer", modes.writer);
  const peer = await opened.join("peer", modes.peer);
  for (const edit of before.writer ?? []) opened.input(writer, edit);
  await opened.deliver();
  for (const edit of before.peer ?? []) opened.input(peer, edit);
  await opened.deliver();
  const write = () => {
    for (const edit of writes) opened.input(writer, edit);
  };
  const edit = () => {
    for (const input of edits) opened.input(peer, input);
  };
  if (first === "writer") {
    write();
    edit();
  } else {
    edit();
    write();
  }
  await opened.deliver();
  await opened.join("third", "direct");
  await opened.deliver();
  const [held, ...shownBy] = opened.contents();
  for (const content of shownBy) expect(content).toEqual(held ?? []);
  return { opened, writer, peer };
};

/** What the room, both people and a third who joins afterwards show. */
const cross = async (crossing: Crossing) => {
  const { opened, writer, peer } = await crossedRoom(crossing);
  return {
    texts: opened.texts(),
    refused: opened.refusals().map(({ actor }) => actor),
    carets: {
      writer: opened.selectionOf(writer).head.offset,
      peer: opened.selectionOf(peer).head.offset,
    },
  };
};

const shown = (text: string) => [text, text, text, text];

describe("a letter continuing a suggestion crosses one typed elsewhere", () => {
  for (const peer of MODES) {
    test(`the ${peer} letter reaches the room first`, async () => {
      expect(
        await cross({
          modes: { writer: "suggesting", peer },
          first: "peer",
          before: { writer: [select(5), type("1")] },
          writer: [type("2")],
          peer: [select(0), type("p")],
        }),
      ).toEqual({
        texts: shown("pSome 12text here"),
        refused: [],
        carets: { writer: 8, peer: 1 },
      });
    });

    test(`the ${peer} letter reaches the room second`, async () => {
      expect(
        await cross({
          modes: { writer: "suggesting", peer },
          first: "writer",
          before: { writer: [select(5), type("1")] },
          writer: [type("2")],
          peer: [select(0), type("p")],
        }),
      ).toEqual({
        texts: shown("pSome 12text here"),
        refused: [],
        carets: { writer: 8, peer: 1 },
      });
    });

    test(`the ${peer} letter lands between two unsent ones`, async () => {
      expect(
        await cross({
          modes: { writer: "suggesting", peer },
          first: "writer",
          writer: [select(5), type("1"), type("2")],
          peer: [select(0), type("p")],
        }),
      ).toEqual({
        texts: shown("pSome 12text here"),
        refused: [],
        carets: { writer: 8, peer: 1 },
      });
    });
  }
});

type Case = {
  name: string;
  before?: Crossing["before"];
  writer: readonly PeerInput[];
  peer: readonly PeerInput[];
  /** Text both orders give, by whether the peer suggests. */
  text: Record<PeerMode, string>;
};

const same = (text: string) => ({ direct: text, suggesting: text });

const CONTINUED = { writer: [select(5), type("1")] };

/** Pairs that give one text whichever arrives first and lose nothing. */
const CASES: readonly Case[] = [
  {
    name: "a letter typed right before the suggestion",
    before: CONTINUED,
    writer: [type("2")],
    peer: [select(5), type("p")],
    text: same("Some p12text here"),
  },
  {
    name: "a letter typed inside the suggestion",
    before: { writer: [select(5), type("123")] },
    writer: [type("4")],
    peer: [select(6), type("p")],
    text: same("Some 1p234text here"),
  },
  {
    name: "a letter continuing the peer's own typing",
    before: { ...CONTINUED, peer: [select(10), type("p")] },
    writer: [type("2")],
    peer: [type("q")],
    text: same("Some 12textpq here"),
  },
  {
    name: "a backspace elsewhere",
    before: CONTINUED,
    writer: [type("2")],
    peer: [select(3), BACKSPACE],
    text: { direct: "Soe 12text here", suggesting: "Some 12text here" },
  },
  {
    name: "a backspace of the suggested letter",
    before: CONTINUED,
    writer: [type("2")],
    peer: [select(6), BACKSPACE],
    text: { direct: "Some 2text here", suggesting: "Some 12text here" },
  },
  {
    name: "formatting elsewhere",
    before: CONTINUED,
    writer: [type("2")],
    peer: [select(8, 12), BOLD],
    text: same("Some 12text here"),
  },
  {
    name: "Enter where the writer types",
    before: CONTINUED,
    writer: [type("2")],
    peer: [select(6), ENTER],
    text: same("Some 12\ntext here"),
  },
  {
    name: "Enter elsewhere",
    before: CONTINUED,
    writer: [type("2")],
    peer: [select(2), ENTER],
    text: same("So\nme 12text here"),
  },
];

describe("a letter continuing typed text crosses", () => {
  for (const { name, before, writer, peer, text } of CASES)
    for (const writerMode of MODES)
      for (const peerMode of MODES)
        test(`${name} (${writerMode} against ${peerMode})`, async () => {
          for (const first of ["writer", "peer"] as const) {
            const { texts, refused } = await cross({
              modes: { writer: writerMode, peer: peerMode },
              first,
              ...(before === undefined ? {} : { before }),
              writer,
              peer,
            });
            expect(refused).toEqual([]);
            expect(texts).toEqual(shown(text[peerMode]));
          }
        });
});

describe("a letter typed where the peer joins paragraphs and deletes", () => {
  const lines = (...texts: string[]): Document => ({
    package: {
      document: {
        content: texts.map((text) => ({
          type: "paragraph" as const,
          content: [
            {
              type: "run" as const,
              content: [{ type: "text" as const, text }],
            },
          ],
        })),
      },
    },
  });
  const WRITE = "write";
  const JOIN = "join";
  const DELETE = "delete";
  for (const mode of MODES)
    for (const order of [
      [WRITE, JOIN, DELETE],
      [JOIN, WRITE, DELETE],
      [JOIN, DELETE, WRITE],
    ])
      test(`${mode}: ${order.join(", ")}`, async () => {
        const room = await openCrossingRoom({
          document: lines("a", "b"),
          target: { story: OP_STORIES.MAIN, paragraph: 1 },
        });
        const writer = await room.join("writer", mode);
        const peer = await room.join("peer", "direct");
        for (const step of order) {
          if (step === WRITE) {
            room.input(writer, { type: "select", from: 0, above: true });
            room.input(writer, type("x"));
          } else if (step === JOIN) room.input(peer, { type: "joinAbove" });
          else {
            room.input(peer, select(0, 1));
            room.input(peer, BACKSPACE);
          }
        }
        await room.deliver();
        await room.join("third", "direct");
        await room.deliver();
        expect(room.refusals()).toEqual([]);
        expect(room.texts()).toEqual(shown("xb"));
        const [held, ...shownBy] = room.contents();
        for (const content of shownBy) expect(content).toEqual(held ?? []);
      });
});

describe("a letter typed into an empty paragraph the peer splits", () => {
  for (const writer of MODES)
    for (const peer of MODES)
      for (const first of ["writer", "peer"] as const)
        test(`${writer} against ${peer}, the ${first} first`, async () => {
          const { opened } = await crossedRoom({
            room: { document: paragraphDocument("") },
            modes: { writer, peer },
            first,
            writer: [type("1")],
            peer: [ENTER],
          });
          expect(opened.refusals()).toEqual([]);
          const paragraphs = storyParagraphs(
            storyBody(opened.room.document, OP_STORIES.MAIN),
          ).map(({ paragraph }) => ({
            original: paragraph.paraId === opened.home,
            text: paragraphLogicalText(paragraph),
          }));
          expect(paragraphs).toHaveLength(2);
          // Enter names the first half anew. A suggested letter that arrives
          // before it stands in that half, as the later of the two goes after
          // the other; any other letter keeps the paragraph it was typed in.
          const beforeEnter = writer === "suggesting" && first === "writer";
          expect(paragraphs).toEqual([
            { original: false, text: beforeEnter ? "1" : "" },
            { original: true, text: beforeEnter ? "" : "1" },
          ]);
        });
});

describe("a letter typed inside text the peer removes first", () => {
  test("it stays beside what is left of a suggestion the peer shortens", async () => {
    expect(
      await cross({
        modes: { writer: "direct", peer: "suggesting" },
        first: "peer",
        before: { peer: [select(5), type("123")] },
        writer: [select(7), type("p")],
        peer: [select(5, 7), BACKSPACE],
      }),
    ).toEqual({
      texts: shown("Some p3text here"),
      refused: [],
      carets: { writer: 6, peer: 5 },
    });
  });

  for (const writer of MODES) {
    test(`${writer}: it stands where deleted text was`, async () => {
      expect(
        await cross({
          modes: { writer, peer: "direct" },
          first: "peer",
          writer: [select(7), type("1")],
          peer: [select(5, 9), BACKSPACE],
        }),
      ).toEqual({
        texts: shown("Some 1 here"),
        refused: [],
        carets: { writer: 6, peer: 5 },
      });
    });

    test(`${writer}: it follows struck text, and the caret with it`, async () => {
      expect(
        await cross({
          modes: { writer, peer: "suggesting" },
          first: "peer",
          writer: [select(7), type("1"), type("2")],
          peer: [select(5, 9), BACKSPACE],
        }),
      ).toEqual({
        texts: shown("Some text12 here"),
        refused: [],
        carets: { writer: 11, peer: 5 },
      });
    });
  }

  test("a suggested deletion around a letter that arrived first is taken back", async () => {
    const { texts, refused } = await cross({
      modes: { writer: "suggesting", peer: "suggesting" },
      first: "writer",
      writer: [select(7), type("1")],
      peer: [select(5, 9), BACKSPACE],
    });
    expect(texts).toEqual(shown("Some te1xt here"));
    expect(refused).toEqual(["peer"]);
  });

  test("text replacing a selection keeps a letter typed inside it", async () => {
    const { texts, refused } = await cross({
      modes: { writer: "direct", peer: "direct" },
      first: "peer",
      writer: [select(5, 9), type("1")],
      peer: [select(7), type("p")],
    });
    expect(texts).toEqual(shown("Some p1 here"));
    expect(refused).toEqual([]);
  });
});

const paragraph = (text: string): Paragraph => ({
  type: "paragraph",
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const HEADER = { kind: "header", rId: "rIdHeader" } as const;
const NOTE = { kind: "footnote", id: 12 } as const;

const PLACES: Record<string, CrossingRoomOptions> = {
  "a table cell": {
    document: {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  cells: [{ type: "tableCell", content: [paragraph(TEXT)] }],
                },
              ],
            },
            paragraph("After"),
          ],
        },
      },
    },
  },
  "a header": {
    target: { story: HEADER, paragraph: 0 },
    document: {
      package: {
        document: {
          content: [paragraph("Body")],
          finalSectionProperties: {
            headerReferences: [{ type: "default", rId: HEADER.rId }],
          },
        },
        headers: new Map([
          [
            HEADER.rId,
            {
              type: "header",
              hdrFtrType: "default",
              content: [paragraph(TEXT)],
            },
          ],
        ]),
      },
    } satisfies Document,
  },
  "a footnote": {
    target: { story: NOTE, paragraph: 0 },
    document: {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [
                    { type: "text", text: "Ref" },
                    { type: "footnoteRef", id: NOTE.id },
                  ],
                },
              ],
            },
          ],
        },
        footnotes: [
          { type: "footnote", id: NOTE.id, content: [paragraph(TEXT)] },
        ],
      },
    } satisfies Document,
  },
};

describe("a continued suggestion crosses typing", () => {
  for (const [place, room] of Object.entries(PLACES))
    test(`in ${place}`, async () => {
      for (const first of ["writer", "peer"] as const) {
        const { texts, refused } = await cross({
          room,
          modes: { writer: "suggesting", peer: "suggesting" },
          first,
          before: CONTINUED,
          writer: [type("2")],
          peer: [select(0), type("p")],
        });
        expect(refused).toEqual([]);
        expect(new Set(texts).size).toBe(1);
        expect(texts.at(0)).toContain("pSome 12text here");
      }
    });
});
