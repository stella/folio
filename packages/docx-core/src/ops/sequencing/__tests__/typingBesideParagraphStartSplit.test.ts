/**
 * Text typed at the start of a paragraph another person splits there goes
 * with the paragraph's text; typed into an empty one, it stays with the
 * paragraph's id. Both orders leave the same paragraphs, but for a tracked
 * letter.
 */

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { NO_READER_CAPTURES } from "../../../model/content";
import type { Document } from "../../../model/document";
import { formatParaId } from "../../ids";
import { paragraphLogicalText } from "../../offsets";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  type RevisionStamp,
  SPLIT_HALVES,
  type SplitHalf,
} from "../../types";
import { createClient } from "../client";
import type { DocumentBatch } from "../envelope";
import { createSequencer } from "../sequencer";

const PARAGRAPH = "10000001";
const START = {
  story: OP_STORIES.MAIN,
  blockId: PARAGRAPH,
  offset: 0,
  zeroWidthBefore: 0,
};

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

const typed = (revision?: RevisionStamp): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
  at: START,
  slice: {
    content: [{ type: "run", content: [{ type: "text", text: "X" }] }],
    openStart: 0,
    openEnd: 0,
  },
  ...(revision === undefined ? {} : { revision }),
});

const split = (newHalf: SplitHalf, newBlockId: string): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
  at: START,
  newBlockId,
  newHalf,
});

const batch = (actor: string, ops: readonly DocumentOp[]): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId: `${actor}-1`,
  actor,
  baseRev: 0,
  ops,
});

const paragraphs = (document: Document) =>
  document.package.document.content.map((block) =>
    block.type === "paragraph"
      ? {
          original: block.paraId === PARAGRAPH,
          text: paragraphLogicalText(block),
        }
      : panic("The body holds paragraphs."),
  );

/** What the room holds once both edits are in, and the typing client shows. */
const both = ({
  text,
  newHalf,
  first,
  tracked,
}: {
  text: string;
  newHalf: SplitHalf;
  first: "typing" | "split";
  tracked: boolean;
}) => {
  const sequencer = createSequencer(base(text));
  const client = createClient(base(text));
  const leased = (actor: string, kind: "revision" | "paragraph"): number =>
    sequencer
      .grantIdLease(actor)
      .unwrap()
      .blocks.find((block) => block.kind === kind)?.start ??
    panic("A lease holds ids of every kind.");
  const typing = batch("typing", [
    typed(
      tracked
        ? {
            id: leased("typing", "revision"),
            author: "Reviewer",
            date: "2026-01-01T00:00:00Z",
          }
        : undefined,
    ),
  ]);
  client.enqueue(typing).unwrap();
  const splitting = batch("split", [
    split(newHalf, formatParaId(leased("split", "paragraph"))),
  ]);
  for (const submitted of first === "typing"
    ? [typing, splitting]
    : [splitting, typing])
    expect(sequencer.submit(submitted)).toMatchObject({ type: "ack" });
  for (const sequenced of sequencer.broadcasts)
    client.receiveBroadcast(sequenced);
  expect(client.notices).toEqual([]);
  expect(paragraphs(client.document)).toEqual(paragraphs(sequencer.document));
  return paragraphs(sequencer.document);
};

for (const newHalf of [SPLIT_HALVES.FIRST, SPLIT_HALVES.SECOND])
  for (const first of ["typing", "split"] as const)
    describe(`the ${newHalf} half new, the ${first} first`, () => {
      const pair = (original: string, made: string) =>
        newHalf === SPLIT_HALVES.FIRST
          ? [
              { original: false, text: made },
              { original: true, text: original },
            ]
          : [
              { original: true, text: original },
              { original: false, text: made },
            ];

      test("the letter goes with the text it was typed before", () => {
        expect(both({ text: "ab", newHalf, first, tracked: false })).toEqual(
          newHalf === SPLIT_HALVES.FIRST ? pair("Xab", "") : pair("", "Xab"),
        );
      });

      test("the letter stays in an empty paragraph", () => {
        expect(both({ text: "", newHalf, first, tracked: false })).toEqual(
          pair("X", ""),
        );
      });

      // A tracked letter and a split at one gap stand in the order they
      // arrive: the later one goes after the other.
      test("a tracked letter in an empty paragraph goes by the order", () => {
        const texts = first === "typing" ? ["X", ""] : ["", "X"];
        expect(
          both({ text: "", newHalf, first, tracked: true }).map(
            ({ text }) => text,
          ),
        ).toEqual(texts);
      });
    });
