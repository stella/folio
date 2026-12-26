/**
 * Ends at one offset of one paragraph name one gap, a caret, however many of
 * them name it: an end that names no gap takes the other end's, and with
 * neither named the caret stands at the default insertion gap. Typing there
 * gives one document for every way of naming the same gap.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import { defaultInsertionGap } from "../gaps";
import { zeroWidthLeavesAt } from "../leaves";
import { OP_STORIES, type TextPosition } from "../types";

const DATE = "2026-01-01T00:00:00Z";
const PARA_ID = "10000001";
const WORDS = ["ab", "c", "de"] as const;

type Marker = { kind: "comment" | "bookmark"; start: number; end: number };
/**
 * A word, standing or in a pending insertion by the typing author or another,
 * and in a link or not.
 */
type Piece = {
  text: (typeof WORDS)[number];
  inserted?: "A" | "B";
  linked?: true;
};
type Case = {
  words: Piece[];
  markers: Marker[];
  at: number;
  named: number;
  text: "new" | "";
  mode: "direct" | "suggesting";
};

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

/** One paragraph of words, with comment ranges and bookmarks between them. */
const documentOf = ({ words, markers }: Case): Document => {
  const content: ParagraphContent[] = [];
  for (let at = 0; at <= words.length; at++) {
    for (const [id, { kind, start, end }] of markers.entries()) {
      if (end === at && start !== at)
        content.push(
          ...(kind === "comment"
            ? [
                { type: "commentRangeEnd" as const, id },
                { type: "commentReference" as const, id },
              ]
            : [{ type: "bookmarkEnd" as const, id }]),
        );
      if (start === at)
        content.push(
          kind === "comment"
            ? { type: "commentRangeStart", id }
            : { type: "bookmarkStart", id, name: `mark${String(id)}` },
        );
      // An empty range opens before it ends.
      if (end === at && start === at)
        content.push(
          ...(kind === "comment"
            ? [
                { type: "commentRangeEnd" as const, id },
                { type: "commentReference" as const, id },
              ]
            : [{ type: "bookmarkEnd" as const, id }]),
        );
    }
    const word = words[at];
    if (word === undefined) continue;
    const linked: ParagraphContent =
      word.linked === undefined
        ? run(word.text)
        : {
            type: "hyperlink",
            rId: "rId9",
            href: "https://example.org",
            children: [
              { type: "run", content: [{ type: "text", text: word.text }] },
            ],
          };
    content.push(
      word.inserted === undefined
        ? linked
        : {
            type: "insertion",
            info: { id: 50 + at, author: word.inserted, date: DATE },
            content: [linked],
          },
    );
  }
  return {
    package: {
      document: {
        content: [{ type: "paragraph", paraId: PARA_ID, content }],
        comments: markers.flatMap(({ kind }, id) =>
          kind === "comment"
            ? [
                {
                  id,
                  author: "R",
                  date: DATE,
                  anchorKind: "range" as const,
                  content: [
                    {
                      type: "paragraph" as const,
                      paraId: `0A0000${String(id).padStart(2, "0")}`,
                      content: [run("Note.")],
                    },
                  ],
                },
              ]
            : [],
        ),
      },
    },
  };
};

type End = Pick<TextPosition, "offset" | "zeroWidthBefore">;

type Typed = { from: End; to: End; text: Case["text"]; mode: Case["mode"] };

const typed = (document: Document, { from, to, text, mode }: Typed) => {
  const intent = {
    type: "replaceText" as const,
    from: { story: OP_STORIES.MAIN, blockId: PARA_ID, ...from },
    to: { story: OP_STORIES.MAIN, blockId: PARA_ID, ...to },
    text,
  };
  const ids = allocateEditorIntentIds(document, intent).unwrap();
  const compiled = compileEditorIntent(document, {
    intent,
    mode:
      mode === "direct"
        ? { type: "editing", newIds: ids.newIds }
        : {
            type: "suggesting",
            revision: { id: ids.revisionId, author: "A", date: DATE },
            newIds: ids.newIds,
          },
  });
  if (compiled.isErr()) return { refused: compiled.error.message };
  const applied = applyDocumentOps(document, compiled.value.ops);
  if (applied.isErr()) return { refused: applied.error.message };
  return {
    document: applied.value.document,
    selection: compiled.value.selection,
  };
};

const caseArbitrary: fc.Arbitrary<Case> = fc
  .array(
    fc.record(
      {
        text: fc.constantFrom(...WORDS),
        inserted: fc.constantFrom("A" as const, "B" as const),
        linked: fc.constant(true as const),
      },
      { requiredKeys: ["text"] },
    ),
    { minLength: 1, maxLength: 3 },
  )
  .chain((words) => {
    const boundary = fc.nat({ max: words.length });
    return fc.record({
      words: fc.constant(words),
      markers: fc.array(
        fc
          .tuple(fc.constantFrom("comment", "bookmark"), boundary, boundary)
          .map(([kind, left, right]) => ({
            kind,
            start: Math.min(left, right),
            end: Math.max(left, right),
          })),
        { minLength: 1, maxLength: 3 },
      ),
      at: boundary,
      // Up to three empty comments' nine leaves can stand at one boundary.
      named: fc.nat({ max: 12 }),
      text: fc.constantFrom("new" as const, "" as const),
      mode: fc.constantFrom("direct", "suggesting"),
    });
  });

test(
  "typing at a gap gives one document however its two ends name it",
  async () => {
    await assertProperty(
      fc.property(caseArbitrary, (drawn) => {
        const document = documentOf(drawn);
        const paragraph = document.package.document.content[0];
        if (paragraph?.type !== "paragraph")
          throw new TypeError("Missing paragraph");
        const offset = drawn.words
          .slice(0, drawn.at)
          .map(({ text }) => text)
          .join("").length;
        const markers = zeroWidthLeavesAt(paragraph.content, offset).length;
        const gap = { offset, zeroWidthBefore: drawn.named % (markers + 1) };
        const unnamed = { offset };
        const at = (from: End, to: End) =>
          typed(document, { from, to, text: drawn.text, mode: drawn.mode });
        const both = at(gap, gap);
        // Typing at a caret is never refused, so no case passes vacuously.
        expect(both).toHaveProperty("document");
        expect(at(gap, unnamed)).toEqual(both);
        expect(at(unnamed, gap)).toEqual(both);
        const fallback = defaultInsertionGap(paragraph.content, offset);
        const defaulted = at(fallback, fallback);
        expect(defaulted).toHaveProperty("document");
        expect(at(unnamed, unnamed)).toEqual(defaulted);
      }),
      { id: "a caret's ends name one gap", numRuns: 200 },
    );
  },
  propertyTestTimeout(60_000),
);
