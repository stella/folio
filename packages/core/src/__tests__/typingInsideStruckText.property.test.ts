/**
 * Typed text stands where the caret is, also inside struck text, where it
 * parts the deletion. Taking the deletion back therefore reads as the source
 * with the text typed at that place, and rejecting a suggestion restores the
 * source itself.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  createCanonicalEditorHarness,
  resolveCanonicalHarnessDocument,
} from "../../../../test/canonicalEditorHarness";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { ParagraphContent, Run } from "../types/content";
import type { Document } from "../types/document";
import { findTextblock, HARNESS_AUTHOR } from "./editorHarness";

type Piece = { text: string; bold: boolean };
type Segment = { revision: "plain" | "own" | "other"; pieces: Piece[] };

const TYPED = "XY";

const piece = fc.record({
  text: fc.constantFrom("a", "bcd", "{{client}}", "}}{{na", "me}}", "{% if x"),
  bold: fc.boolean(),
});
const segment: fc.Arbitrary<Segment> = fc.record({
  revision: fc.constantFrom("plain", "own", "other"),
  pieces: fc.array(piece, { minLength: 1, maxLength: 3 }),
});
/** At least one struck segment stands between the generated neighbours. */
const segments = fc
  .tuple(
    fc.array(segment, { maxLength: 2 }),
    segment.map(({ pieces }): Segment => ({ revision: "other", pieces })),
    fc.array(segment, { maxLength: 2 }),
  )
  .map(([before, struck, after]) => before.concat(struck, after));

const documentOf = (source: readonly Segment[]): Document => {
  const content = source.map(({ revision, pieces }, index) => {
    const runs = pieces.map(({ text, bold }): Run => ({
      type: "run",
      ...(bold ? { formatting: { bold } } : {}),
      content: [{ type: "text", text }],
    }));
    if (revision === "plain") return runs;
    const author = revision === "own" ? HARNESS_AUTHOR : "Other reviewer";
    const info = { id: 40 + index, author, date: "2026-10-07T00:00:00Z" };
    return [
      { type: "deletion", info, content: runs } satisfies ParagraphContent,
    ];
  });
  return {
    package: {
      document: {
        content: [
          { type: "paragraph", paraId: "12345678", content: content.flat() },
        ],
      },
    },
  };
};

const textOf = (source: readonly Segment[], shown: "all" | "kept"): string =>
  source
    .filter(({ revision }) => shown === "all" || revision === "plain")
    .flatMap(({ pieces }) => pieces.map(({ text }) => text))
    .join("");

const savedText = (model: Document): string => {
  const read = (items: readonly ParagraphContent[]): string =>
    items
      .map((item) => {
        if (item.type === "run")
          return item.content
            .map((part) => (part.type === "text" ? part.text : ""))
            .join("");
        if (item.type === "insertion" || item.type === "deletion")
          return read(item.content);
        return panic(`Unexpected paragraph content ${item.type}.`);
      })
      .join("");
  return model.package.document.content
    .map((block) => (block.type === "paragraph" ? read(block.content) : ""))
    .join("\n");
};

/** The kept text on each side of an offset into the whole text. */
const keptAround = (source: readonly Segment[], offset: number) => {
  let start = 0;
  let before = "";
  for (const { revision, pieces } of source) {
    const text = pieces.map((part) => part.text).join("");
    if (revision === "plain")
      before += text.slice(0, Math.max(0, offset - start));
    start += text.length;
  }
  return { before, after: textOf(source, "kept").slice(before.length) };
};

test(
  "text typed at any offset of struck and kept text stands at that offset",
  () => {
    let insideStruck = 0;
    assertProperty(
      fc.property(
        segments,
        fc.nat({ max: 200 }),
        fc.constantFrom("editing", "suggesting"),
        (source, share, mode) => {
          const whole = textOf(source, "all");
          const offset = share % (whole.length + 1);
          const typed = whole.slice(0, offset) + TYPED + whole.slice(offset);
          const { before, after } = keptAround(source, offset);
          const harness = createCanonicalEditorHarness(
            documentOf(source),
            mode,
          );
          try {
            const { doc } = harness.state;
            const caret = 1 + (findTextblock(doc, whole)?.pos ?? Number.NaN);
            const caretAt = doc.resolve(caret + offset);
            if (
              caretAt.textOffset > 0 &&
              caretAt.nodeAfter?.marks.some((m) => m.type.name === "deletion")
            )
              insideStruck += 1;

            harness.history.setSelection(caret + offset, caret + offset);
            harness.typeText(TYPED);
            expect(harness.refusals).toEqual([]);
            expect(harness.state.doc.textContent).toBe(typed);

            const saved = harness.snapshot();
            const accepted = resolveCanonicalHarnessDocument(saved, "accept");
            expect(savedText(accepted.model)).toBe(before + TYPED + after);
            const rejected = resolveCanonicalHarnessDocument(saved, "reject");
            expect(savedText(rejected.model)).toBe(
              mode === "editing" ? typed : whole,
            );

            harness.history.undo();
            expect(harness.state.doc.textContent).toBe(whole);
          } finally {
            harness.dispose();
          }
        },
      ),
      { id: "typing-inside-struck-text", numRuns: 150 },
    );
    expect(insideStruck).toBeGreaterThan(10);
  },
  propertyTestTimeout(60_000),
);
