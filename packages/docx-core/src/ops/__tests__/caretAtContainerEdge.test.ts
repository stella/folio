/**
 * A caret at the offset where a content control, link or wrapper opens
 * stands outside it, whatever zero-width leaves the container opens with:
 * a rendered page break, or an empty bidi wrapper, opens the control after
 * the caret as it does without them. Every intent at that caret agrees, so a
 * tab, typed text and a paragraph break all go before the control and leave
 * it whole, with its own id, direct or tracked and accepted.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  Document,
  InlineSdt,
  Paragraph,
  ParagraphContent,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { storyParagraphs } from "../blocks";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  type EditorIntent,
} from "../editorIntent";
import { defaultInsertionGap } from "../gaps";
import { compareGaps, type InlineNode, leafSpans } from "../leaves";
import { paragraphLength } from "../offsets";
import { DOCUMENT_OP_TYPES, OP_STORIES, REVISION_DECISIONS } from "../types";
import { documentArbitrary } from "./documentArbitraries";

const control = (opening: ParagraphContent): InlineSdt => ({
  type: "inlineSdt",
  properties: { sdtType: "richText", id: 1, tag: "clause" },
  content: [opening, { type: "run", content: [{ type: "text", text: "a" }] }],
});

const OPENINGS = {
  "a rendered page break": {
    type: "run",
    content: [{ type: "renderedPageBreak" }],
  },
  "an empty bidi wrapper": {
    type: "inlineWrapper",
    kind: "bidi",
    control: "embedding",
    content: [],
  },
} as const satisfies Record<string, ParagraphContent>;

const documentOf = (first: ParagraphContent[]): Document => ({
  package: {
    document: {
      content: [
        { type: "paragraph", paraId: "00000001", content: first },
        { type: "paragraph", paraId: "00000002", content: [] },
      ],
    },
  },
});

const at = { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 };

const INTENTS: readonly EditorIntent[] = [
  { type: "insertAtom", from: at, to: at, atom: { type: "tab" } },
  { type: "replaceText", from: at, to: at, text: "x" },
  { type: "splitParagraph", at, newBlockId: "0000000A" },
];

const edited = (document: Document, intent: EditorIntent, tracked: boolean) => {
  const allocation = allocateEditorIntentIds(document, intent).unwrap();
  const compiled = compileEditorIntent(document, {
    intent,
    mode: tracked
      ? {
          type: "suggesting",
          revision: {
            id: allocation.revisionId,
            author: "A",
            date: "2026-12-19T00:00:00Z",
          },
          newIds: allocation.newIds,
        }
      : { type: "editing", newIds: allocation.newIds },
  });
  if (compiled.isErr()) throw compiled.error;
  const applied = applyDocumentOps(document, compiled.value.ops);
  if (applied.isErr()) throw applied.error;
  if (!tracked) return applied.value.document;
  const accepted = applyDocumentOp(applied.value.document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: applied.value.revisions,
    decision: REVISION_DECISIONS.ACCEPT,
  });
  if (accepted.isErr()) throw accepted.error;
  return accepted.value.document;
};

for (const [name, opening] of Object.entries(OPENINGS))
  for (const intent of INTENTS)
    for (const tracked of [false, true])
      test(`${intent.type} at the start of a control opening with ${name} goes before it, ${tracked ? "tracked" : "direct"}`, () => {
        const whole = control(opening);
        const document = documentOf([whole]);
        const paragraphs = storyParagraphs(
          edited(document, intent, tracked).package.document,
        ).map(({ paragraph }) => paragraph);
        const controls = paragraphs.flatMap(({ content }) =>
          content.filter(({ type }) => type === "inlineSdt"),
        );
        expect(controls).toEqual([whole]);
        const holder = paragraphs.find(({ content }) =>
          content.includes(controls[0]!),
        );
        expect(holder?.content.at(-1)).toEqual(whole);
        if (intent.type === "splitParagraph")
          expect(paragraphs.at(0)?.content).toEqual([]);
        else expect(holder?.content).toHaveLength(2);
      });

const EDGED = new Set(["hyperlink", "inlineSdt", "inlineWrapper"]);

test(
  "a caret's default gap never cuts into a container at its edge",
  async () => {
    await assertProperty(
      fc.property(documentArbitrary, (document) => {
        for (const { paragraph } of storyParagraphs(document.package.document))
          for (
            let offset = 0;
            offset <= paragraphLength(paragraph);
            offset += 1
          )
            expectOutsideEdges(paragraph, offset);
      }),
      { id: "a caret's default gap never cuts into a container at its edge" },
    );
  },
  propertyTestTimeout(10_000),
);

const expectOutsideEdges = (paragraph: Paragraph, offset: number): void => {
  const gap = defaultInsertionGap(paragraph.content, offset);
  const spans = leafSpans(paragraph.content);
  const containers = new Set<InlineNode>(
    spans.flatMap(({ ancestors }) =>
      ancestors.filter(({ type }) => EDGED.has(type)),
    ),
  );
  for (const container of containers) {
    const held = spans.filter(({ ancestors }) => ancestors.includes(container));
    const cut =
      held.some(({ after }) => compareGaps(after, gap) <= 0) &&
      held.some(({ before }) => compareGaps(before, gap) >= 0);
    if (!cut) continue;
    // A container the gap cuts holds a leaf before its offset and one after.
    expect(held.some(({ before }) => before.offset < offset)).toBe(true);
    expect(held.some(({ after }) => after.offset > offset)).toBe(true);
  }
};
