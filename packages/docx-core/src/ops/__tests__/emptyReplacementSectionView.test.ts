/**
 * A block replacement that only removes paragraphs keeps the section metadata:
 * one that also changes it is refused, whether or not a paragraph stays beside
 * the removed one.
 */
import { expect, test } from "bun:test";

import type { Paragraph, Section } from "../../model/document";
import { applyDocumentOp } from "../apply";
import { captureSectionView } from "../blocks";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import { DOCUMENT_OP_TYPES, OP_STORIES } from "../types";

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});
const first = paragraph("00000001", "First");
const second = paragraph("00000002", "Second");
const sectionOf = (pageWidth: number, content: Paragraph[]): Section[] => [
  { properties: { pageWidth }, content },
];

test.each([
  { name: "first", removed: first, kept: second },
  { name: "last", removed: second, kept: first },
])(
  "an empty replacement of the $name paragraph refuses a section change",
  ({ removed, kept }) => {
    const before = sectionOf(12_240, [first, second]);
    const applied = applyDocumentOp(
      {
        package: {
          document: { content: [first, second], sections: before },
        },
      },
      {
        type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
        story: OP_STORIES.MAIN,
        expected: [removed],
        blocks: [],
        sectionView: {
          expected: captureSectionView(before),
          restore: captureSectionView(sectionOf(11_906, [kept])),
        },
      },
    );
    expect(applied.isErr() ? applied.error.reason : "applied").toBe(
      DOCUMENT_OP_REFUSAL_REASONS.SECTION_BOUNDARY,
    );
  },
);
