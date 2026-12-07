/**
 * A paragraph that holds only the mark ending its section.
 *
 * A paragraph whose mark carries a section break (`w:pPr/w:sectPr`, ECMA-376
 * Part 1, §17.6.18) and that holds nothing else shows no list number, and the
 * list it names does not count it, though its own `w:numPr` or its style's
 * numbers it (§17.3.1.19). Templates put such a paragraph, in a numbered
 * heading style, before each chapter; counting it would give every later
 * chapter the next chapter's number. Once the paragraph holds content it
 * takes its number again.
 *
 * Every list reader asks this rule in its own shape: the document model here,
 * the editor's paragraph node in `paragraphHoldsOnlySectionMark`.
 */

import type { Paragraph } from "../types/document";

/** Whether `paragraph` ends a section and holds nothing but empty runs. */
export const holdsOnlySectionMark = (
  paragraph: Pick<Paragraph, "sectionProperties" | "content">,
): boolean =>
  paragraph.sectionProperties !== undefined &&
  paragraph.content.every(
    (item) => item.type === "run" && item.content.length === 0,
  );
