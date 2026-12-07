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

import type { Paragraph, Run } from "../types/document";

/** A run the editor keeps no node for: nothing but zero-length text. */
const isEmptyRun = (run: Run): boolean =>
  run.content.every((item) => item.type === "text" && item.text === "");

/**
 * Whether `paragraph` ends a section and holds nothing but empty runs, bare or
 * in a hyperlink: the content the editor's paragraph keeps no node for.
 */
export const holdsOnlySectionMark = (
  paragraph: Pick<Paragraph, "sectionProperties" | "content">,
): boolean =>
  paragraph.sectionProperties !== undefined &&
  paragraph.content.every((item) => {
    switch (item.type) {
      case "run":
        return isEmptyRun(item);
      case "hyperlink":
        return item.children.every(
          (child) => child.type === "run" && isEmptyRun(child),
        );
      default:
        return false;
    }
  });
