/**
 * A package laid out headlessly and its display list, built the way the PDF
 * export builds them.
 *
 * The export and anything that checks the export against the layout it was
 * built from must lay out and build with the same inputs: a check that built
 * its own list from a subset of them would audit a page the export never
 * painted.
 */

import { Result } from "better-result";

import { survivingComments } from "@stll/docx-core/ops";

import { buildDisplayList } from "./display-list/build/buildDisplayList";
import { displayCommentsFrom } from "./display-list/build/commentAnnotations";
import { readVectorPicture } from "./display-list/build/vectorPicture";
import type { DisplayList, DisplayMetadata } from "./display-list/types";
import {
  type HeadlessLayoutError,
  type HeadlessLayoutResult,
  layoutDocxHeadless,
} from "./headless-layout";
import type { DocxInput } from "./utils/docxInput";

export type HeadlessDisplayList = {
  readonly laidOut: HeadlessLayoutResult;
  readonly list: DisplayList;
};

/** Measures with whatever provider is installed; the caller installs one. */
export const layoutHeadlessDisplayList = async (
  input: DocxInput,
  metadata?: DisplayMetadata,
): Promise<Result<HeadlessDisplayList, HeadlessLayoutError>> => {
  const laidOut = await layoutDocxHeadless(input, { pageGap: 0 });
  if (laidOut.isErr()) return Result.err(laidOut.error);
  const { value } = laidOut;
  const list = buildDisplayList({
    layout: value.layout,
    blockLookup: value.blockLookup,
    // Without these the producer must assume every render-option construct
    // might be present, and reports a gap for a document that has none.
    documentFeatures: value.documentFeatures,
    // The page furniture the layout does not carry: page borders, the
    // watermark, the header and footer stories, the footnote bodies. An export
    // that omits them prints the body of a page rather than the page.
    ...value.furniture,
    embeddedFonts: value.embeddedFonts,
    readVectorPicture,
    ...(value.document.package.document.comments === undefined
      ? {}
      : { comments: displayCommentsFrom(survivingComments(value.document)) }),
    ...(metadata === undefined ? {} : { metadata }),
  });
  return Result.ok({ laidOut: value, list });
};
