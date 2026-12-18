/**
 * The SVG a producer writes must be one the PDF backend can draw.
 *
 * The producers and the reader (`display-list/build/vectorPicture.ts`) agree
 * on a subset of SVG that neither states for the other. Wrapping a producer in
 * its own tests holds the two together over every picture those tests make.
 */

import { expect } from "bun:test";

import { FontTable } from "../../display-list/build/fontTable";
import { ImageTable } from "../../display-list/build/imagePrimitives";
import { readVectorPicture } from "../../display-list/build/vectorPicture";
import type { DisplayVectorPicture } from "../../display-list/types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { svgPreviewDataUrl } from "../previewBudget";

/** The picture an SVG reads as; it and every picture inside it must be drawn. */
export const drawnPicture = (svg: string): DisplayVectorPicture => {
  let picture: DisplayVectorPicture | undefined;
  withFakeTextMeasure(
    () => {
      const fonts = new FontTable();
      const images: ImageTable = new ImageTable((source) => {
        const read = readVectorPicture({ svg: source, fonts, images });
        return read.isOk()
          ? { status: "drawn", picture: read.value }
          : { status: "undrawable", reason: read.error.message };
      });
      const src = svgPreviewDataUrl(svg);
      const source = images.snapshot().at(images.intern(src) ?? Number.NaN);
      expect(images.failureFor(src)).toBeUndefined();
      if (source?.format !== "svg" || source.vector?.status !== "drawn") {
        throw new Error(
          source?.format === "svg" && source.vector?.status === "undrawable"
            ? source.vector.reason
            : "expected the SVG to be read",
        );
      }
      expect(source.vector.picture.omissions).toEqual([]);
      picture = source.vector.picture;
    },
    { charWidth: fixedCharWidth(5) },
  );
  if (picture === undefined) {
    throw new Error("expected a picture");
  }
  return picture;
};

/** Why the reader refuses an SVG, or undefined when it reads it. */
export const refusalOf = (svg: string): string | undefined => {
  let reason: string | undefined;
  withFakeTextMeasure(
    () => {
      const fonts = new FontTable();
      const images: ImageTable = new ImageTable(() => ({
        status: "undrawable",
        reason: "a nested picture",
      }));
      const read = readVectorPicture({ svg, fonts, images });
      reason = read.isErr() ? read.error.message : undefined;
    },
    { charWidth: fixedCharWidth(5) },
  );
  return reason;
};

/** `render`, failing the test whose input it turns into an undrawable SVG. */
export const drawable =
  <Input>(render: (input: Input) => string | null) =>
  (input: Input): string | null => {
    const svg = render(input);
    if (svg !== null) {
      drawnPicture(svg);
    }
    return svg;
  };
