import { describe, expect, test } from "bun:test";

import type { EmbeddedFont } from "../../fonts/embeddedFonts";
import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { FontTable } from "./fontTable";

const face = (
  weight: EmbeddedFont["weight"],
  style: EmbeddedFont["style"] = "normal",
): EmbeddedFont => ({
  family: "folio-embedded-nonce-Brand Sans",
  originalFamily: "Brand Sans",
  style,
  weight,
  bytes: new Uint8Array([weight === 700 ? 7 : 4, style === "italic" ? 1 : 0]),
  subsetted: false,
});

const embeddedIdOf = (
  table: FontTable,
  request: { bold?: boolean; italic?: boolean },
): string | undefined => {
  const ref = table.intern({
    fontFamily: "Brand Sans",
    ...request,
    measureStyle: { fontFamily: "Brand Sans", fontSize: 11 },
  });
  return table.snapshot()[ref]?.embedded?.id;
};

describe("FontTable embedded faces", () => {
  test("a bold run takes the embedded bold face when the family has one", () => {
    withFakeTextMeasure(() => {
      const table = new FontTable([face(400), face(700)]);

      expect(embeddedIdOf(table, { bold: true })).toBe(
        "folio-embedded-nonce-Brand Sans:700:normal",
      );
    });
  });

  test("a bold run takes the regular face of its style when no bold one is embedded", () => {
    withFakeTextMeasure(() => {
      const table = new FontTable([face(400), face(400, "italic")]);

      expect(embeddedIdOf(table, { bold: true })).toBe(
        "folio-embedded-nonce-Brand Sans:400:normal",
      );
      expect(embeddedIdOf(table, { bold: true, italic: true })).toBe(
        "folio-embedded-nonce-Brand Sans:400:italic",
      );
    });
  });

  test("a regular run never takes a bold face", () => {
    withFakeTextMeasure(() => {
      const table = new FontTable([face(700)]);

      expect(embeddedIdOf(table, {})).toBeUndefined();
    });
  });
});
