import { expect, setDefaultTimeout, test } from "bun:test";

setDefaultTimeout(propertyTestTimeout(30_000));
import * as fc from "fast-check";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { CLEARED_LIST_RENDERING_ATTRS } from "./listMarker";
import { hasListRendering, listRenderingAttrPatch } from "./listRenderingAttrs";
import { schema } from "./schema";

test("folded LISTNUM display text stays literal while numbered and symbol-font bullet markers resolve", async () => {
  await assertProperty(
    fc.property(
      fc.record({
        suffix: fc.string({
          unit: fc.constantFrom("a", "ž", "😀", "%", "1", "\t"),
          minLength: 1,
          maxLength: 12,
        }),
        start: fc.integer({ min: 1, max: 9 }),
        kind: fc.constantFrom("decimal", "bullet"),
        templateKind: fc.constantFrom("dynamic", "literal", "cleared"),
      }),
      ({ suffix, start, kind, templateKind }) => {
        const bullet = kind === "bullet";
        const decimalTemplate = templateKind === "literal" ? "Article" : "%1.";
        const decimalMarker =
          templateKind === "literal" ? "Article" : `${start}.`;
        const nextDecimalMarker =
          templateKind === "literal" ? "Article" : `${start + 1}.`;
        const markerTemplate = bullet ? "\uF0B7" : decimalTemplate;
        const baseMarker = bullet ? "•" : decimalMarker;
        const rendering = {
          level: 0,
          numId: 1,
          isBullet: bullet,
          numFmt: kind,
          markerTemplate,
          levelStarts: [start],
          ...(bullet
            ? {
                markerFormatting: {
                  fontFamily: { ascii: "Symbol", hAnsi: "Symbol" },
                },
              }
            : {}),
        };
        const numPr = paragraphNumberingReference({ numId: 1, ilvl: 0 });
        const doc = schema.node("doc", null, [
          schema.node(
            "paragraph",
            {
              numPr,
              ...listRenderingAttrPatch({
                ...rendering,
                marker:
                  templateKind === "cleared"
                    ? `${baseMarker}\t${suffix}`
                    : `outdated\t${suffix}`,
                foldedMarkerSuffix: suffix,
              }),
              ...(templateKind === "cleared"
                ? { listMarkerTemplate: null }
                : {}),
            },
            schema.text("first"),
          ),
          schema.node(
            "paragraph",
            {
              numPr,
              ...CLEARED_LIST_RENDERING_ATTRS,
              ...listRenderingAttrPatch({
                ...rendering,
                marker: templateKind === "literal" ? "Article" : "outdated",
              }),
            },
            schema.text("second"),
          ),
        ]);
        const markers = toFlowBlocks(doc)
          .filter((block) => block.kind === "paragraph")
          .map((block) => block.attrs?.listMarker);
        expect(markers).toEqual([
          `${baseMarker}\t${suffix}`,
          bullet ? "•" : nextDecimalMarker,
        ]);
      },
    ),
    {
      numRuns: 50,
      id: "folded LISTNUM display text stays literal while numbered and symbol-font bullet markers resolve",
    },
  );
});

test("an empty level marker remains an empty marker through layout conversion", () => {
  const numPr = paragraphNumberingReference({ numId: 1, ilvl: 0 });
  const rendering = {
    level: 0,
    numId: 1,
    isBullet: false,
    isLegal: true,
    numFmt: "none",
    marker: "",
    markerTemplate: "",
    markerSuffix: "tab",
  } as const satisfies Parameters<typeof listRenderingAttrPatch>[0];
  const ordinaryNone = { ...rendering, isLegal: false };
  const doc = schema.node("doc", null, [
    schema.node(
      "paragraph",
      {
        numPr,
        ...listRenderingAttrPatch(rendering),
      },
      schema.text("first"),
    ),
    schema.node(
      "paragraph",
      {
        numPr,
        ...listRenderingAttrPatch({ ...ordinaryNone, marker: "" }),
      },
      schema.text("ordinary none"),
    ),
  ]);

  const paragraphs = toFlowBlocks(doc).filter(
    (block) => block.kind === "paragraph",
  );
  expect(paragraphs.map((paragraph) => paragraph.attrs?.listMarker)).toEqual([
    "",
    undefined,
  ]);
  expect(paragraphs.at(0)?.attrs?.listMarkerSuffix).toBe("tab");
});

test("none numbering renders only for a legal-numbering level", () => {
  const ordinaryNone = {
    listMarkerTemplate: "",
    listIsLegal: false,
    listNumFmt: "none",
  } as const satisfies Parameters<typeof hasListRendering>[0];
  const legalNone = {
    listMarkerTemplate: "",
    listIsLegal: true,
    listNumFmt: "none",
  } as const satisfies Parameters<typeof hasListRendering>[0];

  expect(hasListRendering(ordinaryNone)).toBe(false);
  expect(hasListRendering(legalNone)).toBe(true);
});

test("unnumbered parent levels restart children without painting a parent marker", async () => {
  await assertProperty(
    fc.property(
      fc.array(fc.integer({ min: 1, max: 4 }), { minLength: 2, maxLength: 6 }),
      fc.integer({ min: 1, max: 12 }),
      fc.integer({ min: 1, max: 5 }),
      (sizes, parentStart, childStart) => {
        const paragraph = (ilvl: number) =>
          schema.node(
            "paragraph",
            {
              numPr: paragraphNumberingReference({ numId: 1, ilvl }),
              listNumFmt: ilvl === 0 ? "none" : "decimal",
              listMarkerTemplate: ilvl === 0 ? "" : "%1.%2.",
              listLevelNumFmts: ["none", "decimal"],
              listLevelStarts: [parentStart, childStart],
              listIsLegal: ilvl === 1,
            },
            schema.text("clause"),
          );
        const doc = schema.node(
          "doc",
          null,
          sizes.flatMap((size) => [
            paragraph(0),
            ...Array.from({ length: size }, () => paragraph(1)),
          ]),
        );
        const markers = toFlowBlocks(doc).flatMap((block) =>
          block.kind === "paragraph" ? [block.attrs?.listMarker] : [],
        );
        expect(markers).toEqual(
          sizes.flatMap((size, section) => [
            undefined,
            ...Array.from(
              { length: size },
              (_, index) => `${parentStart + section}.${childStart + index}.`,
            ),
          ]),
        );
      },
    ),
    {
      id: "unnumbered parent levels restart children without painting a parent marker",
      numRuns: 50,
    },
  );
});
