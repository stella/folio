/**
 * The verifier reads each resolved view's final section and checks it
 * against the document that view must reproduce: the same properties and
 * references, but for a reference the view adds that names a story rendering
 * there as none.
 */
import { describe, expect, spyOn, test } from "bun:test";

import { getFolioDocxComparisonAccess } from "../ai-edits/headless";
import { createDocx } from "../docx/rezip";
import type {
  Document,
  HeaderFooter,
  SectionProperties,
} from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { applyComparison, parseComparison, planComparison } from "./compare";
import { finalSectionAgrees } from "./headerFooterPresence";

const blank: HeaderFooter = {
  type: "header",
  hdrFtrType: "default",
  content: [{ type: "paragraph", content: [] }],
};
const written: HeaderFooter = {
  ...blank,
  content: [
    {
      type: "paragraph",
      content: [{ type: "run", content: [{ type: "text", text: "Header" }] }],
    },
  ],
};

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
/** An emptied paragraph: its revision-session ids stay. */
const emptied: HeaderFooter = {
  ...blank,
  content: [
    {
      type: "paragraph",
      content: [],
      paraId: "36680892",
      preservedAttributes: [
        { namespace: W, name: "rsidR", value: "00660E25" },
        { namespace: W, name: "rsidRDefault", value: "00660E25" },
      ],
    },
  ],
};
const ruled: HeaderFooter = {
  ...blank,
  content: [
    {
      type: "paragraph",
      content: [],
      formatting: {
        borders: {
          bottom: { style: "single", color: { rgb: "E2E8F0" }, size: 2 },
        },
      },
    },
  ],
};

const resolvedWith = (
  properties: SectionProperties,
  header: HeaderFooter,
): { properties: SectionProperties; document: Document } => {
  const document = createEmptyDocument();
  document.package.headers = new Map([["rId_view", header]]);
  return { properties, document };
};

const referenced = (rId: string): SectionProperties => ({
  headerReferences: [{ type: "default", rId }],
});

describe("a resolved final section", () => {
  test("agrees with the same properties and references", () => {
    expect(
      finalSectionAgrees({
        actual: resolvedWith(
          { ...referenced("rId_view"), pageWidth: 11_906 },
          written,
        ),
        expected: { ...referenced("rId_view"), pageWidth: 11_906 },
      }),
    ).toBe(true);
  });

  test("disagrees where a property differs", () => {
    expect(
      finalSectionAgrees({
        actual: resolvedWith({ pageWidth: 12_240 }, written),
        expected: { pageWidth: 11_906 },
      }),
    ).toBe(false);
  });

  test("agrees with a reference it adds only where the story renders as none", () => {
    for (const [header, agrees] of [
      [blank, true],
      [emptied, true],
      [ruled, false],
      [written, false],
    ] as const)
      expect(
        finalSectionAgrees({
          actual: resolvedWith(referenced("rId_view"), header),
          expected: {},
        }),
      ).toBe(agrees);
  });

  test("disagrees where it drops or renames a reference", () => {
    expect(
      finalSectionAgrees({
        actual: resolvedWith({}, written),
        expected: referenced("rId_view"),
      }),
    ).toBe(false);
    expect(
      finalSectionAgrees({
        actual: resolvedWith(referenced("rId_view"), written),
        expected: referenced("rId_other"),
      }),
    ).toBe(false);
  });

  test("compares an absent section as an empty one", () => {
    expect(
      finalSectionAgrees({
        actual: { properties: undefined, document: createEmptyDocument() },
        expected: {},
      }),
    ).toBe(true);
  });
});

const sectionDocx = (pageWidth: number): Promise<ArrayBuffer> => {
  const document = createEmptyDocument();
  document.package.document.content = [
    {
      type: "paragraph",
      content: [{ type: "run", content: [{ type: "text", text: "Body" }] }],
    },
  ];
  document.package.document.finalSectionProperties = { pageWidth };
  return createDocx(document);
};

describe("the comparison verifier", () => {
  test("reads the final section each resolved view holds", async () => {
    const parsed = await parseComparison(
      await sectionDocx(12_240),
      await sectionDocx(11_906),
      { author: "Section reviewer", timestamp: "2026-12-07T12:00:00.000Z" },
    );
    if (parsed.isErr()) throw parsed.error;
    const planned = planComparison(parsed.value);
    if (planned.isErr()) throw planned.error;
    // A section change reported as staged but never written.
    spyOn(
      getFolioDocxComparisonAccess(parsed.value.reviewer),
      "stageFinalSectionProperties",
    ).mockReturnValue(true);
    const applied = applyComparison(parsed.value, planned.value);
    if (applied.isErr()) throw applied.error;
    expect(applied.value.verification).toEqual({
      status: "unverified",
      failures: [
        {
          invariant: "accept-reproduces-target",
          cause: "section-properties",
          story: { type: "main" },
          detail:
            "the accepted final section differs from the revised document's",
        },
      ],
    });
  });
});
