/**
 * A comparison over documents whose section breaks and final section both
 * differ resolves in either direction.
 *
 * Resolving a redline commits the paragraph marks and the final section's
 * revision together, and a paragraph mark can carry a section break away with
 * it. The property draws bodies whose breaks come and go between the two
 * sides while the final section changes too, and holds that the comparison
 * returns a result and that a verified one resolves to each side's sections.
 */

import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { createDocx } from "../docx/rezip";
import type { Document, Paragraph, SectionProperties } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { compareDocx } from "./compare";

const OPTIONS = {
  author: "Section reviewer",
  timestamp: "2026-09-09T12:00:00.000Z",
} as const;

const SECTIONS = [
  { sectionStart: "nextPage", pageWidth: 10_000, pageHeight: 14_000 },
  { sectionStart: "continuous", pageWidth: 11_000, pageHeight: 15_000 },
  { sectionStart: "oddPage", pageWidth: 12_000, pageHeight: 16_000 },
] as const satisfies readonly SectionProperties[];

const WORDS = ["alpha", "beta", "gamma", "delta"] as const;

type DrawnParagraph = { word: number; section: number | null };

const drawnParagraph = fc.record({
  word: fc.nat({ max: WORDS.length - 1 }),
  section: fc.option(fc.nat({ max: SECTIONS.length - 1 }), { nil: null }),
});

const drawnBody = fc.record({
  paragraphs: fc.array(drawnParagraph, { minLength: 1, maxLength: 5 }),
  finalSection: fc.nat({ max: SECTIONS.length - 1 }),
});

type DrawnBody = {
  paragraphs: readonly DrawnParagraph[];
  finalSection: number;
};

const documentOf = ({ paragraphs, finalSection }: DrawnBody): Document => {
  const document = createEmptyDocument();
  const content = paragraphs.map(({ word, section }, index): Paragraph => ({
    type: "paragraph",
    content: [
      {
        type: "run",
        content: [{ type: "text", text: `${WORDS[word]} ${index}` }],
      },
    ],
    ...(section !== null &&
      index < paragraphs.length - 1 && {
        sectionProperties: SECTIONS[section],
      }),
  }));
  return {
    ...document,
    package: {
      ...document.package,
      document: {
        ...document.package.document,
        content,
        finalSectionProperties: SECTIONS[finalSection],
      },
    },
  };
};

const sectionsOf = (reviewer: FolioDocxReviewer) => {
  const body = reviewer.toDocument().package.document;
  return {
    breaks: body.content.flatMap((block) =>
      block.type === "paragraph" && block.sectionProperties !== undefined
        ? [block.sectionProperties.pageWidth]
        : [],
    ),
    final: body.finalSectionProperties?.pageWidth,
  };
};

const resolved = async (
  buffer: ArrayBuffer,
  mode: "accept" | "reject",
): Promise<FolioDocxReviewer> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
  if (mode === "accept") reviewer.acceptAll();
  else reviewer.rejectAll();
  return reviewer;
};

describe("section endpoints beside a changed final section", () => {
  test(
    "the comparison returns a redline that resolves to each side's sections",
    async () => {
      await fc.assert(
        fc.asyncProperty(drawnBody, drawnBody, async (baseBody, targetBody) => {
          const base = await createDocx(documentOf(baseBody));
          const target = await createDocx(documentOf(targetBody));
          const result = await compareDocx(base, target, {
            ...OPTIONS,
            onUnverified: "emit",
          });
          if (result.isErr()) throw result.error;
          if (result.value.verification.status !== "verified") return;
          const [accepted, rejected, expectedTarget, expectedBase] =
            await Promise.all([
              resolved(result.value.buffer, "accept"),
              resolved(result.value.buffer, "reject"),
              FolioDocxReviewer.fromBuffer(target),
              FolioDocxReviewer.fromBuffer(base),
            ]);
          expect(sectionsOf(accepted)).toEqual(sectionsOf(expectedTarget));
          expect(sectionsOf(rejected)).toEqual(sectionsOf(expectedBase));
        }),
        propertyConfig({ numRuns: 24 }),
      );
    },
    propertyTestTimeout(120_000),
  );
});
