/**
 * A paragraph ends its section wherever a block container puts it: the model's
 * sections, which page headers and footers are read from, count the breaks the
 * layout paginates by.
 */

import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { DocumentBody } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { parseDocumentBody } from "./documentParser";

const NAMESPACE =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const TWIPS_PER_PIXEL = 15;
const FIRST_PAGE_WIDTH_PX = 600;

type BlockShape =
  | { kind: "paragraph"; endsSection: boolean }
  | { kind: "contentControl" | "customXml"; blocks: BlockShape[] };

const { blocks: blocksArbitrary } = fc.letrec<{
  block: BlockShape;
  blocks: BlockShape[];
}>((tie) => ({
  block: fc.oneof(
    { depthSize: "small", withCrossShrink: true },
    fc.record({
      kind: fc.constant("paragraph" as const),
      endsSection: fc.boolean(),
    }),
    fc.record({
      kind: fc.constantFrom("contentControl" as const, "customXml" as const),
      blocks: tie("blocks"),
    }),
  ),
  blocks: fc.array(tie("block"), { minLength: 1, maxLength: 4 }),
}));

/** Body XML whose sections each state their own page width, in reading order. */
const bodyXml = (blocks: readonly BlockShape[], bodySectionLeads: boolean) => {
  const widths: number[] = [];
  let paragraphs = 0;
  const section = (): string => {
    const width = FIRST_PAGE_WIDTH_PX + widths.length;
    widths.push(width);
    return `<w:sectPr><w:pgSz w:w="${width * TWIPS_PER_PIXEL}" w:h="15840"/></w:sectPr>`;
  };
  const blockXml = (block: BlockShape): string => {
    switch (block.kind) {
      case "paragraph":
        paragraphs += 1;
        return (
          `<w:p>${block.endsSection ? `<w:pPr>${section()}</w:pPr>` : ""}` +
          `<w:r><w:t>Text ${paragraphs}</w:t></w:r></w:p>`
        );
      case "contentControl":
        return `<w:sdt><w:sdtContent>${block.blocks.map(blockXml).join("")}</w:sdtContent></w:sdt>`;
      case "customXml":
        return `<w:customXml w:element="part">${block.blocks.map(blockXml).join("")}</w:customXml>`;
      default:
        return block satisfies never;
    }
  };
  const leading = bodySectionLeads ? section() : "";
  const content = blocks.map(blockXml).join("");
  const trailing = bodySectionLeads ? "" : section();
  return {
    xml: `<w:document xmlns:w="${NAMESPACE}"><w:body>${leading}${content}${trailing}</w:body></w:document>`,
    widths,
  };
};

const widthsOf = (body: DocumentBody): (number | undefined)[] =>
  (body.sections ?? []).map(({ properties }) =>
    properties.pageWidth === undefined
      ? undefined
      : properties.pageWidth / TWIPS_PER_PIXEL,
  );

const endsWithSection = (blocks: readonly BlockShape[]): boolean => {
  const last = blocks.at(-1);
  return last?.kind === "paragraph"
    ? last.endsSection
    : last !== undefined && endsWithSection(last.blocks);
};

test(
  "a section ends at its paragraph inside any block container",
  async () => {
    await assertProperty(
      fc.property(blocksArbitrary, fc.boolean(), (blocks, bodySectionLeads) => {
        const { xml, widths } = bodyXml(blocks, bodySectionLeads);
        const body = parseDocumentBody(xml);

        // Every stated section in reading order; the body's own one covers
        // what follows the last break, and is absent when nothing does.
        const stated = endsWithSection(blocks) ? widths.slice(0, -1) : widths;
        expect(widthsOf(body)).toEqual(stated);

        // The sections still partition the body's blocks.
        const parts = (body.sections ?? []).flatMap(({ content }) => content);
        expect(parts).toHaveLength(body.content.length);
        for (const [index, block] of body.content.entries()) {
          expect(parts[index]).toBe(block);
        }

        // Layout ends a section at the same paragraphs.
        const document = createEmptyDocument();
        document.package.document = body;
        const breakWidths = toFlowBlocks(toProseDoc(document)).flatMap(
          (block) => (block.kind === "sectionBreak" ? [block.pageSize?.w] : []),
        );
        expect(breakWidths).toEqual(widths.slice(0, -1));
      }),
      { id: "sections end inside block containers", numRuns: 200 },
    );
  },
  propertyTestTimeout(30_000),
);
