/**
 * A paragraph ends its section wherever a block container puts it: the model's
 * sections, which page headers and footers are read from, count the breaks the
 * layout paginates by, and the document stays open to edits.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { defaultSectionProperties } from "@stll/docx-core/model";
import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  resolvedDocumentView,
  REVISION_DECISIONS,
  storyParagraphs,
  validateOpsDocument,
} from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { buildRawPackage } from "../__tests__/documentShapes";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document, DocumentBody, Paragraph } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { repackWithCanonicalStoryRemovals } from "./canonicalStoryRepack";
import { parseDocumentBody } from "./documentParser";
import { parseDocx } from "./parser";
import { repackDocx } from "./rezip";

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

const HEADER_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const NEW_PARAGRAPH_ID = "50000001";

type DocumentShape = {
  bytes: Uint8Array;
  /** Every paragraph, with the header of the section it ends, in reading order. */
  paragraphs: { paraId: string; header: string | undefined }[];
};

/** A package whose sections each name a header part of their own. */
const packageOf = async (
  blocks: readonly BlockShape[],
): Promise<DocumentShape> => {
  const paragraphs: DocumentShape["paragraphs"] = [];
  const headers: string[] = [];
  const section = (): string => {
    const header = `rIdHeader${headers.length + 1}`;
    headers.push(header);
    return `<w:sectPr><w:headerReference w:type="default" r:id="${header}"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>`;
  };
  let controls = 0;
  const blockXml = (block: BlockShape): string => {
    switch (block.kind) {
      case "paragraph": {
        const paraId = (0x10000001 + paragraphs.length).toString(16);
        const properties = block.endsSection
          ? `<w:pPr>${section()}</w:pPr>`
          : "";
        paragraphs.push({
          paraId,
          header: block.endsSection ? headers.at(-1) : undefined,
        });
        return `<w:p xmlns:w14="${W14}" w14:paraId="${paraId}" w14:textId="77777777">${properties}<w:r><w:t>Text</w:t></w:r></w:p>`;
      }
      case "contentControl":
        controls += 1;
        return `<w:sdt><w:sdtPr><w:id w:val="${controls}"/></w:sdtPr><w:sdtContent>${block.blocks.map(blockXml).join("")}</w:sdtContent></w:sdt>`;
      case "customXml":
        return `<w:customXml w:element="part">${block.blocks.map(blockXml).join("")}</w:customXml>`;
      default:
        return block satisfies never;
    }
  };
  // A story ends with a paragraph outside every container.
  const body =
    [...blocks, { kind: "paragraph", endsSection: false } as const]
      .map(blockXml)
      .join("") + section();
  return {
    paragraphs,
    bytes: await buildRawPackage({
      body,
      styles: null,
      parts: headers.map((relationshipId, index) => ({
        path: `word/header${index + 1}.xml`,
        contentType: HEADER_CONTENT_TYPE,
        relationshipType: "header",
        relationshipId,
        body: `<w:hdr xmlns:w="${NAMESPACE}" xmlns:w14="${W14}"><w:p w14:paraId="${(0x40000001 + index).toString(16)}" w14:textId="77777777"><w:r><w:t>${relationshipId}</w:t></w:r></w:p></w:hdr>`,
      })),
    }),
  };
};

const parse = (bytes: Uint8Array | ArrayBuffer) =>
  parseDocx(new Uint8Array(bytes).slice().buffer, { preloadFonts: false });

/** The text of the header each section shows, by its reference and by its own view. */
const sectionHeaders = ({ package: pkg }: Document): string[] =>
  (pkg.document.sections ?? []).map((section) => {
    const rId = section.properties.headerReferences?.at(0)?.rId ?? "none";
    const part = pkg.headers?.get(rId);
    if (section.headers !== undefined)
      expect(section.headers.get("default")).toEqual(part);
    const run = storyParagraphs({ content: part?.content ?? [] })
      .at(0)
      ?.paragraph.content.at(0);
    const text = run?.type === "run" ? run.content.at(0) : undefined;
    return text?.type === "text" ? text.text : "none";
  });

const headersOf = (
  paragraphs: DocumentShape["paragraphs"],
  final: string,
): string[] => [
  ...paragraphs.flatMap(({ header }) => (header === undefined ? [] : [header])),
  final,
];

test(
  "a document with sections in block containers takes edits, undoes them and saves",
  async () => {
    await assertProperty(
      fc.property(blocksArbitrary, fc.nat(), async (blocks, pick) => {
        const { bytes, paragraphs } = await packageOf(blocks);
        const document = await parse(bytes);
        const final =
          document.package.document.finalSectionProperties?.headerReferences?.at(
            0,
          )?.rId ?? "none";
        const stated = headersOf(paragraphs, final);
        expect(sectionHeaders(document)).toEqual(stated);
        expect(validateOpsDocument(document).isOk()).toBe(true);
        // The editing session opens the document too.
        const reviewer = await FolioDocxReviewer.fromBuffer(
          bytes.slice().buffer,
        );
        expect(reviewer.getContent()).toHaveLength(paragraphs.length);

        /** Apply the ops, hold the sections to `expected`, and take them back. */
        const edit = async (
          ops: readonly DocumentOp[],
          expected: readonly string[],
        ) => {
          const applied = applyDocumentOps(document, ops).unwrap();
          const { document: edited } = applied;
          expect(sectionHeaders(edited)).toEqual([...expected]);
          // Checked afresh: an operation's result is trusted without a check.
          expect(validateOpsDocument({ ...edited }).isOk()).toBe(true);
          const undone = applyDocumentOps(edited, applied.inverse).unwrap();
          expect(undone.document.package).toEqual(document.package);
          const saved = await repackWithCanonicalStoryRemovals({
            document: edited,
            repack: () => repackDocx(edited),
          });
          const reopened = await parse(saved);
          expect(sectionHeaders(reopened)).toEqual([...expected]);
        };

        for (const { paraId } of paragraphs)
          await edit(
            [
              {
                type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                at: { story: "main", blockId: paraId, offset: 2 },
                text: "new",
                runProps: INHERIT_RUN_PROPS,
              },
            ],
            stated,
          );

        const locations = storyParagraphs(document.package.document);
        const target = locations.at(pick % locations.length);
        const chosen = paragraphs.at(pick % locations.length);
        if (target === undefined || chosen === undefined)
          return panic("A document holds a paragraph.");

        // A new paragraph ending a section, before the chosen one.
        const added: Paragraph = {
          type: "paragraph",
          paraId: NEW_PARAGRAPH_ID,
          content: [],
          sectionProperties: {
            headerReferences: [{ type: "default", rId: final }],
          },
        };
        await edit(
          [
            {
              type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
              story: "main",
              at: { type: "before", blockId: chosen.paraId },
              blocks: [added],
            },
          ],
          headersOf(
            paragraphs.toSpliced(pick % locations.length, 0, {
              paraId: NEW_PARAGRAPH_ID,
              header: final,
            }),
            final,
          ),
        );

        // Each break taken off, and with its paragraph where another follows it.
        for (const [index, { paraId, header }] of paragraphs.entries()) {
          if (header === undefined) continue;
          const without = headersOf(paragraphs.toSpliced(index, 1), final);
          await edit(
            [
              {
                type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
                endpoint: { type: "paragraph", blockId: paraId },
                properties: { type: "omitted" },
              },
            ],
            without,
          );
          const { list, index: at } = locations[index] ?? target;
          const next = locations.at(index + 1);
          if (
            next === undefined ||
            next.index !== at + 1 ||
            next.list.length !== list.length
          )
            continue;
          await edit(
            [
              {
                type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
                story: "main",
                blockIds: [paraId],
              },
            ],
            without,
          );
        }
      }),
      { id: "documents with sections in containers take edits", numRuns: 40 },
    );
  },
  propertyTestTimeout(60_000),
);

test("a body that ends at a break in a container, without a section of its own, takes edits", async () => {
  const breakId = "10000002";
  const paragraph = (paraId: string, properties: string, runs: string) =>
    `<w:p xmlns:w14="${W14}" w14:paraId="${paraId}" w14:textId="77777777">${properties}${runs}</w:p>`;
  const bytes = await buildRawPackage({
    body:
      paragraph("10000001", "", "<w:r><w:t>First</w:t></w:r>") +
      '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent>' +
      paragraph(
        breakId,
        '<w:pPr><w:sectPr><w:pgSz w:w="9000" w:h="15840"/></w:sectPr></w:pPr>',
        '<w:ins w:id="5" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>new</w:t></w:r></w:ins>',
      ) +
      "</w:sdtContent></w:sdt>",
    styles: null,
  });
  const document = await parse(bytes);
  expect(document.package.document.finalSectionProperties).toBeUndefined();
  expect(widthsOf(document.package.document)).toEqual([600]);

  const applied = applyDocumentOps(document, [
    {
      type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
      endpoint: { type: "paragraph", blockId: breakId },
      properties: { type: "omitted" },
    },
  ]).unwrap();
  // What is left is the section of a body that states none, as it reopens.
  expect(
    applied.document.package.document.sections?.map(
      ({ properties }) => properties,
    ),
  ).toEqual([defaultSectionProperties()]);
  const undone = applyDocumentOps(applied.document, applied.inverse).unwrap();
  expect(undone.document.package).toEqual(document.package);

  const resolved = resolvedDocumentView(document, REVISION_DECISIONS.ACCEPT);
  expect(resolved.unresolved).toEqual([]);
  expect(widthsOf(resolved.document.package.document)).toEqual([600]);
});
