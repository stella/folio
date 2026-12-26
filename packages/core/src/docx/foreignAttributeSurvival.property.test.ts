/**
 * Foreign attributes survive edits and a save.
 *
 * A document carries attributes in a namespace the canonical table cannot
 * spell on paragraphs, their spacing and shading, runs, and the section.
 * After any sequence of paragraph formatting, typing and joins, a save and a
 * reread hold exactly the foreign attributes the edited model holds, each on
 * the paragraph that holds it there. A join keeps the surviving paragraph's
 * own attributes and retires the other's with its paragraph identity.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  type Document,
  foreignAttributesOf,
  type Paragraph,
} from "@stll/docx-core/model";
import {
  applyDocumentOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  normalizeForOps,
  OP_STORIES,
  SPLIT_HALVES,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W_NAMESPACE =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14_NAMESPACE = "http://schemas.microsoft.com/office/word/2010/wordml";
const MC_NAMESPACE =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";
const FOREIGN_NAMESPACE = "urn:example:foreign";

const paraIdOf = (index: number): string =>
  (index + 1).toString(16).padStart(8, "0");

const paragraphXml = (index: number): string =>
  `<w:p w14:paraId="${paraIdOf(index)}" x:fp="p${index}">` +
  `<w:pPr><w:spacing w:after="${index * 20}" x:fs="s${index}"/>` +
  `<w:shd w:val="clear" w:fill="FFFF00" x:fh="h${index}"/></w:pPr>` +
  `<w:r x:fr="r${index}"><w:t>t${index}</w:t></w:r></w:p>`;

const documentXml = (paragraphs: number): string =>
  `${XML_DECLARATION}<w:document xmlns:w="${W_NAMESPACE}" xmlns:w14="${W14_NAMESPACE}" xmlns:x="${FOREIGN_NAMESPACE}" xmlns:mc="${MC_NAMESPACE}" mc:Ignorable="w14 x"><w:body>` +
  Array.from({ length: paragraphs }, (_, index) => paragraphXml(index)).join(
    "",
  ) +
  `<w:sectPr x:fx="section"><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`;

const read = async (buffer: ArrayBuffer): Promise<Document> =>
  parseDocx(buffer, { preloadFonts: false });

const sourceOf = async (paragraphs: number): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set("word/document.xml", documentXml(paragraphs));
  return (await zip.generate()).buffer;
};

const EDIT_KINDS = ["align", "type", "join"] as const;

const editArbitrary = fc.record({
  kind: fc.constantFrom(...EDIT_KINDS),
  // An index into the paragraphs the document has when the edit applies.
  target: fc.nat(),
  survivor: fc.constantFrom(SPLIT_HALVES.FIRST, SPLIT_HALVES.SECOND),
  alignment: fc.constantFrom("center", "right", "both"),
});

type Edit =
  typeof editArbitrary extends fc.Arbitrary<infer Value> ? Value : never;

const paragraphsOf = (document: Document): Paragraph[] =>
  document.package.document.content.filter(
    (block): block is Paragraph => block.type === "paragraph",
  );

/** The op an edit makes on `document`, or none when it has nothing to join. */
const opFor = (document: Document, edit: Edit): DocumentOp | undefined => {
  const paragraphs = paragraphsOf(document);
  const paragraph = paragraphs[edit.target % paragraphs.length];
  const blockId = paragraph?.paraId ?? "";
  switch (edit.kind) {
    case "align":
      return {
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
        story: OP_STORIES.MAIN,
        blockId,
        patch: { alignment: edit.alignment },
      };
    case "type":
      return {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: { story: OP_STORIES.MAIN, blockId, offset: 0 },
        text: "n",
        runProps: INHERIT_RUN_PROPS,
      };
    case "join": {
      if (paragraphs.length < 2) return undefined;
      const index = edit.target % (paragraphs.length - 1);
      return {
        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
        story: OP_STORIES.MAIN,
        blockId: paragraphs[index]?.paraId ?? "",
        nextBlockId: paragraphs[index + 1]?.paraId ?? "",
        survivor: edit.survivor,
      };
    }
    default:
      edit.kind satisfies never;
      return undefined;
  }
};

/**
 * Each paragraph's foreign values, by paragraph id in document order. Within
 * a paragraph they are sorted: the record fields' order is not the markup's.
 */
const foreignByParagraph = (document: Document) =>
  paragraphsOf(document).map((paragraph) => [
    paragraph.paraId,
    foreignAttributesOf(paragraph)
      .map(({ namespace, name, value }) => `${namespace} ${name}=${value}`)
      .toSorted(),
  ]);

const ownValue = (paragraph: Paragraph): string | undefined =>
  paragraph.preservedAttributes?.find(
    ({ namespace, name }) => namespace === FOREIGN_NAMESPACE && name === "fp",
  )?.value;

type SurvivalCase = { paragraphs: number; edits: Edit[] };

const checkSurvival = async ({
  paragraphs,
  edits,
}: SurvivalCase): Promise<void> => {
  let document = normalizeForOps(await read(await sourceOf(paragraphs)));
  // The read holds all of them: four per paragraph and the section's.
  expect(foreignAttributesOf(document.package.document)).toHaveLength(
    paragraphs * 4 + 1,
  );
  for (const edit of edits) {
    const op = opFor(document, edit);
    if (op === undefined) continue;
    const before = paragraphsOf(document);
    const applied = applyDocumentOp(document, op);
    if (applied.isErr()) throw applied.error;
    document = applied.value.document;
    if (op.type !== DOCUMENT_OP_TYPES.JOIN_BLOCKS) continue;
    // The join rule: the survivor keeps its own attributes; the other
    // paragraph's go with its identity.
    const first = before.find(({ paraId }) => paraId === op.blockId);
    const second = before.find(({ paraId }) => paraId === op.nextBlockId);
    const kept = op.survivor === SPLIT_HALVES.FIRST ? first : second;
    const retired = op.survivor === SPLIT_HALVES.FIRST ? second : first;
    const joined = paragraphsOf(document).find(
      ({ paraId }) => paraId === kept?.paraId,
    );
    expect(joined).toBeDefined();
    expect(ownValue(joined ?? { type: "paragraph", content: [] })).toBe(
      kept === undefined ? undefined : ownValue(kept),
    );
    expect(
      paragraphsOf(document).some(({ paraId }) => paraId === retired?.paraId),
    ).toBe(false);
  }
  const reread = await read(await repackDocx(document));
  expect(foreignByParagraph(reread)).toEqual(foreignByParagraph(document));
  const values = (of: Document) =>
    foreignAttributesOf(of.package.document)
      .map(({ value }) => value)
      .toSorted();
  // The section's own attribute included.
  expect(values(reread)).toEqual(values(document));
  expect(values(reread)).toContain("section");
};

describe("foreign attributes through edits and a save", () => {
  test("a save holds exactly the foreign attributes the edited model holds", async () => {
    await assertProperty(
      fc.property(
        fc.record({
          paragraphs: fc.integer({ min: 1, max: 4 }),
          edits: fc.array(editArbitrary, { maxLength: 5 }),
        }),
        checkSurvival,
      ),
      {
        id: "foreign attributes on paragraphs, their properties, runs and sections survive edits and a save",
        numRuns: 40,
      },
    );
  });

  test("the editor projection carries them to the save", async () => {
    const parsed = await read(await sourceOf(2));
    const projected = fromProseDoc(toProseDoc(parsed), parsed, {
      stylesheetSource: { type: "package" },
    });
    const reread = await read(await repackDocx(projected));
    expect(foreignByParagraph(reread)).toEqual(foreignByParagraph(parsed));
  });
});
