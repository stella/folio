/**
 * A block put beside a container's last paragraphs, once those are deleted as
 * tracked changes. The deletion takes the break before the
 * paragraph and leaves its mark, so accepting runs the words before it on:
 * a block put among them must not take those words.
 */

import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { RELATIONSHIP_TYPES } from "../docx/relsParser";
import { FolioDocxReviewer } from "./headless";

setDefaultTimeout(propertyTestTimeout(120_000));

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const WORD_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NAMESPACES = `xmlns:w="${W}" xmlns:w14="${W14}" xmlns:r="${R}"`;

/** What a paragraph can be where it stands last, by its properties. */
const PROPERTIES = {
  plain: "",
  heading: '<w:pStyle w:val="Heading1"/>',
  listItem:
    '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720"/>',
  centered: '<w:jc w:val="center"/>',
} as const;
type Kind = keyof typeof PROPERTIES;

const CONTAINERS = ["body", "cell", "footnote", "header"] as const;
type Container = (typeof CONTAINERS)[number];

const ids = (index: number) => `1000000${index}`;
const paragraph = (id: string, text: string, kind: Kind = "plain") =>
  `<w:p w14:paraId="${id}"><w:pPr>${PROPERTIES[kind]}</w:pPr>` +
  `${text === "" ? "" : `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`;

type Shape = { container: Container; kinds: readonly Kind[]; blank: boolean };

/** `kinds` in order, the last one blank where `blank` says so. */
const textsOf = ({ kinds, blank }: Shape): string[] =>
  kinds.map((_, index) =>
    blank && index === kinds.length - 1 ? "" : `Clause ${index}.`,
  );

const documentOf = async (shape: Shape): Promise<ArrayBuffer> => {
  const { container, kinds } = shape;
  const texts = textsOf(shape);
  const blocks = kinds
    .map((kind, index) => paragraph(ids(index), texts[index] ?? "", kind))
    .join("");
  const inside = (name: Container, otherwise: string) =>
    container === name ? blocks : otherwise;
  const opening = `<w:p w14:paraId="20000001"><w:r><w:t>Opening.</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`;
  const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${blocks}</w:tc></w:tr></w:tbl>${paragraph("20000002", "Closing.")}`;
  const parts = {
    document: `<w:document ${NAMESPACES}><w:body>${opening}${container === "cell" ? cell : inside("body", "")}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
    footnotes: `<w:footnotes ${NAMESPACES}><w:footnote w:id="1">${inside("footnote", paragraph("20000003", "Note."))}</w:footnote></w:footnotes>`,
    header1: `<w:hdr ${NAMESPACES}>${inside("header", paragraph("20000004", "Header."))}</w:hdr>`,
    styles: `<w:styles ${NAMESPACES}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>`,
    numbering: `<w:numbering ${NAMESPACES}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  } as const;
  const types = {
    document: "document.main",
    footnotes: "footnotes",
    header1: "header",
    styles: "styles",
    numbering: "numbering",
  } as const satisfies Record<keyof typeof parts, string>;
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${DECLARATION}<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${Object.entries(
      types,
    )
      .map(
        ([name, type]) =>
          `<Override PartName="/word/${name}.xml" ContentType="${WORD_TYPE}.${type}+xml"/>`,
      )
      .join("")}</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${DECLARATION}<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${DECLARATION}<Relationships xmlns="${PACKAGE}/relationships">${[
      ["footnotes", "footnotes"],
      ["header", "header1"],
      ["styles", "styles"],
      ["numbering", "numbering"],
    ]
      .map(
        ([type, target], index) =>
          `<Relationship Id="rId${index + 1}" Type="${R}/${type}" Target="${target}.xml"/>`,
      )
      .join("")}</Relationships>`,
  );
  for (const [name, xml] of Object.entries(parts))
    zip.set(`word/${name}.xml`, `${DECLARATION}${xml}`);
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

const storyOf = (container: Container) => {
  switch (container) {
    case "body":
    case "cell":
      return undefined;
    case "footnote":
      return { type: "footnote", noteId: 1 } as const;
    case "header":
      return { type: "header", relationshipId: "rId2" } as const;
    default:
      return container satisfies never;
  }
};

const snapshotOf = (reviewer: FolioDocxReviewer, container: Container) => {
  const story = storyOf(container);
  return story === undefined
    ? reviewer.snapshot()
    : (reviewer.snapshotStory(story) ?? panic("The story exists."));
};

const readTexts = (reviewer: FolioDocxReviewer, container: Container) =>
  snapshotOf(reviewer, container).blocks.map(({ text }) => text);

/** One call; the reason each operation was refused for, by id. */
const send = (
  reviewer: FolioDocxReviewer,
  container: Container,
  operations: FolioDocumentOperation[],
): Map<string, string> => {
  const story = storyOf(container);
  const batch = {
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode: "tracked-changes",
    operations,
  } as const;
  const options = {
    snapshot: snapshotOf(reviewer, container),
    undefinedReferences: "refuse",
  } as const;
  const { skipped } =
    story === undefined
      ? reviewer.applyDocumentOperations(batch, options)
      : reviewer.applyDocumentOperationsToStory({ ...options, story, batch });
  return new Map(skipped.map(({ id, reason }) => [id, reason]));
};

const INSERTED = ["First new.", "Second new."] as const;

type Case = {
  shape: Shape;
  /** How many of the paragraphs that end the container are deleted. */
  deleted: number;
  /** The paragraph the blocks are put beside, among the deleted ones. */
  anchor: number;
  side: "before" | "after";
  calls: "one each" | "together";
};

const caseArbitrary: fc.Arbitrary<Case> = fc
  .record({
    container: fc.constantFrom(...CONTAINERS),
    kinds: fc.array(
      fc.constantFrom<Kind>(
        ...Object.keys(PROPERTIES).filter((kind): kind is Kind =>
          Object.hasOwn(PROPERTIES, kind),
        ),
      ),
      { minLength: 2, maxLength: 4 },
    ),
    alike: fc.boolean(),
    blank: fc.boolean(),
    deleted: fc.integer({ min: 1, max: 3 }),
    anchor: fc.nat({ max: 2 }),
    side: fc.constantFrom("before", "after"),
    calls: fc.constantFrom("one each", "together"),
  })
  .map(({ container, kinds, alike, blank, deleted, anchor, side, calls }) => {
    const [first] = kinds;
    const count = Math.min(deleted, kinds.length - 1);
    return {
      shape: {
        container,
        kinds: alike && first !== undefined ? kinds.map(() => first) : kinds,
        blank,
      },
      deleted: count,
      anchor: anchor % count,
      side,
      calls,
    };
  });

test("blocks put beside deleted last paragraphs stay paragraphs of their own", async () => {
  await assertProperty(
    fc.asyncProperty(
      caseArbitrary,
      async ({ shape, deleted, anchor, side, calls }) => {
        const { container, kinds } = shape;
        const reviewer = await FolioDocxReviewer.fromBuffer(
          await documentOf(shape),
          { author: "Reviewer" },
        );
        const original = readTexts(reviewer, container);
        const kept = kinds.length - deleted;
        const removed = kinds.slice(kept).map((_, index) => ids(kept + index));
        for (const blockId of removed)
          expect(
            send(reviewer, container, [
              { id: "delete", type: "deleteBlock", blockId },
            ]).size,
          ).toBe(0);
        const deletedOnly = reviewer.fork();
        deletedOnly.acceptAll();
        const without = readTexts(deletedOnly, container);

        const blockId =
          removed[anchor] ?? panic("The anchor is a deleted paragraph.");
        const insertions = INSERTED.map((text): FolioDocumentOperation => ({
          id: text,
          type: side === "before" ? "insertBeforeBlock" : "insertAfterBlock",
          blockId,
          text,
        }));
        const refused = new Map<string, string>();
        const batches =
          calls === "together"
            ? [insertions]
            : insertions.map((insertion) => [insertion]);
        for (const operations of batches)
          for (const [id, reason] of send(reviewer, container, operations))
            refused.set(id, reason);
        // The deletion records the kept paragraph's properties on the last mark
        // where the two differ, and an insertion cannot move that record.
        const last = kinds.length - 1;
        if (kinds[kept - 1] === kinds[last]) expect([...refused]).toEqual([]);
        for (const reason of refused.values())
          expect(reason).toBe("pendingParagraphPropertyChange");

        const rejected = reviewer.fork();
        rejected.rejectAll();
        expect(readTexts(rejected, container)).toEqual(original);

        reviewer.acceptAll();
        // Sent alone, each goes right after its anchor, ahead of the earlier.
        const landed =
          side === "after" && calls === "one each"
            ? INSERTED.toReversed()
            : INSERTED;
        const at = without.indexOf(`Clause ${kept - 1}.`) + 1;
        expect(readTexts(reviewer, container)).toEqual(
          without.toSpliced(
            at,
            0,
            ...landed.filter((text) => !refused.has(text)),
          ),
        );
      },
    ),
    {
      id: "blocks put beside deleted last paragraphs stay paragraphs of their own",
      numRuns: 150,
    },
  );
});
