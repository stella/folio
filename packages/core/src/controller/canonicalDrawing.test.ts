/**
 * A drawing's image set in a canonical session: one journal entry, whose
 * inverse restores the document exactly, survives a full and a selective save
 * and a reopen, and undo and redo step it.
 */
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState } from "prosemirror-state";

import { DOCUMENT_OP_TYPES } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  type CanonicalCommit,
  type CanonicalCommittedBatch,
  type CanonicalSession,
  createCanonicalSession,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { visitParagraphRuns } from "../docx/paragraphTraversal";
import { parseDocx } from "../docx/parser";
import { schema } from "../prosemirror/schema";
import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import type { BlockContent, Document, Image } from "../types/document";
import { readModel } from "../types/documentModel";
import { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";
import { prepareCanonicalCommands } from "./canonicalStructure";

const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const PICTURE = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  `xmlns:r="${OFFICE}"`,
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  `xmlns:pic="${PICTURE}"`,
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
].join(" ");
const PNG = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
  ),
  (char) => char.charCodeAt(0),
);

const graphic = (id: number) =>
  `<wp:docPr id="${String(id)}" name="Picture ${String(id)}"/><a:graphic><a:graphicData uri="${PICTURE}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${String(id)}" name="dot.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
const inline = `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="476250"/>${graphic(1)}</wp:inline></w:drawing>`;
const anchored = `<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>100</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>200</wp:posOffset></wp:positionV><wp:extent cx="952500" cy="476250"/><wp:wrapSquare wrapText="bothSides"/>${graphic(2)}</wp:anchor></w:drawing>`;

const inHeader = `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="476250"/>${graphic(3)}</wp:inline></w:drawing>`;

/**
 * "Logo " and an inline picture, then an anchored picture before "Tail"; the
 * default header holds a picture alone, at the same place as the body's
 * first.
 */
const pictures = async (): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdImage" Type="${OFFICE}/image" Target="media/dot.png"/><Relationship Id="rIdHeader" Type="${OFFICE}/header" Target="header1.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/header1.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdImage" Type="${OFFICE}/image" Target="media/dot.png"/></Relationships>`,
  );
  zip.set(
    "word/header1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${NAMESPACES}><w:p w14:paraId="20000001"><w:r>${inHeader}</w:r></w:p></w:hdr>`,
  );
  zip.set("word/media/dot.png", PNG);
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body><w:p w14:paraId="10000001"><w:r><w:t xml:space="preserve">Logo </w:t></w:r><w:r>${inline}</w:r></w:p><w:p w14:paraId="10000002"><w:r>${anchored}</w:r><w:r><w:t>Tail</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

const session = async (): Promise<CanonicalSession> =>
  createCanonicalSession(
    await parseDocx(
      (await prepareCanonicalDocxInput(await pictures())).unwrap(),
      { preloadFonts: false, detectVariables: false },
    ),
  ).unwrap();

const stateFor = (current: CanonicalSession) =>
  EditorState.create({ schema, doc: current.projection.doc });
const accept = (state: EditorState, commit: CanonicalCommit) => {
  const next = state.apply(commit.transaction);
  expect(commit.publish().isOk()).toBe(true);
  return next;
};

/** The position of the `index`th picture node. */
const pictureAt = (state: EditorState, index: number): number => {
  const found: number[] = [];
  state.doc.descendants((node, position) => {
    if (node.type.name === "image") found.push(position);
  });
  return itemAt(found, index);
};

const imagesIn = (content: readonly BlockContent[]): Image[] => {
  const found: Image[] = [];
  for (const block of content)
    if (block.type === "paragraph")
      visitParagraphRuns(block, (run) => {
        for (const item of run.content)
          if (item.type === "drawing") found.push(item.image);
      });
  return found;
};
const images = (document: Document): Image[] =>
  imagesIn(document.package.document.content);
const imageOf = (document: Document, index: number): Image =>
  itemAt(images(document), index);
const HEADER = { kind: "header", rId: "rIdHeader" } as const;
const headerImages = (document: Document): Image[] =>
  imagesIn(document.package.headers?.get(HEADER.rId)?.content ?? []);

const reopened = async (
  current: CanonicalSession,
  mode: "full" | "selective",
): Promise<Document> => {
  // A selective save that fell back to a repack would pass by the full path.
  const saved = await serializeCanonicalSave({
    snapshot: current.captureSaveSnapshot(),
    repack: mode === "full" ? "allow" : "refuse",
    options: {
      mode:
        mode === "full"
          ? FOLIO_DOCX_SERIALIZATION_MODE.full
          : FOLIO_DOCX_SERIALIZATION_MODE.preferSelective,
    },
    featureFlags: { selectiveSave: true },
  });
  expect(saved.path).toBe(mode === "full" ? "full-repack" : "selective");
  return parseDocx(saved.buffer, { preloadFonts: false });
};

const CHANGES = [
  {
    kind: "an inline picture",
    index: 0,
    change: (image: Image): Image => ({
      ...image,
      size: { width: 476_250, height: 238_125 },
      alt: "Company logo",
      title: "Logo",
    }),
    saved: (image: Image) => ({
      size: image.size,
      alt: image.alt,
      title: image.title,
    }),
  },
  {
    kind: "an anchored picture",
    index: 1,
    change: (image: Image): Image => ({
      ...image,
      position: {
        horizontal: { relativeTo: "page", alignment: "center" },
        vertical: { relativeTo: "paragraph", posOffset: 91_440 },
      },
    }),
    saved: (image: Image) => ({ position: image.position }),
  },
] as const;

describe("a drawing's image in the canonical session", () => {
  for (const { kind, index, change, saved } of CHANGES) {
    test(`${kind}: one undo step sets and restores it, and both saves keep it`, async () => {
      const current = await session();
      const before = readModel(current.document);
      const batches: CanonicalCommittedBatch[] = [];
      current.onCommitted((batch) => batches.push(batch));
      const image = change(imageOf(before, index));
      let state = stateFor(current);
      state = accept(
        state,
        prepareCanonicalCommands(current, state, [
          { type: "setDrawing", at: pictureAt(state, index), image },
        ]).unwrap(),
      );
      expect(batches).toHaveLength(1);
      const [op] = batches.at(0)?.batches.at(0)?.ops ?? [];
      const [inverse] = batches.at(0)?.inverse ?? [];
      expect(op?.type).toBe(DOCUMENT_OP_TYPES.SET_DRAWING);
      expect(inverse?.type).toBe(DOCUMENT_OP_TYPES.SET_DRAWING);
      expect(imageOf(readModel(current.document), index)).toEqual(image);
      for (const mode of ["full", "selective"] as const)
        expect(saved(imageOf(await reopened(current, mode), index))).toEqual(
          saved(image),
        );
      state = accept(state, current.prepareUndo(state).unwrap());
      expect(current.document).toEqual(before);
      expect(current.canUndo).toBe(false);
      accept(state, current.prepareRedo(state).unwrap());
      expect(imageOf(readModel(current.document), index)).toEqual(image);
    });
  }

  test("sets a header's picture in the header, and leaves the body's at the same place", async () => {
    const current = await session();
    const before = readModel(current.document);
    const [picture] = headerImages(before);
    expect(picture).toBeDefined();
    if (picture === undefined) return;
    const image: Image = { ...picture, alt: "Header logo" };
    const state = EditorState.create({
      schema,
      doc: current.projectStory(HEADER).unwrap().doc,
    });
    const at = pictureAt(state, 0);
    // The body's first picture stands elsewhere, so a main-story read of
    // the header's position finds none there.
    expect(at).not.toBe(pictureAt(stateFor(current), 0));
    accept(
      state,
      prepareCanonicalCommands(
        current,
        state,
        [{ type: "setDrawing", at, image }],
        HEADER,
      ).unwrap(),
    );
    expect(headerImages(readModel(current.document))).toEqual([image]);
    expect(images(readModel(current.document))).toEqual(images(before));
  });

  test(
    "refuses as stale any position that holds no picture, in the document or past it",
    async () => {
      const current = await session();
      const state = stateFor(current);
      const image = imageOf(readModel(current.document), 0);
      const size = state.doc.content.size;
      const held = new Set([pictureAt(state, 0), pictureAt(state, 1)]);
      await assertProperty(
        fc.property(
          fc.oneof(fc.integer({ min: -size, max: 2 * size }), fc.double()),
          (at) => {
            if (held.has(at)) return;
            const refused = prepareCanonicalCommands(current, state, [
              { type: "setDrawing", at, image },
            ]);
            expect(refused.isErr()).toBe(true);
            if (refused.isErr())
              expect(refused.error.ground).toEqual({
                condition: CANONICAL_CONDITION.stale,
              });
          },
        ),
        {
          id: "a setDrawing at a position that holds no picture is refused as stale",
          examples: [
            [pictureAt(state, 0) - 1],
            [size],
            [size + 1],
            [-1],
            [Number.NaN],
          ],
        },
      );
    },
    propertyTestTimeout(10_000),
  );
});
