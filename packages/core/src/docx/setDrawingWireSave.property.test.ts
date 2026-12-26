/**
 * A `setDrawing` that crosses the wire can be saved.
 *
 * The wire validator is the boundary a peer's image meets: whatever it accepts
 * is applied and later written. The property replaces or removes one value at
 * any depth of a fully stated image, so every nested record is reached, and
 * holds the validator to two things: a value of another JSON kind than the
 * model states is refused, and an image it lets through applies and saves,
 * unless it changes what only the reader sets: media fields, or markup in
 * place of what was captured.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { IMAGE_MEDIA_FIELDS } from "@stll/docx-core/model";
import {
  applyDocumentOps,
  DOCUMENT_OP_REFUSAL_REASONS,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  editableDrawings,
  OP_STORIES,
  readerCapturesOf,
  type SetDrawingOp,
  validateDocumentBatch,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document, Image } from "../types/document";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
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
const BLOCK_ID = "10000001";

// The picture carries one value of every kind of markup a picture's reader
// captures; it reads no outline markup.
const anchored = `<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>100</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>200</wp:posOffset></wp:positionV><wp:extent cx="952500" cy="476250"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Picture 1"><a:hlinkClick r:id="rIdLink"/><a:hlinkHover r:id="rIdLink"/><a:extLst><a:ext uri="{00000000-0000-0000-0000-000000000001}"/></a:extLst></wp:docPr><a:graphic><a:graphicData uri="${PICTURE}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="dot.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>`;

const picture = async (): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const relationships =
    (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "";
  zip.set(
    "word/_rels/document.xml.rels",
    relationships.replace(
      "</Relationships>",
      `<Relationship Id="rIdImage" Type="${OFFICE}/image" Target="media/dot.png"/><Relationship Id="rIdLink" Type="${OFFICE}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
    ),
  );
  const types = (await zip.entry("[Content_Types].xml")?.text()) ?? "";
  zip.set(
    "[Content_Types].xml",
    types.replace(
      "</Types>",
      '<Default Extension="png" ContentType="image/png"/></Types>',
    ),
  );
  zip.set("word/media/dot.png", PNG);
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body><w:p w14:paraId="${BLOCK_ID}"><w:r>${anchored}</w:r></w:p><w:sectPr/></w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

/** Every nested record the model states for an image, each with a value. */
const statedInFull = (image: Image): Image => ({
  ...image,
  pictureNames: { name: "dot.png", alt: "A dot", title: "Dot" },
  originalSize: { width: 952_500, height: 476_250 },
  wrap: {
    type: "tight",
    wrapText: "bothSides",
    distT: 0,
    distB: 0,
    distL: 114_300,
    distR: 114_300,
    distanceSlots: {
      drawing: { distT: 0, distB: 0, distL: 114_300, distR: 114_300 },
      wrapChild: { distL: 114_300, distR: 114_300 },
    },
    effectExtentSlots: {
      drawing: { top: 0, bottom: 0, left: 0, right: 0 },
      wrapChild: { top: 0, bottom: 0, left: 0, right: 0 },
    },
    polygon: {
      edited: false,
      start: { x: 0, y: 0 },
      lineTo: [
        { x: 0, y: 21_600 },
        { x: 21_600, y: 21_600 },
        { x: 21_600, y: 0 },
        { x: 0, y: 0 },
      ],
    },
  },
  position: {
    horizontal: { relativeTo: "column", alignment: "left", posOffset: 100 },
    vertical: { relativeTo: "paragraph", alignment: "top", posOffset: 200 },
  },
  transform: { rotation: 0, flipH: false, flipV: false },
  padding: { top: 0, bottom: 0, left: 0, right: 0 },
  crop: { left: 0, top: 0, right: 0, bottom: 0 },
  frameLocks: { noChangeAspect: true, noMove: false },
  opacity: 1,
  anchor: {
    useSimplePosition: false,
    simplePosition: { x: 0, y: 0 },
    relativeHeight: 5,
    locked: false,
    layoutInCell: true,
    allowOverlap: true,
    hidden: false,
  },
  outline: {
    width: 12_700,
    color: { rgb: "000000" },
    dash: "dash",
    cap: "flat",
    join: "round",
    headEnd: { type: "none", width: "med", length: "med" },
    tailEnd: { type: "arrow", width: "sm", length: "lg" },
  },
  effects: { brightness: 0, contrast: 0, saturation: 0 },
  preview: {
    kind: "chart",
    extent: { width: 952_500, height: 476_250 },
    shapes: [
      { x: 0, y: 0, width: 100, height: 100, color: "FF0000" },
      {
        type: "polygon",
        points: [
          { x: 0, y: 0 },
          { x: 100, y: 0 },
          { x: 50, y: 100 },
        ],
        color: "00FF00",
      },
      {
        type: "polyline",
        points: [
          { x: 0, y: 0 },
          { x: 100, y: 100 },
        ],
        color: "0000FF",
        strokeWidth: 2,
      },
    ],
  },
});

const DELETE = Symbol("delete");
const AUTHORED = "x";
const REPLACEMENTS = [DELETE, {}, [], AUTHORED, 1, true, null] as const;
type Replacement = (typeof REPLACEMENTS)[number];

/** The paths whose string is markup as read; written verbatim on save. */
const holdsCapturedMarkup = (path: readonly (string | number)[]): boolean =>
  [["hlinkClickSource", "xml"], ["hlinkHoverXml"]].some(
    (markup) => markup.join("/") === path.join("/"),
  ) ||
  (path.at(0) === "docPrExtensions" && typeof path.at(1) === "number");

const kindOf = (value: unknown): string => {
  if (value === null) return "null";
  if (Array.isArray(value)) return "array";
  return typeof value;
};

/** The path to every value under `value`, records and lists included. */
const pathsIn = (
  value: unknown,
  prefix: readonly (string | number)[] = [],
): (readonly (string | number)[])[] => {
  const children: [string | number, unknown][] = [];
  if (Array.isArray(value)) children.push(...value.entries());
  else if (typeof value === "object" && value !== null)
    children.push(...Object.entries(value));
  const paths: (readonly (string | number)[])[] = [];
  for (const [key, item] of children) {
    const path = prefix.concat(key);
    paths.push(path, ...pathsIn(item, path));
  }
  return paths;
};

/** `image` as JSON with the value at `path` replaced or removed. */
const malformed = (
  image: Image,
  path: readonly (string | number)[],
  replacement: Replacement,
): { json: unknown; original: unknown } => {
  const json: unknown = JSON.parse(JSON.stringify(image));
  let parent: unknown = json;
  for (const key of path.slice(0, -1))
    parent = Reflect.get(Object(parent), key);
  const last = path.at(-1) ?? "";
  const original: unknown = Reflect.get(Object(parent), last);
  if (replacement === DELETE) {
    if (Array.isArray(parent) && typeof last === "number")
      parent.splice(last, 1);
    else Reflect.deleteProperty(Object(parent), last);
  } else Reflect.set(Object(parent), last, replacement);
  return { json, original };
};

const batchOf = (op: unknown) =>
  validateDocumentBatch(
    JSON.parse(
      JSON.stringify({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: "set-drawing",
        actor: "peer",
        baseRev: 0,
        ops: [op],
      }),
    ),
  );

describe("a setDrawing from the wire", () => {
  test("whatever the wire accepts applies and saves; a value of another kind is refused", async () => {
    const document = await picture();
    const paragraph = document.package.document.content.at(0);
    if (paragraph?.type !== "paragraph")
      throw new Error("the fixture lost its paragraph");
    const [drawing] = editableDrawings(paragraph.content);
    if (drawing === undefined) throw new Error("the fixture lost its drawing");
    const full = statedInFull(drawing.image);
    const opWith = (image: unknown) => ({
      type: DOCUMENT_OP_TYPES.SET_DRAWING,
      at: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: drawing.offset },
      expected: drawing.image,
      image,
    });
    // `expected` matches the document, so an image the wire accepts applies.
    const saves = async (op: SetDrawingOp) => {
      const applied = applyDocumentOps(document, [op]);
      if (applied.isErr())
        throw new Error(`apply refused: ${applied.error.message}`);
      const saved = await repackDocx(applied.value.document, {
        updateModifiedDate: false,
      });
      await parseDocx(saved, { preloadFonts: false });
    };

    // The fully stated image itself crosses and saves.
    const accepted = batchOf(opWith(full));
    expect(accepted.isOk()).toBe(true);
    if (accepted.isOk()) {
      const [op] = accepted.value.ops;
      if (op?.type === DOCUMENT_OP_TYPES.SET_DRAWING) await saves(op);
    }

    const paths = pathsIn(full);
    await assertProperty(
      fc.property(
        fc.constantFrom(...paths),
        fc.constantFrom(...REPLACEMENTS),
        async (path, replacement) => {
          const { json, original } = malformed(full, path, replacement);
          const decoded = batchOf(opWith(json));
          if (
            replacement === null ||
            (replacement !== DELETE && kindOf(replacement) !== kindOf(original))
          )
            expect(decoded.isErr()).toBe(true);
          if (decoded.isErr()) return;
          const [op] = decoded.value.ops;
          expect(op?.type).toBe(DOCUMENT_OP_TYPES.SET_DRAWING);
          if (op?.type !== DOCUMENT_OP_TYPES.SET_DRAWING) return;
          // A media or identity field is the drawing's, not the command's, and
          // captured markup is the reader's: apply refuses any change to the
          // one and new markup in place of the other.
          if (
            IMAGE_MEDIA_FIELDS.some((field) => field === path.at(0)) ||
            (replacement === AUTHORED && holdsCapturedMarkup(path))
          ) {
            const refused = applyDocumentOps(document, [op]);
            expect(refused.isErr() && refused.error.reason).toBe(
              DOCUMENT_OP_REFUSAL_REASONS.INVALID_OPERATION,
            );
            return;
          }
          await saves(op);
        },
      ),
      {
        id: "a setDrawing the wire accepts applies and saves, and one of another kind is refused",
        numRuns: 300,
        examples: [
          [["position"], {}],
          [["wrap", "polygon"], {}],
          [["hlinkClickSource", "xml"], AUTHORED],
          [["docPrExtensions", 0], AUTHORED],
          [["hlinkHoverXml"], DELETE],
        ],
      },
    );
  });

  test("captured markup a command dropped is restored in its own part, not from another", async () => {
    const document = await picture();
    const paragraph = document.package.document.content.at(0);
    if (paragraph?.type !== "paragraph")
      throw new Error("the fixture lost its paragraph");
    const [drawing] = editableDrawings(paragraph.content);
    if (drawing === undefined) throw new Error("the fixture lost its drawing");
    const { hlinkClickSource, hlinkHoverXml, docPrExtensions, ...kept } =
      drawing.image;
    expect([hlinkClickSource, hlinkHoverXml, docPrExtensions]).not.toContain(
      undefined,
    );
    const setTo = (image: Image) => {
      const decoded = batchOf({
        type: DOCUMENT_OP_TYPES.SET_DRAWING,
        at: {
          story: OP_STORIES.MAIN,
          blockId: BLOCK_ID,
          offset: drawing.offset,
        },
        expected: drawing.image,
        image,
      });
      if (decoded.isErr()) throw new Error(decoded.error.message);
      return applyDocumentOps(document, decoded.value.ops);
    };

    // The reader reads no outline markup for a picture: none may be set.
    const outlined = setTo({
      ...drawing.image,
      outline: { width: 12_700, rawXml: '<a:ln w="12700"/>' },
    });
    expect(outlined.isErr() && outlined.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.INVALID_OPERATION,
    );

    const applied = setTo(kept);
    if (applied.isErr()) throw new Error(applied.error.message);

    const undone = applyDocumentOps(
      applied.value.document,
      applied.value.inverse,
    );
    if (undone.isErr()) throw new Error(undone.error.message);
    expect(editableDrawings(paragraphOf(undone.value.document))).toEqual([
      drawing,
    ]);

    // The same markup, captured as a header's instead of the body's.
    const elsewhere: Document = {
      ...applied.value.document,
      package: {
        ...applied.value.document.package,
        readerCaptures: readerCapturesOf({
          document: { content: [] },
          headers: new Map([
            [
              "rIdOther",
              {
                type: "header",
                hdrFtrType: "default",
                content: document.package.document.content,
              },
            ],
          ]),
          footers: undefined,
          footnotes: undefined,
          endnotes: undefined,
        }),
      },
    };
    const refused = applyDocumentOps(elsewhere, applied.value.inverse);
    expect(refused.isErr() && refused.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.INVALID_OPERATION,
    );
  });

  test("a document converted without a base restores the markup its pictures held", async () => {
    const proseDoc = toProseDoc(await picture());
    // Without a base there is no paragraph-property source to bind to.
    const sourceless = proseDoc.type.create(
      { ...proseDoc.attrs, _docxParagraphSourceContract: null },
      proseDoc.content,
    );
    const converted = fromProseDoc(sourceless, undefined, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = converted.package.document.content.at(0);
    if (paragraph?.type !== "paragraph")
      throw new Error("the conversion lost its paragraph");
    const [drawing] = editableDrawings(paragraph.content);
    if (drawing?.image.docPrExtensions === undefined)
      throw new Error("the conversion lost its picture's markup");
    const { docPrExtensions: _dropped, ...kept } = drawing.image;
    const applied = applyDocumentOps(converted, [
      {
        type: DOCUMENT_OP_TYPES.SET_DRAWING,
        at: {
          story: OP_STORIES.MAIN,
          blockId: paragraph.paraId ?? BLOCK_ID,
          offset: drawing.offset,
        },
        expected: drawing.image,
        image: kept,
      },
    ]);
    if (applied.isErr()) throw new Error(applied.error.message);
    const undone = applyDocumentOps(
      applied.value.document,
      applied.value.inverse,
    );
    if (undone.isErr()) throw new Error(undone.error.message);
    expect(editableDrawings(paragraphOf(undone.value.document))).toEqual([
      drawing,
    ]);
  });
});

const paragraphOf = (document: Document) => {
  const paragraph = document.package.document.content.at(0);
  if (paragraph?.type !== "paragraph")
    throw new Error("the fixture lost its paragraph");
  return paragraph.content;
};
