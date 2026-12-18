/**
 * A picture or an embedded object moved or copied within its document keeps
 * its markup, the relationships it names and the parts they reach, through a
 * save and a reopen. Two drawings the document shows at once share no
 * identity, and undo restores the document exactly.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import type { Node as ProseNode } from "prosemirror-model";
import { EditorState } from "prosemirror-state";

import { OP_STORIES, type OpStory } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { assertExactModel } from "../../../../test/exactModel";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { getTrackedChangesFromDoc } from "../ai-edits/read";
import {
  type CanonicalSession,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { visitParagraphRuns } from "../docx/paragraphTraversal";
import { parseDocx } from "../docx/parser";
import { parseRelationships } from "../docx/relsParser";
import type { Document, DrawingContent } from "../types/document";
import { readModel } from "../types/documentModel";
import { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";
import { prepareCanonicalPaste } from "./canonicalClipboard";
import {
  readClipboardPackageParts,
  sliceKeptMarkup,
} from "./canonicalClipboardParts";

setDefaultTimeout(propertyTestTimeout(60_000));

const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const PICTURE = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const ROOT_NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  `xmlns:r="${OFFICE}"`,
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  `xmlns:pic="${PICTURE}"`,
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
  'xmlns:o="urn:schemas-microsoft-com:office:office"',
].join(" ");
const PNG = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
  ),
  (char) => char.charCodeAt(0),
);
const OBJECT_BYTES = Uint8Array.from([1, 2, 3, 4, 5]);
/** Other bytes for another picture and another object. */
const OTHER_PNG = Uint8Array.from([...PNG, 0]);
const OTHER_OBJECT_BYTES = Uint8Array.from([6, 7, 8]);

type DrawingMarkup = {
  id: number;
  effects: boolean;
  crop: boolean;
  preset: string;
  link: boolean;
  extensions: boolean;
  anchored: boolean;
};

const PLAIN_DRAWING: DrawingMarkup = {
  id: 1,
  effects: false,
  crop: false,
  preset: "rect",
  link: false,
  extensions: false,
  anchored: false,
};

const drawingXml = ({
  id,
  effects,
  crop,
  preset,
  link,
  extensions,
  anchored,
}: DrawingMarkup): string => {
  const links = link
    ? '<a:hlinkClick r:id="rIdLink" tooltip="Tip" tgtFrame="_blank"/><a:hlinkHover r:id="rIdHover"/>'
    : "";
  const list = extensions
    ? '<a:extLst><a:ext uri="{11111111-2222-3333-4444-555555555555}"><x:kept xmlns:x="urn:example:extension" val="7"/></a:ext></a:extLst>'
    : "";
  const graphic = `<a:graphic><a:graphicData uri="${PICTURE}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="dot.png"/><pic:cNvPicPr><a:picLocks noChangeAspect="1" noCrop="1"/></pic:cNvPicPr></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage" cstate="print">${list}</a:blip>${crop ? '<a:srcRect l="10000" b="2500"/>' : ""}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${effects ? '<a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>' : ""}</pic:spPr></pic:pic></a:graphicData></a:graphic>`;
  const named = `<wp:docPr id="${id}" name="Picture ${id}" descr="A dot">${links}${list}</wp:docPr><wp:cNvGraphicFramePr/>${graphic}`;
  return anchored
    ? `<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>100</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>200</wp:posOffset></wp:positionV><wp:extent cx="952500" cy="476250"/><wp:wrapSquare wrapText="bothSides"/>${named}</wp:anchor></w:drawing>`
    : `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="476250"/>${named}</wp:inline></w:drawing>`;
};

const shapeXml = (shape: string, spid: string | undefined): string =>
  `<v:shape id="${shape}"${spid === undefined ? "" : ` o:spid="${spid}"`} type="#_x0000_t75" style="width:72pt;height:36pt" o:allowincell="f"><v:imagedata r:id="rIdImage" o:title="dot" cropleft="6554f"/></v:shape>`;

type PictureCase =
  | { kind: "drawing"; markup: DrawingMarkup }
  | { kind: "alternate"; markup: DrawingMarkup; shape: string }
  | { kind: "vml"; shape: string; spid: string | undefined }
  | { kind: "object"; shape: string; objectId: string };

const pictureXml = (picture: PictureCase): string => {
  switch (picture.kind) {
    case "drawing":
      return drawingXml(picture.markup);
    case "alternate":
      return `<mc:AlternateContent><mc:Choice Requires="wps">${drawingXml(picture.markup)}</mc:Choice><mc:Fallback><w:pict>${shapeXml(picture.shape, undefined)}</w:pict></mc:Fallback></mc:AlternateContent>`;
    case "vml":
      return `<w:pict>${shapeXml(picture.shape, picture.spid)}</w:pict>`;
    case "object":
      return `<w:object w:dxaOrig="1440" w:dyaOrig="720">${shapeXml(picture.shape, undefined)}<o:OLEObject Type="Embed" ProgID="Package" ShapeID="${picture.shape}" DrawAspect="Content" ObjectID="${picture.objectId}" r:id="rIdObject"/></w:object>`;
    default:
      return picture satisfies never;
  }
};

type PackageOptions = {
  picture: PictureCase;
  /** Leave out the relationship a drawing's link names. */
  dangling?: boolean;
  /** Another picture with its object, under the same relationship ids. */
  bytes?: { image: Uint8Array; object: Uint8Array };
  /** A header whose own relationship `rIdImage` names another picture. */
  header?: boolean;
};

/** "Alpha", the picture and "omega" in one paragraph, then "Tail". */
const packageWith = async ({
  picture,
  dangling = false,
  bytes = { image: PNG, object: OBJECT_BYTES },
  header = false,
}: PackageOptions): Promise<Document> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${header ? '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' : ""}</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdImage" Type="${OFFICE}/image" Target="media/dot.png"/><Relationship Id="rIdObject" Type="${OFFICE}/oleObject" Target="embeddings/object.bin"/>${dangling ? "" : `<Relationship Id="rIdLink" Type="${OFFICE}/hyperlink" Target="https://example.test/click" TargetMode="External"/>`}<Relationship Id="rIdHover" Type="${OFFICE}/hyperlink" Target="https://example.test/hover" TargetMode="External"/>${header ? `<Relationship Id="rIdHeader" Type="${OFFICE}/header" Target="header1.xml"/>` : ""}</Relationships>`,
  );
  zip.set("word/media/dot.png", bytes.image);
  zip.set("word/embeddings/object.bin", bytes.object);
  if (header) {
    zip.set(
      "word/header1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${ROOT_NAMESPACES}><w:p w14:paraId="20000001"><w:r><w:t>Head</w:t></w:r><w:r>${drawingXml({ ...PLAIN_DRAWING, id: 40 })}</w:r></w:p></w:hdr>`,
    );
    zip.set(
      "word/_rels/header1.xml.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdImage" Type="${OFFICE}/image" Target="media/other.png"/></Relationships>`,
    );
    zip.set("word/media/other.png", OTHER_PNG);
  }
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ROOT_NAMESPACES}><w:body><w:p w14:paraId="10000001"><w:r><w:t>Alpha</w:t></w:r><w:r>${pictureXml(picture)}</w:r><w:r><w:t>omega</w:t></w:r></w:p><w:p w14:paraId="10000002"><w:r><w:t>Tail</w:t></w:r></w:p>${header ? '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>' : ""}</w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

const drawingsOf = (document: Document): DrawingContent[] => {
  const drawings: DrawingContent[] = [];
  for (const block of document.package.document.content)
    if (block.type === "paragraph")
      visitParagraphRuns(block, (run) => {
        for (const item of run.content)
          if (item.type === "drawing") drawings.push(item);
      });
  return drawings;
};

const picturePosition = (doc: ProseNode): number => {
  let found = -1;
  doc.descendants((node, position) => {
    if (node.type.name === "image") found = position;
  });
  if (found < 0) throw new TypeError("The document holds no picture.");
  return found;
};

const save = async (session: CanonicalSession, mode: "full" | "selective") =>
  (
    await serializeCanonicalSave({
      snapshot: session.captureSaveSnapshot(),
      options: {
        mode:
          mode === "full"
            ? FOLIO_DOCX_SERIALIZATION_MODE.full
            : FOLIO_DOCX_SERIALIZATION_MODE.preferSelective,
      },
      featureFlags: { selectiveSave: true },
    })
  ).buffer;

const IDENTITY =
  /(?<=<(?:wp:docPr|pic:cNvPr|v:shape|o:OLEObject)\s(?:[^>]*?\s)?(?:id|o:spid|ShapeID|ObjectID)=")[^"]*(?=")/gu;
/** Markup with each drawing identity left out, every other byte kept. */
const withoutIdentities = (xml: string | undefined): string | undefined => {
  let previous = xml;
  let current = xml?.replaceAll(IDENTITY, "");
  while (current !== previous) {
    previous = current;
    current = current?.replaceAll(IDENTITY, "");
  }
  return current;
};
const valuesOf = (xml: string, pattern: RegExp): string[] =>
  [...xml.matchAll(pattern)].map(([, value]) => value ?? "");
const IDENTITY_SPACES = [
  /<wp:docPr id="([^"]*)"/gu,
  /<v:shape id="([^"]*)"/gu,
  /\so:spid="([^"]*)"/gu,
  /\sObjectID="([^"]*)"/gu,
] as const;

const markup = fc.record({
  id: fc.integer({ min: 1, max: 9 }),
  effects: fc.boolean(),
  crop: fc.boolean(),
  preset: fc.constantFrom("rect", "ellipse", "roundRect"),
  link: fc.boolean(),
  extensions: fc.boolean(),
  anchored: fc.boolean(),
});
const shapeName = fc.constantFrom("_x0000_i1025", "_x0000_s1026", "ole_rId2");
const picture: fc.Arbitrary<PictureCase> = fc.oneof(
  fc.record({ kind: fc.constant("drawing" as const), markup }),
  fc.record({
    kind: fc.constant("alternate" as const),
    markup,
    shape: shapeName,
  }),
  fc.record({
    kind: fc.constant("vml" as const),
    shape: fc.constantFrom("Picture 1", "_x0000_s1026"),
    spid: fc.constantFrom(undefined, "_x0000_s1030"),
  }),
  fc.record({
    kind: fc.constant("object" as const),
    shape: shapeName,
    objectId: fc.constantFrom("_1700000002", "_1468075725"),
  }),
);

type Gesture = "move" | "copy";
type PlaceOptions = {
  source: Document;
  gesture: Gesture;
  mode: "editing" | "suggesting";
};

/** Move or copy the picture of `source` to the middle of "Tail". */
const place = ({ source, gesture, mode }: PlaceOptions) => {
  const session = createCanonicalSession(source).unwrap();
  session.setMode(
    mode === "editing"
      ? { type: "editing" }
      : { type: "suggesting", author: "Reviewer" },
  );
  const { doc } = session.projection;
  const state = EditorState.create({ doc });
  const from = picturePosition(doc);
  const target = doc.child(0).nodeSize + 3;
  const before = session.document;
  const commit = prepareCanonicalPaste({
    session,
    state,
    slice: doc.slice(from, from + 1),
    ...(gesture === "move"
      ? { moveTarget: target, moveSource: { from, to: from + 1 } }
      : { pasteTarget: target, sourceDocument: readModel(before) }),
  }).unwrap();
  const next = publishCanonicalProjection({
    session,
    state,
    commit,
  }).unwrap().state;
  return { session, state: next, before, commit };
};

test("a picture placed within its document keeps its markup, relationships and parts", async () => {
  await assertProperty(
    fc.asyncProperty(
      picture,
      fc.constantFrom("move" as const, "copy" as const),
      fc.constantFrom("editing" as const, "suggesting" as const),
      fc.constantFrom("full" as const, "selective" as const),
      async (generated, gesture, mode, saveMode) => {
        const source = await packageWith({ picture: generated });
        const original = drawingsOf(source).at(0);
        if (original === undefined)
          throw new TypeError("The picture is missing.");
        const { session, state, before, commit } = place({
          source,
          gesture,
          mode,
        });
        expect(commit.warnings).toEqual([]);
        const count = gesture === "move" && mode === "editing" ? 1 : 2;

        const saved = await save(session, saveMode);
        const reopened = drawingsOf(
          await parseDocx(saved, { preloadFonts: false }),
        );
        expect(reopened).toHaveLength(count);
        for (const drawing of reopened) {
          expect(withoutIdentities(drawing.rawXml)).toBe(
            withoutIdentities(original.rawXml),
          );
          expect(drawing.image.size).toEqual(original.image.size);
        }
        // A move that leaves nothing behind keeps the identity too.
        if (count === 1) expect(reopened.at(0)?.rawXml).toBe(original.rawXml);

        const zip = await ZipArchive.read(saved);
        const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
        for (const space of IDENTITY_SPACES) {
          const values = valuesOf(xml, space);
          expect(new Set(values).size).toBe(values.length);
        }
        // Each object still names the shape that draws it.
        expect(valuesOf(xml, /\sShapeID="([^"]*)"/gu)).toEqual(
          generated.kind === "object"
            ? valuesOf(xml, /<v:shape id="([^"]*)"/gu)
            : [],
        );
        const relationships = parseRelationships(
          (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "",
        );
        for (const id of valuesOf(xml, /\sr:(?:id|embed)="([^"]*)"/gu)) {
          const relationship = relationships.get(id);
          expect(relationship).toBeDefined();
          if (relationship?.targetMode !== "External")
            expect(zip.entry(`word/${relationship?.target}`)).toBeDefined();
        }
        expect(await zip.entry("word/media/dot.png")?.bytes()).toEqual(PNG);
        if (generated.kind === "object")
          expect(
            await zip.entry("word/embeddings/object.bin")?.bytes(),
          ).toEqual(OBJECT_BYTES);

        publishCanonicalProjection({
          session,
          state,
          commit: session.prepareUndo(state).unwrap(),
        }).unwrap();
        assertExactModel(session.document, before);
      },
    ),
    {
      numRuns: 60,
      id: "a picture placed within its document keeps its markup, relationships and parts",
    },
  );
});

test.each([
  { gesture: "move", named: "its markup" },
  { gesture: "move", named: "its model" },
  { gesture: "copy", named: "its markup" },
  { gesture: "copy", named: "its model" },
] as const)(
  "a $gesture leaves out a link $named names by a relationship the document lacks",
  async ({ gesture, named }) => {
    const source = await packageWith({
      picture: {
        kind: "drawing",
        markup: { ...PLAIN_DRAWING, effects: true, link: true },
      },
      dangling: true,
    });
    const image = drawingsOf(source).at(0)?.image;
    if (image === undefined) throw new TypeError("The picture is missing.");
    expect(image.hlinkRId).toBeUndefined();
    if (named === "its model") image.hlinkRId = "rIdLink";
    const { session, commit } = place({ source, gesture, mode: "editing" });
    const document = readModel(session.document);
    const placed = drawingsOf(document).at(-1);
    expect(placed?.rawXml).toBeUndefined();
    expect(JSON.stringify(placed)).not.toContain("rIdLink");
    expect(placed?.image.hlinkHoverXml).toContain("a:hlinkHover");
    expect(document.package.relationships?.has(placed?.image.rId ?? "")).toBe(
      true,
    );
    // A model edited past the markup already stands in its place.
    expect(commit.warnings.map(({ code }) => code)).toEqual(
      named === "its markup" ? ["kept-markup-as-picture"] : [],
    );
  },
);

test("a moved picture whose model was edited past its markup keeps the edit", async () => {
  const source = await packageWith({
    picture: { kind: "drawing", markup: PLAIN_DRAWING },
  });
  const edited = drawingsOf(source).at(0);
  if (edited === undefined) throw new TypeError("The picture is missing.");
  edited.image.size = { width: 1_905_000, height: 952_500 };
  const { session } = place({ source, gesture: "move", mode: "editing" });
  const reopened = await parseDocx(await save(session, "full"), {
    preloadFonts: false,
  });
  expect(drawingsOf(reopened).map(({ image }) => image.size)).toEqual([
    { width: 1_905_000, height: 952_500 },
  ]);
});

const LINKED_DRAWING: PictureCase = {
  kind: "drawing",
  markup: { ...PLAIN_DRAWING, effects: true, link: true, extensions: true },
};
const EMBEDDED_OBJECT: PictureCase = {
  kind: "object",
  shape: "_x0000_i1025",
  objectId: "_1700000002",
};
const PICTURES = [
  { name: "a picture", picture: LINKED_DRAWING },
  { name: "an embedded object", picture: EMBEDDED_OBJECT },
] as const;

/** `part`'s saved markup, and the bytes each relationship id in it reaches. */
const savedPart = async (zip: ZipArchive, part: string) => {
  const xml = (await zip.entry(`word/${part}.xml`)?.text()) ?? "";
  const relationships = parseRelationships(
    (await zip.entry(`word/_rels/${part}.xml.rels`)?.text()) ?? "",
  );
  const bytes = async (pattern: RegExp) =>
    Promise.all(
      valuesOf(xml, pattern).map(async (id) =>
        zip.entry(`word/${relationships.get(id)?.target}`)?.bytes(),
      ),
    );
  return {
    xml,
    images: await bytes(
      /<(?:a:blip|v:imagedata)\s(?:[^>]*?\s)?r:(?:embed|id)="([^"]*)"/gu,
    ),
    objects: await bytes(/<o:OLEObject\s(?:[^>]*?\s)?r:id="([^"]*)"/gu),
  };
};
const expectDistinctIdentities = (xml: string) => {
  for (const space of IDENTITY_SPACES) {
    const values = valuesOf(xml, space);
    expect(new Set(values).size).toBe(values.length);
  }
};

describe.each(PICTURES)("$name", ({ picture: source }) => {
  test.each(["accept", "reject"] as const)(
    "moved as a suggestion is one drawing with its markup after %s",
    async (resolution) => {
      const document = await packageWith({ picture: source });
      const original = drawingsOf(document).at(0)?.rawXml;
      const { session, state } = place({
        source: document,
        gesture: "move",
        mode: "suggesting",
      });
      publishCanonicalProjection({
        session,
        state,
        commit: session
          .prepareResolve(state, {
            revisionIds: getTrackedChangesFromDoc(state.doc).map(
              ({ id }) => id,
            ),
            resolution,
          })
          .unwrap(),
      }).unwrap();
      const saved = await save(session, "full");
      const reopened = await parseDocx(saved, { preloadFonts: false });
      expect(
        reopened.package.document.content.map(
          (block) =>
            drawingsOf({
              ...reopened,
              package: {
                ...reopened.package,
                document: { content: [block] },
              },
            }).length,
        ),
      ).toEqual(resolution === "accept" ? [0, 1] : [1, 0]);
      const kept = drawingsOf(reopened).at(0)?.rawXml;
      expect(withoutIdentities(kept)).toBe(withoutIdentities(original));
      if (resolution === "reject") expect(kept).toBe(original);
    },
  );

  test("copied, deleted, then pasted twice keeps its markup under two identities", async () => {
    const document = await packageWith({ picture: source });
    const original = drawingsOf(document).at(0)?.rawXml;
    const session = createCanonicalSession(document).unwrap();
    const copiedFrom = readModel(session.document);
    let state = EditorState.create({ doc: session.projection.doc });
    const from = picturePosition(state.doc);
    const slice = state.doc.slice(from, from + 1);
    state = publishCanonicalProjection({
      session,
      state,
      commit: session
        .prepareReplace(state, { from, to: from + 1, text: "" })
        .unwrap(),
    }).unwrap().state;
    expect(drawingsOf(readModel(session.document))).toEqual([]);
    for (const offset of [1, 3])
      state = publishCanonicalProjection({
        session,
        state,
        commit: prepareCanonicalPaste({
          session,
          state,
          slice,
          pasteTarget: state.doc.child(0).nodeSize + offset,
          sourceDocument: copiedFrom,
        }).unwrap(),
      }).unwrap().state;
    const zip = await ZipArchive.read(await save(session, "full"));
    const { xml, images, objects } = await savedPart(zip, "document");
    expect(images).toEqual([PNG, PNG]);
    expect(objects).toEqual(
      source.kind === "object" ? [OBJECT_BYTES, OBJECT_BYTES] : [],
    );
    expectDistinctIdentities(xml);
    expect(
      drawingsOf(readModel(session.document)).map(({ rawXml }) =>
        withoutIdentities(rawXml),
      ),
    ).toEqual([withoutIdentities(original), withoutIdentities(original)]);
  });

  test("copied into a header whose ids name other parts reaches its own there", async () => {
    const document = await packageWith({ picture: source, header: true });
    const session = createCanonicalSession(document).unwrap();
    const copiedFrom = readModel(session.document);
    const { doc } = session.projection;
    const from = picturePosition(doc);
    const slice = doc.slice(from, from + 1);
    const sourceParts = await readClipboardPackageParts({
      document: copiedFrom,
      markup: sliceKeptMarkup(slice),
    });
    const story: OpStory = { kind: "header", rId: "rIdHeader" };
    const state = EditorState.create({
      doc: session.projectStory(story).unwrap().doc,
    });
    const commit = prepareCanonicalPaste({
      session,
      state,
      slice,
      pasteTarget: 1,
      story,
      sourceStory: OP_STORIES.MAIN,
      sourceDocument: copiedFrom,
      ...(sourceParts === undefined ? {} : { sourceParts }),
    }).unwrap();
    expect(commit.warnings).toEqual([]);
    commit.publish().unwrap();
    const zip = await ZipArchive.read(await save(session, "full"));
    const header = await savedPart(zip, "header1");
    const body = await savedPart(zip, "document");
    expect(header.images).toEqual([PNG, OTHER_PNG]);
    expect(body.images).toEqual([PNG]);
    expect(header.objects).toEqual(body.objects);
    if (source.kind === "drawing")
      expect(header.xml).toContain('<a:glow rad="63500">');
    expectDistinctIdentities(`${header.xml}${body.xml}`);
  });

  test("copied into a document using the same ids for other parts leaves both reaching their own", async () => {
    const copiedFrom = await packageWith({ picture: source });
    const { doc } = createCanonicalSession(copiedFrom).unwrap().projection;
    const from = picturePosition(doc);
    const slice = doc.slice(from, from + 1);
    const sourceParts = await readClipboardPackageParts({
      document: copiedFrom,
      markup: sliceKeptMarkup(slice),
    });
    const session = createCanonicalSession(
      await packageWith({
        picture: source,
        bytes: { image: OTHER_PNG, object: OTHER_OBJECT_BYTES },
      }),
    ).unwrap();
    const state = EditorState.create({ doc: session.projection.doc });
    publishCanonicalProjection({
      session,
      state,
      commit: prepareCanonicalPaste({
        session,
        state,
        slice,
        pasteTarget: state.doc.child(0).nodeSize + 3,
        sourceDocument: copiedFrom,
        ...(sourceParts === undefined ? {} : { sourceParts }),
      }).unwrap(),
    }).unwrap();
    const { xml, images, objects } = await savedPart(
      await ZipArchive.read(await save(session, "full")),
      "document",
    );
    expect(images).toEqual([OTHER_PNG, PNG]);
    expect(objects).toEqual(
      source.kind === "object" ? [OTHER_OBJECT_BYTES, OBJECT_BYTES] : [],
    );
    expectDistinctIdentities(xml);
  });
});
