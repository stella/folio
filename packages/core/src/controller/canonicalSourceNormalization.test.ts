import { describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import type { BlockContent, Document, Paragraph } from "@stll/docx-core";
import { ZipArchive } from "@stll/docx-core/zip";
import { base64ToBytes } from "@stll/utf8-boundaries";

import { createCanonicalSession } from "../canonical/canonicalSession";
import {
  blockRestores,
  canonicalSourceRestores,
  eligibleRestores,
  normalizeCanonicalSource,
  restoreSourceBlocks,
  withUneditedSourceRestored,
} from "../canonical/canonicalSourceNormalization";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import {
  openCanonicalDocx,
  prepareCanonicalDocxInput,
} from "../docx/canonicalSessionInput";
import { parseDocx } from "../docx/parser";
import { RELATIONSHIP_TYPES } from "../docx/relsParser";
import { schema } from "../prosemirror/schema";

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const NAMESPACES =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const PARTS = [
  "word/document.xml",
  "word/header1.xml",
  "word/footer1.xml",
] as const;

/**
 * A body paragraph and a header paragraph whose text holds a literal tab, and
 * a footer with no blocks at all.
 */
const sourceBytes = async (): Promise<Uint8Array> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_DECLARATION}<Relationships xmlns="${RELATIONSHIPS}"><Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${XML_DECLARATION}<Relationships xmlns="${RELATIONSHIPS}"><Relationship Id="rId20" Type="${RELATIONSHIP_TYPES.header}" Target="header1.xml"/><Relationship Id="rId21" Type="${RELATIONSHIP_TYPES.footer}" Target="footer1.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}<w:document ${NAMESPACES}><w:body><w:p w14:paraId="10000001"><w:r><w:t xml:space="preserve">Name\tValue</w:t></w:r></w:p><w:p w14:paraId="10000002"><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId20"/><w:footerReference w:type="default" r:id="rId21"/></w:sectPr></w:body></w:document>`,
  );
  zip.set(
    "word/header1.xml",
    `${XML_DECLARATION}<w:hdr ${NAMESPACES}><w:p w14:paraId="20000001"><w:r><w:t xml:space="preserve">Left\tRight</w:t></w:r></w:p></w:hdr>`,
  );
  zip.set("word/footer1.xml", `${XML_DECLARATION}<w:ftr ${NAMESPACES}/>`);
  return zip.generate({ compression: "store" });
};

const partsOf = async (bytes: ArrayBuffer | Uint8Array) => {
  const zip = await ZipArchive.read(bytes);
  return Object.fromEntries(
    await Promise.all(
      PARTS.map(async (part) => [part, await zip.entry(part)?.text()] as const),
    ),
  );
};

const parsed = async (bytes: Uint8Array): Promise<Document> =>
  parseDocx((await prepareCanonicalDocxInput(bytes)).unwrap(), {
    preloadFonts: false,
    detectVariables: false,
  });

const saved = async (session: ReturnType<typeof createCanonicalSession>) =>
  (
    await serializeCanonicalSave({
      snapshot: session.unwrap().captureSaveSnapshot(),
      featureFlags: { selectiveSave: true },
    })
  ).buffer;

describe("source spellings the canonical session reads in its own form", () => {
  test("editing a neighbour preserves a normalized block across save, deletion and undo", async () => {
    const zip = await ZipArchive.read(await sourceBytes());
    zip.set(
      "word/footer1.xml",
      `<w:ftr ${NAMESPACES}><w:p w14:paraId="30000001"/></w:ftr>`,
    );
    const part = "word/document.xml";
    const original = await zip.entry(part)?.text();
    const marker = "<w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r>";
    const block = `<w:p w14:paraId="10000002">${marker}<w:r><w:t>Body</w:t></w:r></w:p>`;
    zip.set(
      part,
      original?.replace(/<w:p w14:paraId="10000002">.*?<\/w:p>/u, block) ?? "",
    );
    const session = createCanonicalSession(
      await parsed(await zip.generate({ compression: "store" })),
    ).unwrap();
    const state = () =>
      EditorState.create({ schema, doc: session.projection.doc });
    const change = (from: number, to: number, text: string) =>
      session
        .prepareReplace(state(), { from, to, text })
        .unwrap()
        .publish()
        .unwrap();
    const save = async () =>
      (
        await serializeCanonicalSave({
          snapshot: session.captureSaveSnapshot(),
          options: { mode: "full" },
        })
      ).buffer;
    change(1, 1, "X");
    const first = await save();
    expect((await partsOf(first))[part]).toContain(block);
    expect(session.beginSaveBaseline(session.version)).toBe(true);
    expect(
      session.completeSaveBaseline(
        session.version,
        await parsed(new Uint8Array(first)),
      ),
    ).toBe(true);
    change(1, 1, "Y");
    expect((await partsOf(await save()))[part]).toContain(block);
    const start = session.projection.doc.child(0).nodeSize + 1;
    change(start, start + 4, "");
    const removed = await save();
    const deleted = (await partsOf(removed))[part];
    expect(deleted).not.toContain("Body");
    expect(deleted).not.toContain(marker);
    expect(session.beginSaveBaseline(session.version)).toBe(true);
    expect(
      session.completeSaveBaseline(
        session.version,
        await parsed(new Uint8Array(removed)),
      ),
    ).toBe(true);
    session.prepareUndo(state()).unwrap().publish().unwrap();
    // The new baseline lacks this run, so generation can add namespace declarations.
    expect((await partsOf(await save()))[part]).toContain(
      `${marker}<w:r><w:t>Body</w:t></w:r></w:p>`,
    );
  });

  test("an unambiguous id follows a moved table, but never a duplicate or missing id", async () => {
    const doc = await parsed(await sourceBytes());
    const body = (...content: BlockContent[]): Document => ({
      ...doc,
      package: { ...doc.package, document: { content } },
    });
    const table = (paragraph: Paragraph): BlockContent => ({
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [{ type: "tableCell", content: [paragraph] }],
        },
      ],
    });
    const p = {
      type: "paragraph",
      paraId: "10000001",
      content: [],
    } satisfies Paragraph;
    const source = table({ ...p, content: [{ type: "run", content: [] }] });
    const current = table(p);
    const normalized = body(current);
    const restores = blockRestores({
      read: body(source),
      identified: normalized,
      normalized,
    });
    const other = { ...p, paraId: "10000002" };
    const moved = restoreSourceBlocks({
      document: body(other, current),
      restores,
      sourceBlockOf: (id) => (id === p.paraId ? 1 : undefined),
    });
    expect(moved.package.document.content).toEqual([other, source]);
    expect(createCanonicalSession(body(p, current)).isErr()).toBe(true);
    const anonymous = { type: "paragraph", content: [] } satisfies Paragraph;
    const unkeyed = body(anonymous);
    expect(
      blockRestores({
        read: body({ ...anonymous, content: [{ type: "run", content: [] }] }),
        identified: unkeyed,
        normalized: unkeyed,
      }).size,
    ).toBe(0);
  });

  test("equal package tables require no restore visits", async () => {
    const bytes = await sourceBytes();
    const opened = await parsed(bytes);
    const reopened = await parsed(bytes);
    let visits = 0;
    const paragraph = {
      type: "paragraph",
      paraId: "10000001",
      content: [],
    } satisfies Paragraph;
    const restores = new Map([
      [
        paragraph.paraId,
        {
          opened: paragraph,
          get source() {
            visits++;
            return paragraph;
          },
        },
      ],
    ]);
    const eligible = eligibleRestores({ restores, opened, saved: reopened });
    expect(visits).toBe(0);
    expect(eligible).toBe(restores);
  });

  test("a removed note disables only its own restore", async () => {
    const doc = await parsed(await sourceBytes());
    const note = {
      type: "paragraph",
      paraId: "10000001",
      content: [{ type: "run", content: [{ type: "footnoteRef", id: 2 }] }],
    } satisfies Paragraph;
    const other = {
      type: "paragraph",
      paraId: "10000002",
      content: [],
    } satisfies Paragraph;
    const entry = (source: Paragraph) => ({ source, opened: source });
    const restores = new Map([
      ["10000001", entry(note)],
      ["10000002", entry(other)],
    ]);
    const opened = {
      ...doc,
      package: {
        ...doc.package,
        footnotes: [{ type: "footnote", id: 2, content: [other] }],
      },
    } satisfies Document;
    expect([
      ...eligibleRestores({ restores, opened, saved: opened }).keys(),
    ]).toEqual(["10000001", "10000002"]);
    expect([
      ...eligibleRestores({ restores, opened, saved: doc }).keys(),
    ]).toEqual(["10000002"]);
  });

  test("a literal tab and an empty footer open, and an unedited save gives every part back as read", async () => {
    const bytes = await sourceBytes();
    const session = createCanonicalSession(await parsed(bytes));
    expect(session.isOk()).toBe(true);
    expect(await partsOf(await saved(session))).toEqual(await partsOf(bytes));
  });

  test("a restored empty run leaves no closing paragraph after a final table", async () => {
    const zip = await ZipArchive.read(await sourceBytes());
    const part = "word/document.xml";
    const original = await zip.entry(part)?.text();
    const table =
      '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="10000003"/></w:tc></w:tr></w:tbl>';
    zip.set(
      part,
      original
        ?.replace("<w:sectPr>", table + "<w:sectPr>")
        .replace(
          "<w:r><w:t>Body",
          "<w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r><w:r><w:t>Body",
        ) ?? "",
    );
    const current = createCanonicalSession(
      await parsed(await zip.generate({ compression: "store" })),
    ).unwrap();
    expect(
      current.captureSaveSnapshot().document.package.document.content.at(-1)
        ?.type,
    ).toBe("table");
  });

  test("an edit in the tab's paragraph saves the tab as a tab element, the other parts as read", async () => {
    const bytes = await sourceBytes();
    const session = createCanonicalSession(await parsed(bytes)).unwrap();
    let state = EditorState.create({ schema, doc: session.projection.doc });
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 1)),
    );
    const commit = session
      .prepareReplace(state, { from: 1, to: 1, text: "X" })
      .unwrap();
    expect(commit.publish().isOk()).toBe(true);
    const source = await partsOf(bytes);
    const result = await partsOf(
      (
        await serializeCanonicalSave({
          snapshot: session.captureSaveSnapshot(),
          featureFlags: { selectiveSave: true },
        })
      ).buffer,
    );
    // The edited paragraph's runs, as the session writes them.
    const runs = /<w:p [^>]*w14:paraId="10000001"[^>]*>(.*?)<\/w:p>/su.exec(
      result["word/document.xml"] ?? "",
    )?.[1];
    expect(runs?.replaceAll(/<w:rPr>.*?<\/w:rPr>/gu, "")).toBe(
      "<w:r><w:t>X</w:t></w:r><w:r><w:t>Name</w:t><w:tab/><w:t>Value</w:t></w:r>",
    );
    expect(result["word/header1.xml"]).toBe(source["word/header1.xml"]);
    expect(result["word/footer1.xml"]).toBe(source["word/footer1.xml"]);
  });

  test("a story edited since the session opened keeps the session's spelling", async () => {
    const document = await parsed(await sourceBytes());
    const source = normalizeCanonicalSource(document);
    const restores = canonicalSourceRestores(
      source.document,
      source.normalized,
    );
    // The parser already reads a literal tab as a tab element, so only the
    // empty footer is the session's own spelling.
    expect(restores.map(({ story }) => story)).toEqual([
      { kind: "footer", rId: "rId21" },
    ]);
    const footer = source.document.package.footers?.get("rId21");
    const [paragraph] = footer?.content ?? [];
    if (footer === undefined || paragraph?.type !== "paragraph")
      throw new Error("The empty footer has no paragraph.");
    const typed = new Map(source.document.package.footers);
    typed.set("rId21", {
      ...footer,
      content: [
        {
          ...paragraph,
          content: [
            { type: "run", content: [{ type: "text", text: "Typed" }] },
          ],
        },
      ],
    });
    const edited: Document = {
      ...source.document,
      package: { ...source.document.package, footers: typed },
    };
    const restored = withUneditedSourceRestored(edited, restores);
    // The edited footer keeps its paragraph; the unedited header reads as before.
    expect(restored.package.footers?.get("rId21")?.content).toHaveLength(1);
    expect(restored.package.headers?.get("rId20")?.content).toEqual(
      document.package.headers?.get("rId20")?.content,
    );
    expect(
      withUneditedSourceRestored(
        source.document,
        restores,
      ).package.footers?.get("rId21")?.content,
    ).toEqual([]);
  });
});

test("an image relationship removed after deletion affects only the block that names it", async () => {
  const zip = await ZipArchive.read(await sourceBytes());
  zip.set(
    "word/footer1.xml",
    `<w:ftr ${NAMESPACES}><w:p w14:paraId="30000001"/></w:ftr>`,
  );
  zip.set(
    "word/media/image1.png",
    base64ToBytes(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
    ),
  );
  const types = "[Content_Types].xml";
  zip.set(
    types,
    ((await zip.entry(types)?.text()) ?? "").replace(
      "</Types>",
      '<Default Extension="png" ContentType="image/png"/></Types>',
    ),
  );
  const rels = "word/_rels/document.xml.rels";
  const pictureRel = `<Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.image}" Target="media/image1.png"/>`;
  const previous = (await zip.entry(rels)?.text()) ?? "";
  zip.set(
    rels,
    previous.replace("</Relationships>", pictureRel + "</Relationships>"),
  );
  const part = "word/document.xml";
  const empty = "<w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r>";
  const untouched = `<w:p w14:paraId="10000002">${empty}<w:r><w:t>Keep</w:t></w:r></w:p>`;
  const picture = `<w:p w14:paraId="10000001">${empty}<w:r><w:drawing>
    <wp:inline><wp:extent cx="190500" cy="190500"/><wp:docPr id="7" name="Logo"/>
    <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
    <pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr/></pic:pic>
    </a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  zip.set(
    part,
    `<w:document ${NAMESPACES} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>${picture}${untouched}<w:p w14:paraId="10000003"/></w:body></w:document>`,
  );
  const open = async (z: ZipArchive) =>
    (
      await openCanonicalDocx(
        (await z.generate({ compression: "store" })).buffer,
        { preloadFonts: false, detectVariables: false },
      )
    ).unwrap().document;
  const session = createCanonicalSession(await open(zip)).unwrap();
  const state = () => EditorState.create({ doc: session.projection.doc });
  const save = async () =>
    ZipArchive.read(
      (
        await serializeCanonicalSave({
          snapshot: session.captureSaveSnapshot(),
          options: { mode: "full" },
        })
      ).buffer,
    );
  session
    .prepareReplace(state(), { from: 1, to: 2, text: "" })
    .unwrap()
    .publish()
    .unwrap();
  const removed = await save();
  expect(await removed.entry(part)?.text()).not.toContain("w:drawing");
  removed.set(rels, previous);
  removed.delete("word/media/image1.png");
  expect(session.beginSaveBaseline(session.version)).toBe(true);
  expect(
    session.completeSaveBaseline(session.version, await open(removed)),
  ).toBe(true);
  session.prepareUndo(state()).unwrap().publish().unwrap();
  const end = state().doc.content.size - 1;
  session
    .prepareReplace(state(), { from: end, to: end, text: "Edited" })
    .unwrap()
    .publish()
    .unwrap();
  const xml = await (await save()).entry(part)?.text();
  expect(xml).toContain(untouched);
  expect(xml).toContain("w:drawing");
  expect(xml?.split(empty)).toHaveLength(2);
});
