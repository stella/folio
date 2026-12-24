/** What a save and a reopen make of the less common edits of a bound control. */
import { describe, expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import type { EditorIntent } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { hashFolioAIBlockText } from "../ai-edits/snapshot";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { createEmptyDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";

const WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const STORE = "{40F1E010-9EA5-11D5-BC2B-00B0D01368D7}";
const BLOCK = "10000001";

const run = (text: string, properties = "") =>
  `<w:r>${properties}<w:t xml:space="preserve">${text}</w:t></w:r>`;

const control = (id: number, content: string, properties = "") =>
  `<w:sdt><w:sdtPr><w:id w:val="${String(id)}"/>${properties}<w:dataBinding w:prefixMappings="xmlns:p='urn:contract'" w:xpath="/p:deal/p:party" w:storeItemID="${STORE}"/><w:text/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

/** Two controls on one node, the first holding `content`. */
const packageWith = async (
  content: string,
  { value = "alpha beta", properties = "" } = {},
): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const link = (type: string, target: string) =>
    `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${OFFICE}/relationships/${type}" Target="${target}"/></Relationships>`;
  zip.set(
    "word/_rels/document.xml.rels",
    link("customXml", "../customXml/item1.xml"),
  );
  zip.set(
    "customXml/_rels/item1.xml.rels",
    link("customXmlProps", "itemProps1.xml"),
  );
  zip.set(
    "customXml/itemProps1.xml",
    `<d:datastoreItem xmlns:d="${OFFICE}/customXml" d:itemID="${STORE}"/>`,
  );
  zip.set(
    "customXml/item1.xml",
    `<deal xmlns="urn:contract"><party>${value}</party></deal>`,
  );
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="${WORD}" xmlns:w14="${W14}"><w:body><w:p w14:paraId="${BLOCK}">${run("L")}${control(40, content, properties)}${run("R")}</w:p><w:p w14:paraId="10000002">${control(41, run(value), "")}</w:p></w:body></w:document>`,
  );
  return (await zip.generate({ compression: "store" })).buffer;
};

const readBack = async (buffer: ArrayBuffer) => {
  const store = await (
    await ZipArchive.read(buffer)
  )
    .entry("customXml/item1.xml")
    ?.text();
  const reopened = await FolioDocxReviewer.fromBuffer(buffer);
  return {
    value: /<party>(.*)<\/party>|<party\/>/u.exec(store ?? "")?.[1] ?? "",
    text: reopened.getContent().map(({ text }) => text),
    document: await parseDocx(buffer, { preloadFonts: false }),
  };
};

const at = (offset: number) =>
  ({ story: "main", blockId: BLOCK, offset }) as const;

const editAndSave = async (
  source: ArrayBuffer,
  intents: readonly EditorIntent[],
) => {
  const session = createCanonicalSession(
    await parseDocx(source, { preloadFonts: false }),
  ).unwrap();
  let state = EditorState.create({ schema, doc: session.projection.doc });
  for (const intent of intents)
    ({ state } = publishCanonicalProjection({
      session,
      state,
      commit: session.prepareIntent(state, intent).unwrap(),
    }).unwrap());
  const { buffer, diagnostics } = await serializeCanonicalSave({
    snapshot: session.captureSaveSnapshot(),
  });
  return { ...(await readBack(buffer)), diagnostics };
};

const controlCount = (value: unknown) =>
  JSON.stringify(value).split('"type":"inlineSdt"').length - 1;

describe("a bound control", () => {
  test("cut by pasted text keeps the text of both pieces", async () => {
    const saved = await editAndSave(await packageWith(run("alpha beta")), [
      {
        type: "replaceFragment",
        from: at(7),
        to: at(7),
        paragraphs: [
          {
            type: "paragraph",
            paraId: "10000009",
            content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
          },
        ],
        openStart: 1,
        openEnd: 1,
      },
    ]);
    expect([saved.value, saved.text]).toEqual([
      "alpha ",
      ["Lalpha xbetaR", "alpha "],
    ]);
    expect(saved.diagnostics.map(({ type }) => type)).toContain(
      "boundControlUnbound",
    );
  });

  test("keeps the formatting of a part of it", async () => {
    const saved = await editAndSave(
      await packageWith(
        `${run("alpha ")}${run("beta", "<w:rPr><w:b/></w:rPr>")}`,
      ),
      [{ type: "replaceText", from: at(3), to: at(3), text: "n" }],
    );
    expect(saved.text).toEqual(["Lalnpha betaR", "alnpha beta"]);
    const [paragraph] = saved.document.package.document.content;
    expect(JSON.stringify(paragraph)).toContain(
      '"content":[{"type":"text","text":"beta"}],"formatting":{"bold":true}',
    );
  });

  test("still showing its placeholder keeps it when its store is empty", async () => {
    const source = await packageWith(run("Click here"), {
      value: "",
      properties: "<w:showingPlcHdr/>",
    });
    expect((await readBack(source)).text[0]).toBe("LClick hereR");
  });

  test("stays one control when a comment ends inside it", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await packageWith(run("alpha beta")),
    );
    const applied = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          {
            id: "comment",
            type: "commentOnRange",
            range: {
              type: "textRange",
              story: "main",
              blockId: BLOCK,
              startOffset: 7,
              endOffset: 11,
              selectedTextHash: hashFolioAIBlockText("beta"),
            },
            comment: { text: "Check" },
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(applied.applied).toHaveLength(1);
    const saved = await readBack(await reviewer.toBuffer());
    expect([saved.value, saved.text]).toEqual([
      "alpha beta",
      ["Lalpha betaR", "alpha beta"],
    ]);
    expect(controlCount(saved.document.package.document.content)).toBe(2);
  });

  test("shows an accepted change its store never held", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await packageWith(
        `${run("alpha ")}<w:ins w:id="7" w:author="A">${run("new ")}</w:ins>${run("beta")}`,
      ),
    );
    reviewer.acceptAll();
    const saved = await readBack(await reviewer.toBuffer());
    expect([saved.value, saved.text]).toEqual([
      "alpha new beta",
      ["Lalpha new betaR", "alpha new beta"],
    ]);
  });
});
