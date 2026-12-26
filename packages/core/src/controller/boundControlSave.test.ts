/** What a save and a reopen make of the less common edits of a bound control. */
import { panic } from "better-result";
import { describe, expect, spyOn, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import type { DocumentOp, EditorIntent, OpStory } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { hashFolioAIBlockText } from "../ai-edits/snapshot";
import { DEFAULT_CANONICAL_MUTATION_OPS } from "../canonical/canonicalMutationOps";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { createEmptyDocx } from "../docx/rezip";
import { BoundControlJournal } from "../internal/boundControlJournal";
import { saveBoundControls } from "../internal/boundControlSave";
import { schema } from "../prosemirror/schema";
import type { Document } from "../types/document";
import { readModel } from "../types/documentModel";

const WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const STORE = "{40F1E010-9EA5-11D5-BC2B-00B0D01368D7}";
const BLOCK = "10000001";

const run = (text: string, properties = "") =>
  `<w:r>${properties}<w:t xml:space="preserve">${text}</w:t></w:r>`;

type ControlOptions = { xpath?: string; kind?: string };

/** A bound control; `undefined` for one without a `w:id`. */
const control = (
  id: number | undefined,
  content: string,
  properties = "",
  { xpath = "/p:deal/p:party", kind = "<w:text/>" }: ControlOptions = {},
) =>
  `<w:sdt><w:sdtPr>${id === undefined ? "" : `<w:id w:val="${String(id)}"/>`}${properties}<w:dataBinding w:prefixMappings="xmlns:p='urn:contract'" w:xpath="${xpath}" w:storeItemID="${STORE}"/>${kind}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

/** Two controls on one node, the first holding `content`. */
const packageWith = async (
  content: string,
  { value = "alpha beta", properties = "" } = {},
): Promise<ArrayBuffer> =>
  packageOf({
    body: `${paragraph(BLOCK, `${run("L")}${control(40, content, properties)}${run("R")}`)}${paragraph("10000002", control(41, run(value)))}`,
    store: `<deal xmlns="urn:contract"><party>${value}</party></deal>`,
  });

const paragraph = (id: string, content: string) =>
  `<w:p w14:paraId="${id}">${content}</w:p>`;

type NoteKind = "footnote" | "endnote";
type PackageParts = {
  body: string;
  store?: string;
  notes?: { kind: NoteKind; content: string };
};

const packageOf = async ({
  body,
  store = `<deal xmlns="urn:contract"><party>alpha beta</party></deal>`,
  notes,
}: PackageParts): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const relationship = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="${OFFICE}/relationships/${type}" Target="${target}"/>`;
  const relationships = (inner: string) =>
    `<Relationships xmlns="${RELS}">${inner}</Relationships>`;
  const link = (type: string, target: string) =>
    relationships(relationship("rId1", type, target));
  const namespaces = `xmlns:w="${WORD}" xmlns:w14="${W14}"`;
  zip.set(
    "word/_rels/document.xml.rels",
    relationships(
      `${relationship("rId1", "customXml", "../customXml/item1.xml")}${notes === undefined ? "" : relationship("rId2", `${notes.kind}s`, `${notes.kind}s.xml`)}`,
    ),
  );
  if (notes !== undefined) {
    const types = (await zip.entry("[Content_Types].xml")?.text()) ?? "";
    zip.set(
      "[Content_Types].xml",
      types.replace(
        "</Types>",
        `<Override PartName="/word/${notes.kind}s.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${notes.kind}s+xml"/></Types>`,
      ),
    );
    zip.set(
      `word/${notes.kind}s.xml`,
      `<w:${notes.kind}s ${namespaces}><w:${notes.kind} w:id="1">${notes.content}</w:${notes.kind}></w:${notes.kind}s>`,
    );
  }
  zip.set(
    "customXml/_rels/item1.xml.rels",
    link("customXmlProps", "itemProps1.xml"),
  );
  zip.set(
    "customXml/itemProps1.xml",
    `<d:datastoreItem xmlns:d="${OFFICE}/customXml" d:itemID="${STORE}"/>`,
  );
  zip.set("customXml/item1.xml", store);
  zip.set(
    "word/document.xml",
    `<w:document ${namespaces}><w:body>${body}</w:body></w:document>`,
  );
  return (await zip.generate({ compression: "store" })).buffer;
};

const readBack = async (buffer: ArrayBuffer) => {
  const zip = await ZipArchive.read(buffer);
  const partText = async (path: string) =>
    (await zip.entry(path)?.text()) ?? "";
  const store = await partText("customXml/item1.xml");
  const reopened = await FolioDocxReviewer.fromBuffer(buffer);
  return {
    value: /<party>(.*)<\/party>|<party\/>/u.exec(store)?.[1] ?? "",
    store,
    body: await partText("word/document.xml"),
    notes: `${await partText("word/footnotes.xml")}${await partText("word/endnotes.xml")}`,
    text: reopened.getContent().map(({ text }) => text),
    document: await parseDocx(buffer, { preloadFonts: false }),
  };
};

const at = (offset: number, blockId = BLOCK) =>
  ({ story: "main", blockId, offset }) as const;

type TypeOptions = {
  from: number;
  to?: number;
  text: string;
  blockId?: string;
  inside?: { start: true; end: true };
};

const typing = ({
  from,
  to = from,
  text,
  blockId = BLOCK,
  inside,
}: TypeOptions): EditorIntent => ({
  type: "replaceText",
  from: at(from, blockId),
  to: at(to, blockId),
  text,
  ...(inside && { inside }),
});

const boundDiagnostics = ({
  diagnostics,
}: {
  diagnostics: readonly { type: string }[];
}) =>
  diagnostics
    .map((diagnostic) => diagnostic.type)
    .filter((name) => name.startsWith("boundControl"));

type Edit = EditorIntent | ((opened: Document) => EditorIntent) | "undo";

const openSession = async (source: ArrayBuffer, story: OpStory = "main") => {
  const session = createCanonicalSession(
    await parseDocx(source, { preloadFonts: false }),
  ).unwrap();
  let state = EditorState.create({
    schema,
    doc: session.projectStory(story).unwrap().doc,
  });
  const openedDocument = readModel(session.document);
  const applyEdit = (edit: Edit) => {
    const prepared =
      edit === "undo"
        ? session.prepareUndo(state, story)
        : session.prepareIntent(
            state,
            typeof edit === "function" ? edit(openedDocument) : edit,
          );
    ({ state } = publishCanonicalProjection({
      session,
      state,
      commit: prepared.unwrap(),
    }).unwrap());
    session.breakUndoGroup();
  };
  return {
    edit: applyEdit,
    document: () => readModel(session.document),
    save: async () => {
      const { buffer, diagnostics } = await serializeCanonicalSave({
        snapshot: session.captureSaveSnapshot(),
      });
      return { ...(await readBack(buffer)), diagnostics };
    },
  };
};

const editAndSave = async (
  source: ArrayBuffer,
  edits: readonly Edit[],
  story: OpStory = "main",
) => {
  const session = await openSession(source, story);
  for (const edit of edits) session.edit(edit);
  return session.save();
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
    const [first] = saved.document.package.document.content;
    expect(JSON.stringify(first)).toContain(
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

  const PROMPT = "<w:showingPlcHdr/>";
  const EMPTY = `<deal xmlns="urn:contract"><party/></deal>`;
  const inside = { start: true, end: true } as const;

  test.each([
    ["inline", paragraph(BLOCK, control(40, run("Click here"), PROMPT))],
    ["block", control(40, paragraph(BLOCK, run("Click here")), PROMPT)],
  ])("filled in (%s) holds a value, not a prompt", async (_, filled) => {
    const saved = await editAndSave(
      await packageOf({
        body: `${filled}${paragraph("10000002", control(41, run("Click here"), PROMPT))}${paragraph("10000003", control(42, run("Click here"), PROMPT, { xpath: "/p:deal" }))}`,
        store: EMPTY,
      }),
      [typing({ from: 0, to: 10, text: "Seller", inside })],
    );
    expect([saved.value, saved.text]).toEqual([
      "Seller",
      ["Seller", "Seller", "Click here"],
    ]);
    // The one left is the third control, on another node.
    expect(saved.body.split("showingPlcHdr")).toHaveLength(2);
    expect(boundDiagnostics(saved)).toEqual([]);
  });

  test("showing a prompt stays as it is beside an edit", async () => {
    const saved = await editAndSave(
      await packageOf({
        body: `${paragraph(BLOCK, `${run("L")}${control(40, run("Click here"), PROMPT)}`)}`,
        store: EMPTY,
      }),
      [typing({ from: 0, text: "n" })],
    );
    expect(saved.store).toBe(EMPTY);
    expect(saved.text).toEqual(["nLClick here"]);
    expect(saved.body).toContain("<w:showingPlcHdr/>");
  });

  /** Pastes the first paragraph's control, as opened or with `text`, into another. */
  const pasteControlShowing =
    (text?: string): Edit =>
    (opened) => {
      const [first] = opened.package.document.content;
      const held =
        first?.type === "paragraph"
          ? first.content.find((item) => item.type === "inlineSdt")
          : undefined;
      if (held?.type !== "inlineSdt") return panic("Expected a control.");
      const pasted = structuredClone(held);
      if (text !== undefined)
        pasted.content = [{ type: "run", content: [{ type: "text", text }] }];
      return {
        type: "replaceFragment",
        from: at(0, "10000003"),
        to: at(0, "10000003"),
        paragraphs: [
          {
            type: "paragraph",
            paraId: "10000009",
            content: [pasted],
          },
        ],
        openStart: 1,
        openEnd: 1,
      };
    };
  const pasteControl = pasteControlShowing();

  test.each([
    ["on its own", ""],
    ["beside a twin", paragraph("10000002", control(41, run("alpha beta")))],
  ])("cut and pasted (%s) still writes its store", async (_, twin) => {
    const saved = await editAndSave(
      await packageOf({
        body: `${paragraph(BLOCK, `${run("L")}${control(40, run("alpha beta"))}${run("R")}`)}${twin}${paragraph("10000003", run("Z"))}`,
      }),
      [
        typing({ from: 1, to: 11, text: "" }),
        pasteControl,
        typing({ from: 2, text: "N", blockId: "10000003" }),
      ],
    );
    expect(saved.value).toBe("alNpha beta");
    expect(saved.text).toEqual([
      "LR",
      ...(twin === "" ? [] : ["alNpha beta"]),
      "alNpha betaZ",
    ]);
    expect(boundDiagnostics(saved)).toEqual([]);
  });

  test("copied, edited and pasted takes the edit, as an unedited control does", async () => {
    const saved = await editAndSave(
      await packageOf({
        body: `${paragraph(BLOCK, control(40, run("alpha beta")))}${paragraph("10000003", run("Z"))}`,
      }),
      [typing({ from: 2, text: "N" }), pasteControl],
    );
    expect([saved.value, saved.text]).toEqual([
      "alNpha beta",
      ["alNpha beta", "alNpha betaZ"],
    ]);
    expect(boundDiagnostics(saved)).toEqual([]);
  });

  test("pasted with a text of its own beside another shows their value until it is edited", async () => {
    const paste = pasteControlShowing("other");
    const source = await packageOf({
      body: `${paragraph(BLOCK, control(40, run("alpha beta")))}${paragraph("10000003", run("Z"))}`,
    });
    const left = await editAndSave(source, [paste]);
    expect([left.value, left.text]).toEqual([
      "alpha beta",
      ["alpha beta", "alpha betaZ"],
    ]);
    expect(boundDiagnostics(left)).toEqual([]);
    const edited = await editAndSave(source, [
      paste,
      typing({ from: 2, text: "N", blockId: "10000003" }),
    ]);
    expect([edited.value, edited.text]).toEqual([
      "otNher",
      ["otNher", "otNherZ"],
    ]);
  });

  test("cut in two steps keeps the text of both pieces", async () => {
    const saved = await editAndSave(
      await packageOf({
        body: `${paragraph(BLOCK, control(40, run("alpha beta")))}${paragraph("10000003", run("Z"))}`,
      }),
      [typing({ from: 6, to: 10, text: "" }), pasteControlShowing("beta")],
    );
    expect([saved.value, saved.text]).toEqual(["alpha ", ["alpha ", "betaZ"]]);
    expect(boundDiagnostics(saved)).toEqual(["boundControlUnbound"]);
  });

  test("filled in with the prompt of another holds that text as its value", async () => {
    const saved = await editAndSave(
      await packageOf({
        body: `${paragraph(BLOCK, control(40, run("Click here"), PROMPT))}${paragraph("10000002", control(41, run("None"), PROMPT, { xpath: "/p:deal/p:note" }))}`,
        store: `<deal xmlns="urn:contract"><party/><note/></deal>`,
      }),
      [typing({ from: 0, to: 10, text: "None", inside })],
    );
    expect(saved.store).toBe(
      `<deal xmlns="urn:contract"><party>None</party><note/></deal>`,
    );
    expect(saved.body.split("showingPlcHdr")).toHaveLength(2);
  });

  test.each([
    ["first below the second", BLOCK, "10000003"],
    ["second above the first", "10000002", BLOCK],
  ])(
    "without an id dragged (%s) leaves the later edit standing",
    async (_, from, to) => {
      const line = `${run("L")}${control(undefined, run("alpha beta"))}${run("R")}`;
      const session = await openSession(
        await packageOf({
          body: `${paragraph(BLOCK, line)}${paragraph("10000002", line)}${paragraph("10000003", run("Z"))}`,
        }),
      );
      session.edit(typing({ from: 3, text: "N" }));
      session.edit(typing({ from: 3, text: "M", blockId: "10000002" }));
      const dragged = session
        .document()
        .package.document.content.find(
          (block) => block.type === "paragraph" && block.paraId === from,
        );
      if (dragged?.type !== "paragraph") return panic("Expected a paragraph.");
      session.edit({
        type: "moveFragment",
        from: at(0, from),
        to: at(13, from),
        target: at(0, to),
        paragraphs: [structuredClone(dragged)],
        openStart: 1,
        openEnd: 1,
      });
      expect((await session.save()).value).toBe("alMpha beta");
    },
  );

  test("removed after an edit leaves its value to the others", async () => {
    const saved = await editAndSave(await packageWith(run("alpha beta")), [
      typing({ from: 3, text: "N" }),
      typing({ from: 0, to: 13, text: "" }),
    ]);
    expect([saved.value, saved.text]).toEqual([
      "alNpha beta",
      ["", "alNpha beta"],
    ]);
  });

  test("cut after an edit keeps its value when pasting it back is undone", async () => {
    const saved = await editAndSave(
      await packageOf({
        body: `${paragraph(BLOCK, `${run("L")}${control(40, run("alpha beta"))}${run("R")}`)}${paragraph("10000002", control(41, run("alpha beta")))}${paragraph("10000003", run("Z"))}`,
      }),
      [
        typing({ from: 1, to: 11, text: "" }),
        pasteControl,
        typing({ from: 2, text: "N", blockId: "10000003" }),
        typing({ from: 0, to: 11, text: "", blockId: "10000003" }),
        pasteControl,
        "undo",
      ],
    );
    expect([saved.value, saved.text]).toEqual([
      "alNpha beta",
      ["LR", "alNpha beta", "Z"],
    ]);
  });

  test("without an id writes its store, whichever of two in a line it is", async () => {
    const line = `${control(undefined, run("one"))}${run("-")}${control(undefined, run("one"))}`;
    const source = await packageOf({
      body: `${paragraph(BLOCK, line)}${paragraph("10000002", control(undefined, run("one")))}`,
      store: `<deal xmlns="urn:contract"><party>one</party></deal>`,
    });
    const edited = await editAndSave(source, [typing({ from: 5, text: "N" })]);
    expect([edited.value, edited.text]).toEqual([
      "oNne",
      ["oNne-oNne", "oNne"],
    ]);
    const removed = await editAndSave(source, [
      typing({ from: 1, text: "N" }),
      typing({ from: 0, to: 5, text: "" }),
    ]);
    expect([removed.value, removed.text]).toEqual(["oNne", ["oNne", "oNne"]]);
  });

  test("with a pending change keeps it beside another's new value", async () => {
    const pending = `${run("alpha ")}<w:del w:id="8" w:author="A"><w:r><w:delText>old</w:delText></w:r></w:del><w:ins w:id="7" w:author="A">${run("beta")}</w:ins>`;
    const source = await packageOf({
      body: `${paragraph(BLOCK, control(40, run("alpha beta")))}${paragraph("10000002", control(41, pending))}`,
    });
    const saved = await editAndSave(source, [typing({ from: 2, text: "N" })]);
    expect(saved.value).toBe("alNpha beta");
    expect(saved.body).toContain(pending);
    expect(boundDiagnostics(saved)).toEqual(["boundControlUnmatched"]);
  });

  test.each(["footnote", "endnote"] as const)(
    "in a %s is filled on open, writes its store and follows it",
    async (kind) => {
      const note = { kind, id: 1 } as const;
      const parts = {
        body: paragraph(
          BLOCK,
          `${control(40, run("alpha beta"))}<w:r><w:${kind}Reference w:id="1"/></w:r>`,
        ),
        notes: {
          kind,
          content: paragraph("20000001", control(41, run("stale"))),
        },
      };
      const source = await packageOf(parts);
      const inBody = await editAndSave(source, [
        typing({ from: 2, text: "N" }),
      ]);
      expect(inBody.value).toBe("alNpha beta");
      expect(inBody.notes).toContain("alNpha beta");
      const inNote = await editAndSave(
        source,
        [
          {
            type: "replaceText",
            from: { story: note, blockId: "20000001", offset: 2 },
            to: { story: note, blockId: "20000001", offset: 2 },
            text: "M",
          },
        ],
        note,
      );
      expect(inNote.value).toBe("alMpha beta");
      expect(inNote.body).toContain("alMpha beta");
    },
  );

  test("names elements and attributes in any script", async () => {
    const source = await packageOf({
      body: `${paragraph(BLOCK, control(40, run("aa"), "", { xpath: "/p:smlouva/p:částka" }))}${paragraph("10000002", control(41, run("bb"), "", { xpath: "/p:smlouva/p:částka/@měna" }))}`,
      store: `<smlouva xmlns="urn:contract"><částka měna="bb">aa</částka></smlouva>`,
    });
    const saved = await editAndSave(source, [
      typing({ from: 1, text: "1" }),
      typing({ from: 1, text: "2", blockId: "10000002" }),
    ]);
    expect(saved.store).toBe(
      `<smlouva xmlns="urn:contract"><částka měna="b2b">a1a</částka></smlouva>`,
    );
  });

  const table = (row: string) =>
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row}</w:tbl>${paragraph("10000002", control(41, run("alpha beta")))}`;
  const cell = (id: string, text: string) =>
    `<w:tc><w:tcPr/>${paragraph(id, run(text))}</w:tc>`;

  test("around a table cell is filled on open, writes its store and follows it", async () => {
    const source = await packageOf({
      body: table(
        `<w:tr>${control(40, cell(BLOCK, "stale"))}${cell("10000003", "x")}</w:tr>`,
      ),
    });
    const edited = await editAndSave(source, [typing({ from: 2, text: "N" })]);
    expect([edited.value, edited.text]).toEqual([
      "alNpha beta",
      ["alNpha beta", "x", "alNpha beta"],
    ]);
    const twin = await editAndSave(source, [
      typing({ from: 2, text: "M", blockId: "10000002" }),
    ]);
    expect(twin.text).toEqual(["alMpha beta", "x", "alMpha beta"]);
  });

  test.each([
    [
      "around a table row",
      table(
        control(
          40,
          `<w:tr>${cell(BLOCK, "alpha beta")}${cell("10000003", "x")}</w:tr>`,
        ),
      ),
    ],
    [
      "around several table cells",
      table(
        `<w:tr>${control(40, `${cell(BLOCK, "alpha beta")}${cell("10000003", "x")}`)}</w:tr>`,
      ),
    ],
    [
      "on a path that picks by value",
      paragraph(
        BLOCK,
        control(40, run("alpha beta"), "", {
          xpath: "/p:deal/p:party[.='alpha beta']",
        }),
      ),
    ],
    [
      "that is a drop-down list",
      paragraph(
        BLOCK,
        control(40, run("alpha beta"), "", { kind: "<w:dropDownList/>" }),
      ),
    ],
  ])("%s writes nothing and says so", async (_, body) => {
    const source = await packageOf({ body });
    const saved = await editAndSave(source, [typing({ from: 2, text: "N" })]);
    expect(saved.value).toBe("alpha beta");
    expect(saved.text[0]).toBe("alNpha beta");
    expect(boundDiagnostics(saved)).toEqual(["boundControlUnwritten"]);
  });

  const stale = (id: string, properties = "") =>
    `<w:tc><w:tcPr>${properties}</w:tcPr>${paragraph(id, control(40, run("stale")))}</w:tc>`;
  const change = (name: string) => `<w:${name} w:id="9" w:author="A"/>`;
  const tracked = [
    ["row insertion", `<w:trPr>${change("ins")}</w:trPr>${stale(BLOCK)}`],
    ["row deletion", `<w:trPr>${change("del")}</w:trPr>${stale(BLOCK)}`],
    ["cell insertion", stale(BLOCK, change("cellIns"))],
    ["cell deletion", stale(BLOCK, change("cellDel"))],
    [
      "cell insertion it is around",
      control(
        40,
        `<w:tc><w:tcPr>${change("cellIns")}</w:tcPr>${paragraph(BLOCK, run("stale"))}</w:tc>`,
      ),
    ],
    [
      "cell deletion it is around",
      control(
        40,
        `<w:tc><w:tcPr>${change("cellDel")}</w:tcPr>${paragraph(BLOCK, run("stale"))}</w:tc>`,
      ),
    ],
  ] as const;

  test.each(tracked)(
    "in a tracked %s keeps its text beside another's new value",
    async (name, cells) => {
      const source = await packageOf({
        body: table(`<w:tr>${cells}${cell("10000003", "x")}</w:tr>`),
      });
      expect((await readBack(source)).text).toContain("stale");
      const saved = await editAndSave(source, [
        typing({ from: 2, text: "N", blockId: "10000002" }),
      ]);
      expect(saved.value).toBe("alNpha beta");
      expect(saved.text).toEqual(["stale", "x", "alNpha beta"]);
      // One in a deletion is gone once the deletion is made.
      expect(boundDiagnostics(saved)).toEqual(
        name.includes("deletion") ? [] : ["boundControlUnmatched"],
      );
    },
  );

  const wrapped = (name: string) =>
    `<w:${name} w:id="9" w:author="A">${control(40, run("stale"))}</w:${name}>`;

  test.each([
    ["insertion", "ins", "acceptAll"],
    ["move here", "moveTo", "acceptAll"],
    ["deletion", "del", "rejectAll"],
    ["move away", "moveFrom", "rejectAll"],
  ] as const)(
    "that a judged %s leaves standing takes the value of its store",
    async (_, name, judge) => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await packageOf({
          body: `${paragraph(BLOCK, wrapped(name))}${paragraph("10000003", run("Z"))}`,
        }),
      );
      reviewer[judge]();
      const saved = await readBack(await reviewer.toBuffer());
      expect([saved.value, saved.text]).toEqual([
        "alpha beta",
        ["alpha beta", "Z"],
      ]);
    },
  );

  const pasted = (opened: Document, id: string): EditorIntent => {
    const intent = pasteControl;
    if (typeof intent !== "function") return panic("Expected a paste.");
    const made = intent(opened);
    return made.type === "replaceFragment"
      ? { ...made, from: at(0, id), to: at(0, id) }
      : made;
  };

  /** Makes the edits on a fork and takes them over as one commit. */
  const takeOver = async (source: ArrayBuffer, edits: readonly Edit[]) => {
    const session = createCanonicalSession(
      await parseDocx(source, { preloadFonts: false }),
    ).unwrap();
    const fork = session.fork().unwrap();
    const batches: (readonly DocumentOp[])[] = [];
    fork.onCommitted((committed) => {
      for (const { ops } of committed.batches) batches.push(ops);
    });
    const opened = readModel(session.document);
    for (const edit of edits) {
      const state = EditorState.create({ schema, doc: fork.projection.doc });
      publishCanonicalProjection({
        session: fork,
        state,
        commit: (edit === "undo"
          ? fork.prepareUndo(state, "main")
          : fork.prepareIntent(
              state,
              typeof edit === "function" ? edit(opened) : edit,
            )
        ).unwrap(),
      }).unwrap();
    }
    const state = EditorState.create({ schema, doc: session.projection.doc });
    const replay = spyOn(DEFAULT_CANONICAL_MUTATION_OPS, "applyClientBatches");
    try {
      publishCanonicalProjection({
        session,
        state,
        commit: session.prepareBatches(state, batches).unwrap(),
      }).unwrap();
      return { fork, session, replayed: replay.mock.calls.length };
    } finally {
      replay.mockRestore();
    }
  };

  const beside = paragraph("10000003", run("Z"));

  test("a fork pasted, edited and removed is saved alike by the session that takes it over", async () => {
    const { fork, session } = await takeOver(
      await packageOf({
        body: `${paragraph(BLOCK, control(40, run("alpha beta")))}${beside}`,
      }),
      [
        (opened) => pasted(opened, "10000003"),
        typing({ from: 2, text: "N", blockId: "10000003" }),
        typing({ from: 0, to: 11, text: "", blockId: "10000003" }),
      ],
    );
    const values = await Promise.all(
      [fork, session].map(async (each) => {
        const { buffer } = await serializeCanonicalSave({
          snapshot: each.captureSaveSnapshot(),
        });
        return (await readBack(buffer)).value;
      }),
    );
    expect(values).toEqual(["alNpha beta", "alNpha beta"]);
  });

  test.each([
    ["it reaches are applied again but the last", BLOCK, 1],
    ["elsewhere are applied once", "10000003", 0],
  ])("a fork's edits %s", async (_, blockId, expected) => {
    const { replayed } = await takeOver(
      await packageOf({
        body: `${paragraph(BLOCK, control(40, run("alpha beta")))}${beside}`,
      }),
      [
        typing({ from: 1, text: "N", blockId }),
        typing({ from: 1, text: "M", blockId }),
      ],
    );
    expect(replayed).toBe(expected);
  });

  /** A control opening leaves as it is: the ones before it spend its work. */
  const unfilledPackage = async () => {
    const id = (index: number) => String(20_000_000 + index);
    const path = (name: string) => ({ xpath: `/p:deal/p:${name}` });
    const spent = Array.from({ length: 34 }, (_, index) =>
      paragraph(id(index), control(100 + index, run("o"), "", path("other"))),
    ).join("");
    // Opening goes through a story from its end.
    return packageOf({
      body: `${paragraph(BLOCK, control(40, run("stale")))}${paragraph("10000003", run("Z"))}${spent}`,
      store: `<deal xmlns="urn:contract"><party>alpha beta</party><other>o</other><pad>${"p".repeat(1024 * 1024)}</pad></deal>`,
    });
  };

  test.each([
    [
      "formatted",
      [
        {
          type: "formatRun",
          from: at(0),
          to: at(5),
          patch: { bold: true },
        },
      ],
    ],
    [
      "copied and deleted",
      [
        (opened) => pasted(opened, "10000003"),
        typing({ from: 0, to: 5, text: "" }),
      ],
    ],
    [
      "deleted and pasted",
      [
        typing({ from: 0, to: 5, text: "" }),
        (opened) => pasted(opened, "10000003"),
      ],
    ],
  ] satisfies [string, Edit[]][])(
    "opening left unfilled and only %s writes nothing",
    async (_, edits) => {
      const source = await unfilledPackage();
      expect((await readBack(source)).text[0]).toBe("stale");
      expect((await editAndSave(source, edits)).value).toBe("alpha beta");
    },
  );

  test("that only loses a bookmark writes nothing", async () => {
    const source = await packageWith(
      `${run("stale")}<w:bookmarkStart w:id="3" w:name="b"/><w:bookmarkEnd w:id="3"/>`,
    );
    const opened = await parseDocx(source, { preloadFonts: false });
    const without = structuredClone(opened);
    const [first] = without.package.document.content;
    const held =
      first?.type === "paragraph"
        ? first.content.find((item) => item.type === "inlineSdt")
        : undefined;
    if (held?.type !== "inlineSdt") return panic("Expected a control.");
    expect(held.content).toHaveLength(3);
    held.content = held.content.filter(({ type }) => type === "run");
    const journal = new BoundControlJournal();
    journal.record(opened, without, "opened");
    const { stores } = await saveBoundControls({
      document: without,
      changes: journal.capture() ?? panic("Expected changes."),
      source,
    });
    expect([...stores.values()]).toEqual([
      `<deal xmlns="urn:contract"><party>alpha beta</party></deal>`,
    ]);
  });
});
