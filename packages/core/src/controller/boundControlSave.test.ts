/** What a save and a reopen make of the less common edits of a bound control. */
import { panic } from "better-result";
import { describe, expect, spyOn, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import {
  type ClientChangeBatch,
  DOCUMENT_OP_SCHEMA_VERSION,
  type DocumentOp,
  type EditorIntent,
  type OpStory,
} from "@stll/docx-core/ops";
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
import { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";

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
  header?: string;
};

const packageOf = async ({
  body,
  store = `<deal xmlns="urn:contract"><party>alpha beta</party></deal>`,
  notes,
  header,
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
      `${relationship("rId1", "customXml", "../customXml/item1.xml")}${notes === undefined ? "" : relationship("rId2", `${notes.kind}s`, `${notes.kind}s.xml`)}${header === undefined ? "" : relationship("rId3", "header", "header1.xml")}`,
    ),
  );
  if (header !== undefined) {
    const types = (await zip.entry("[Content_Types].xml")?.text()) ?? "";
    zip.set(
      "[Content_Types].xml",
      types.replace(
        "</Types>",
        `<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>`,
      ),
    );
    zip.set("word/header1.xml", `<w:hdr ${namespaces}>${header}</w:hdr>`);
  }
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
    `<w:document ${namespaces}><w:body>${body}${header === undefined ? "" : `<w:sectPr xmlns:r="${OFFICE}/relationships"><w:headerReference w:type="default" r:id="rId3"/></w:sectPr>`}</w:body></w:document>`,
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
    buffer,
    value: /<party>(.*)<\/party>|<party\/>/su.exec(store)?.[1] ?? "",
    store,
    body: await partText("word/document.xml"),
    header: await partText("word/header1.xml"),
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

type Decision = { resolution: "accept" | "reject"; revisionIds: number[] };
type Edit =
  | EditorIntent
  | ((opened: Document) => EditorIntent)
  | "undo"
  | "redo"
  | Decision;

const openSession = async (source: ArrayBuffer, story: OpStory = "main") =>
  sessionOver(await parseDocx(source, { preloadFonts: false }), story);

/** A session on a document as it stands, as one from a room's snapshot. */
const sessionOver = (document: Document, story: OpStory = "main") => {
  const session = createCanonicalSession(document).unwrap();
  let state = EditorState.create({
    schema,
    doc: session.projectStory(story).unwrap().doc,
  });
  const openedDocument = readModel(session.document);
  const applyEdit = (edit: Edit) => {
    const prepare = () => {
      if (edit === "undo") return session.prepareUndo(state, story);
      if (edit === "redo") return session.prepareRedo(state, story);
      if (typeof edit === "object" && "resolution" in edit)
        return session.prepareResolve(state, edit);
      return session.prepareIntent(
        state,
        typeof edit === "function" ? edit(openedDocument) : edit,
      );
    };
    const prepared = prepare();
    ({ state } = publishCanonicalProjection({
      session,
      state,
      commit: prepared.unwrap(),
    }).unwrap());
    session.breakUndoGroup();
  };
  let edits = 0;
  return {
    session,
    edit: applyEdit,
    /** Another person's edit, made on the document as it stands. */
    fromAnother: (intent: EditorIntent) => {
      const other = session.fork().unwrap();
      const batches: ClientChangeBatch[] = [];
      other.onCommitted((committed) => {
        for (const batch of committed.batches)
          batches.push({
            ...batch,
            schema: DOCUMENT_OP_SCHEMA_VERSION,
            actor: "another",
            baseRev: edits,
            revision: edits + 1,
          });
      });
      const shown = EditorState.create({ schema, doc: other.projection.doc });
      publishCanonicalProjection({
        session: other,
        state: shown,
        commit: other.prepareIntent(shown, intent).unwrap(),
      }).unwrap();
      ({ state } = publishCanonicalProjection({
        session,
        state,
        commit: session
          .prepareRemote(state, { type: "rebased", batches })
          .unwrap(),
      }).unwrap());
      edits += 1;
    },
    suggest: (intent: EditorIntent) => {
      session.setMode({ type: "suggesting", author: "Reviewer" });
      applyEdit(intent);
      session.setMode({ type: "editing" });
    },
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

  describe("cut by a pasted suggestion the author then strikes out", () => {
    const paste: EditorIntent = {
      type: "replaceFragment",
      from: at(2),
      to: at(2),
      paragraphs: [
        {
          type: "paragraph",
          paraId: "10000009",
          content: [{ type: "run", content: [{ type: "text", text: "Q" }] }],
        },
      ],
      openStart: 1,
      openEnd: 1,
    };
    const strike = typing({ from: 1, to: 3, text: "" });
    const changeIds = (document: unknown): number[] => [
      ...new Set(
        [...JSON.stringify(document).matchAll(/"info":\{"id":(\d+)/gu)].map(
          ([, id]) => Number(id),
        ),
      ),
    ];
    const suggested = async (source: ArrayBuffer) => {
      const session = await openSession(source);
      session.suggest(paste);
      session.suggest(strike);
      const revisionIds = [
        ...JSON.stringify(session.document()).matchAll(
          /"type":"deletion","info":\{"id":(\d+)/gu,
        ),
      ].map(([, id]) => Number(id));
      return { session, revisionIds };
    };

    test.each([
      ["accept", "lpha beta"],
      ["reject", "alpha beta"],
    ] as const)("is the control it was: %s", async (resolution, value) => {
      const { session, revisionIds } = await suggested(
        await packageWith(run("alpha beta")),
      );
      session.edit({ resolution, revisionIds });
      const saved = await session.save();
      expect([saved.value, saved.text]).toEqual([value, [`L${value}R`, value]]);
      expect(boundDiagnostics(saved)).toEqual([]);
      expect(saved.body.match(/<w:dataBinding/gu)).toHaveLength(2);
    });

    test.each([
      ["past both ends of the control", 1, 13],
      ["from its start past its end", 1, 12],
    ])(
      "is the control it was where the strike goes %s",
      async (_name, from, to) => {
        const session = await openSession(await packageWith(run("alpha beta")));
        session.suggest(paste);
        session.suggest(typing({ from, to, text: "" }));
        session.edit({
          resolution: "reject",
          revisionIds: changeIds(session.document()),
        });
        const saved = await session.save();
        expect([saved.value, saved.text]).toEqual([
          "alpha beta",
          ["Lalpha betaR", "alpha beta"],
        ]);
        expect(boundDiagnostics(saved)).toEqual([]);
      },
    );

    test("leaves the value to the other control once all of it is struck and accepted", async () => {
      const session = await openSession(await packageWith(run("alpha beta")));
      session.suggest(paste);
      session.suggest(typing({ from: 1, to: 13, text: "" }));
      session.edit({
        resolution: "accept",
        revisionIds: changeIds(session.document()),
      });
      const saved = await session.save();
      expect([saved.value, saved.text.at(-1)]).toEqual([
        "alpha beta",
        "alpha beta",
      ]);
    });

    test("keeps the text of both pieces where its start was struck before", async () => {
      const session = await openSession(await packageWith(run("alpha beta")));
      session.suggest(typing({ from: 1, to: 2, text: "" }));
      const struck = changeIds(session.document());
      session.suggest(paste);
      const pasted = changeIds(session.document()).filter(
        (id) => !struck.includes(id),
      );
      session.edit({ resolution: "reject", revisionIds: struck });
      session.edit({ resolution: "accept", revisionIds: pasted });
      const saved = await session.save();
      expect(saved.text[0]).toBe("LaQlpha betaR");
      expect(boundDiagnostics(saved)).toContain("boundControlUnbound");
    });

    test("rejected is no edit: the one made last in the other control stands", async () => {
      const session = await openSession(await packageWith(run("alpha beta")));
      session.edit(typing({ from: 1, to: 2, text: "" }));
      session.suggest(paste);
      session.edit(typing({ from: 0, to: 2, text: "", blockId: "10000002" }));
      session.edit({
        resolution: "reject",
        revisionIds: changeIds(session.document()),
      });
      const saved = await session.save();
      expect([saved.value, saved.text]).toEqual([
        "pha beta",
        ["Lpha betaR", "pha beta"],
      ]);
    });

    test("replaces no value where it is the only control on the node", async () => {
      const { session } = await suggested(
        await packageOf({
          body: paragraph(
            BLOCK,
            `${run("L")}${control(40, run("alpha beta"))}${run("R")}`,
          ),
        }),
      );
      expect(boundDiagnostics(await session.save())).toEqual([]);
    });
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

  describe("filled from its store on opening", () => {
    // Spelled as no writer here would, so a rewritten one shows.
    const ABOVE = `<w:p  w14:paraId='1000000A' ><w:r ><w:t>above</w:t></w:r></w:p >`;
    const BELOW = `<w:p  w14:paraId='1000000B' ><w:r ><w:t>below</w:t></w:r></w:p >`;
    const PROPERTIES = `<w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr>`;
    const typeBelow = typing({ from: 0, text: "n", blockId: "1000000B" });
    const splitAt = (offset: number): Edit => ({
      type: "splitParagraph",
      at: at(offset),
      newBlockId: "10000004",
    });
    const pasteAt = (offset: number): Edit => ({
      type: "replaceFragment",
      from: at(offset),
      to: at(offset),
      paragraphs: ["10000005", "10000006", "10000007"].map((paraId, index) => ({
        type: "paragraph",
        paraId,
        content: [
          {
            type: "run",
            content: [{ type: "text", text: String(index + 1) }],
          },
        ],
      })),
      openStart: 0,
      openEnd: 0,
    });
    const saveBothWays = async (
      source: ArrayBuffer,
      edits: readonly Edit[],
    ) => {
      const opened = await openSession(source);
      for (const edit of edits) opened.edit(edit);
      const saved = await opened.save();
      const { buffer } = await serializeCanonicalSave({
        snapshot: opened.session.captureSaveSnapshot(),
        options: { mode: FOLIO_DOCX_SERIALIZATION_MODE.full },
      });
      const repacked = await readBack(buffer);
      expect(repacked.body).toBe(saved.body);
      expect(repacked.header).toBe(saved.header);
      expect(repacked.store).toBe(saved.store);
      expect(boundDiagnostics(saved)).toEqual([]);
      return saved;
    };

    test.each([
      ["a split before it", [splitAt(0)], ["", "alpha beta"]],
      ["a split in it", [splitAt(5)], ["alpha", " beta"]],
      ["a split after it", [splitAt(10)], ["alpha beta", ""]],
      ["paragraphs pasted before it", [pasteAt(0)], undefined],
      ["paragraphs pasted after it", [pasteAt(10)], undefined],
      [
        "a split and a merge",
        [
          splitAt(0),
          {
            type: "joinParagraphs",
            story: "main",
            blockId: "10000004",
            nextBlockId: BLOCK,
          },
        ],
        ["alpha beta"],
      ],
      ["a split taken back", [splitAt(0), "undo"], ["alpha beta"]],
      [
        "its formatting",
        [{ type: "formatRun", from: at(0), to: at(10), patch: { bold: true } }],
        ["alpha beta"],
      ],
    ] as const satisfies readonly (readonly [
      string,
      readonly Edit[],
      readonly string[] | undefined,
    ])[])("keeps that text through %s", async (_, edits, texts) => {
      const source = await packageOf({
        body: `${ABOVE}${control(40, paragraph(BLOCK, `${PROPERTIES}${run("outdated")}`))}${BELOW}`,
      });
      const saved = await saveBothWays(source, edits);
      if (texts !== undefined)
        expect(saved.text).toEqual(["above", ...texts, "below"]);
      expect(saved.text.join("")).toContain(
        texts === undefined ? "alpha beta" : texts.join(""),
      );
      expect(saved.value).toBe(saved.text.slice(1, -1).join("\n"));
      expect(saved.body).toContain(ABOVE);
      expect(saved.body).toContain(BELOW);
      expect(saved.body).toContain("<w:keepNext/>");
      expect(saved.body).toContain('<w:jc w:val="center"/>');
      // The whole document is as it was opened once its only edit is undone.
      if (edits.at(-1) !== "undo") expect(saved.body).not.toContain("outdated");
      else expect(saved.body).toBe((await readBack(source)).body);
    });

    test("is written once it was edited, with what stands around it", async () => {
      const MARKED = `<w:bookmarkStart w:id="7" w:name="here"/>${run("L")}`;
      const saved = await saveBothWays(
        await packageOf({
          body: `${ABOVE}${paragraph(BLOCK, `${PROPERTIES}${MARKED}${control(40, run("outdated"))}<w:bookmarkEnd w:id="7"/>${run("R")}`)}${BELOW}`,
        }),
        [typing({ from: 3, text: "x" }), "undo", typeBelow],
      );
      expect(saved.text).toEqual(["above", "Lalpha betaR", "nbelow"]);
      expect(saved.value).toBe("alpha beta");
      expect(saved.body).toContain(ABOVE);
      expect(saved.body).toContain("<w:keepNext/>");
      expect(saved.body).toContain('w:name="here"');
      expect(saved.body).toContain("<w:bookmarkEnd");
    });

    test("keeps the bytes of a control no edit reached", async () => {
      const held = control(40, paragraph(BLOCK, run("outdated")));
      const saved = await saveBothWays(
        await packageOf({ body: `${ABOVE}${held}${BELOW}` }),
        [typeBelow],
      );
      expect(saved.body).toContain(`${ABOVE}${held}`);
      expect(saved.text).toEqual(["above", "alpha beta", "nbelow"]);
    });

    test.each(["header", "footnote"] as const)(
      "keeps that text through a split in a %s",
      async (place) => {
        const held = control(40, paragraph(BLOCK, run("outdated")));
        const isHeader = place === "header";
        const story: OpStory = isHeader
          ? { kind: "header", rId: "rId3" }
          : { kind: "footnote", id: 1 };
        const source = await packageOf({
          body: isHeader
            ? ABOVE
            : `<w:p w14:paraId="1000000A"><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`,
          ...(isHeader
            ? { header: `${held}${BELOW}` }
            : { notes: { kind: place, content: `${held}${BELOW}` } }),
        });
        const saved = await editAndSave(
          source,
          [
            {
              type: "splitParagraph",
              at: { story, blockId: BLOCK, offset: 0 },
              newBlockId: "10000004",
            },
          ],
          story,
        );
        const part = isHeader ? saved.header : saved.notes;
        expect(part).toContain("alpha beta");
        expect(part).not.toContain("outdated");
        // A note whose paragraphs changed in number is written whole.
        if (isHeader) expect(part).toContain(BELOW);
        expect(saved.value).toBe("\nalpha beta");
      },
    );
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
  const takeOver = async (
    source: ArrayBuffer,
    edits: readonly Exclude<Edit, Decision | "redo">[],
  ) => {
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

/**
 * A suggestion states nothing: the value controls share is what stands with
 * every suggestion rejected, and accepting one is the edit.
 */
describe("a suggestion in a bound control", () => {
  const TWIN = "10000002";
  const THIRD = "10000003";
  const store = (value: string) =>
    `<deal xmlns="urn:contract"><party>${value}</party></deal>`;
  const change = (name: "ins" | "del", id: number, text: string) =>
    `<w:${name} w:id="${String(id)}" w:author="A">${name === "del" ? `<w:r><w:delText>${text}</w:delText></w:r>` : run(text)}</w:${name}>`;
  const REPLACEMENT = `${change("del", 7, "old")}${change("ins", 8, "new")}`;
  const DELETION = 7;
  const INSERTION = 8;
  const SECOND = `${change("del", 17, "old")}${change("ins", 18, "other")}`;

  type Values = {
    first?: string;
    twin?: string;
    third?: string;
    value?: string;
  };
  /** Three controls on one node, of which `first` holds a suggestion. */
  const threeControls = ({
    first = REPLACEMENT,
    twin = run("old"),
    third = run("old"),
    value = "old",
  }: Values = {}) =>
    packageOf({
      body: `${paragraph(BLOCK, control(40, first))}${paragraph(TWIN, control(41, twin))}${paragraph(THIRD, control(42, third))}`,
      store: store(value),
    });
  const accept = (...revisionIds: number[]): Decision => ({
    resolution: "accept",
    revisionIds,
  });
  const reject = (...revisionIds: number[]): Decision => ({
    resolution: "reject",
    revisionIds,
  });
  const inside = { start: true, end: true } as const;
  const typeOver = (text: string, blockId: string, length = 3) =>
    typing({ from: 0, to: length, text, blockId, inside });
  const outcome = (saved: Awaited<ReturnType<typeof editAndSave>>) => ({
    value: saved.value,
    text: saved.text,
    reports: boundDiagnostics(saved),
  });
  const agreed = (value: string, reports: string[] = []) => ({
    value,
    text: [value, value, value],
    reports,
  });

  test("changes neither the store nor the twins until it is accepted", async () => {
    const session = await openSession(
      await threeControls({ first: run("old") }),
    );
    session.suggest(typeOver("new", BLOCK));
    const pending = await session.save();
    expect(outcome(pending)).toEqual({
      value: "old",
      text: ["new", "old", "old"],
      reports: [],
    });
    expect(pending.body).toContain("<w:delText");
    // Another program that opens the saved file sees the suggestion whole.
    for (const [decide, value] of [
      ["acceptAll", "new"],
      ["rejectAll", "old"],
    ] as const) {
      const reviewer = await FolioDocxReviewer.fromBuffer(pending.buffer);
      reviewer[decide]();
      const saved = await readBack(await reviewer.toBuffer());
      expect([saved.value, saved.text]).toEqual([value, [value, value, value]]);
    }
  });

  test("accepted after a twin was typed in replaces that value and says so", async () => {
    const session = await openSession(await threeControls());
    session.edit(typeOver("typed", TWIN));
    expect(outcome(await session.save())).toEqual({
      value: "typed",
      text: ["new", "typed", "typed"],
      reports: ["boundControlUnmatched"],
    });
    session.edit(accept(DELETION, INSERTION));
    expect(outcome(await session.save())).toEqual(
      agreed("new", ["boundControlReplaced"]),
    );
  });

  test("rejected after a twin was typed in leaves the typed value", async () => {
    expect(
      outcome(
        await editAndSave(await threeControls(), [
          typeOver("typed", TWIN),
          reject(DELETION, INSERTION),
        ]),
      ),
    ).toEqual(agreed("typed"));
  });

  test("a value typed in a twin after it was accepted is the later one", async () => {
    expect(
      outcome(
        await editAndSave(await threeControls(), [
          accept(DELETION, INSERTION),
          typeOver("typed", TWIN),
        ]),
      ),
    ).toEqual(agreed("typed"));
  });

  test.each([
    [
      "the first",
      [accept(7, 8)],
      "new",
      ["new", "other", "new"],
      ["boundControlUnmatched"],
    ],
    [
      "the second",
      [accept(17, 18)],
      "other",
      ["new", "other", "other"],
      ["boundControlUnmatched"],
    ],
    [
      "the first, then the second",
      [accept(7, 8), accept(17, 18)],
      "other",
      ["other", "other", "other"],
      ["boundControlReplaced"],
    ],
    [
      "the second, then the first",
      [accept(17, 18), accept(7, 8)],
      "new",
      ["new", "new", "new"],
      ["boundControlReplaced"],
    ],
    [
      "the first, the second rejected",
      [accept(7, 8), reject(17, 18)],
      "new",
      ["new", "new", "new"],
      [],
    ],
    [
      "the first once the second is rejected",
      [reject(17, 18), accept(7, 8)],
      "new",
      ["new", "new", "new"],
      [],
    ],
    ["none", [reject(7, 8), reject(17, 18)], "old", ["old", "old", "old"], []],
  ] satisfies [string, Decision[], string, string[], string[]][])(
    "in two twins, accepting %s",
    async (_, decisions, value, text, reports) => {
      expect(
        outcome(
          await editAndSave(await threeControls({ twin: SECOND }), decisions),
        ),
      ).toEqual({ value, text, reports });
    },
  );

  test.each([
    // The insertion still pending is no part of the value yet.
    ["deletion", [accept(DELETION)], "", ["new", "", ""]],
    ["insertion", [accept(INSERTION)], "oldnew", ["new", "oldnew", "oldnew"]],
    // The control stays, and holds nothing.
    [
      "deletion, the insertion rejected after it",
      [accept(DELETION), reject(INSERTION)],
      "",
      ["", "", ""],
    ],
    // The control goes with its text, so the others keep the value.
    [
      "deletion, the insertion rejected before it",
      [reject(INSERTION), accept(DELETION)],
      "old",
      ["", "old", "old"],
    ],
    [
      "insertion, the deletion rejected",
      [accept(INSERTION), reject(DELETION)],
      "oldnew",
      ["oldnew", "oldnew", "oldnew"],
    ],
  ] satisfies [string, Decision[], string, string[]][])(
    "of which only the %s is accepted states what then stands",
    async (_, decisions, value, text) => {
      expect(
        outcome(await editAndSave(await threeControls(), decisions)),
      ).toEqual({ value, text, reports: [] });
    },
  );

  test("undo and redo of accepting it take the store and the twins along", async () => {
    const session = await openSession(await threeControls());
    const pending = { value: "old", text: ["new", "old", "old"], reports: [] };
    session.edit(accept(DELETION, INSERTION));
    expect(outcome(await session.save())).toEqual(agreed("new"));
    session.edit("undo");
    expect(outcome(await session.save())).toEqual(pending);
    session.edit("redo");
    expect(outcome(await session.save())).toEqual(agreed("new"));
    session.edit("undo");
    session.edit(reject(DELETION, INSERTION));
    expect(outcome(await session.save())).toEqual(agreed("old"));
  });

  test.each([
    [
      "the store and the twins",
      { value: "new", twin: run("new"), third: run("new") },
    ],
    // Opening shows the store's value in every control that holds none.
    ["the store only", { value: "new" }],
    ["a twin only", { twin: run("new") }],
  ] satisfies [string, Values][])(
    "that arrives already taken into %s stays so until it is judged",
    async (_, values) => {
      const source = await threeControls(values);
      const value = "value" in values ? values.value : "old";
      const zip = await ZipArchive.read(source);
      const untouched = await editAndSave(source, []);
      expect(outcome(untouched)).toEqual({
        value,
        text: ["new", value, value],
        reports: [],
      });
      expect(untouched.store).toBe(
        (await zip.entry("customXml/item1.xml")?.text()) ?? "",
      );
      expect(untouched.body).toContain(REPLACEMENT);
      const elsewhere = await editAndSave(source, [
        reject(DELETION, INSERTION),
      ]);
      expect(outcome(elsewhere)).toEqual(agreed("old"));
      expect(
        outcome(await editAndSave(source, [accept(DELETION, INSERTION)])),
      ).toEqual(agreed("new"));
    },
  );

  // Suggesting over all the text of a control without an id deletes the control
  // and inserts another.
  describe.each(["stated", "missing"] as const)(
    "over all of a control, its id %s",
    (id) => {
      const opened = async () =>
        openSession(
          await packageOf({
            body: `${paragraph(BLOCK, `${run("L")}${control(id === "stated" ? 40 : undefined, run("old"))}${run("R")}`)}${paragraph(TWIN, control(41, run("old")))}`,
            store: store("old"),
          }),
        );
      type Session = Awaited<ReturnType<typeof openSession>>;
      const over = (text: string, length = 3) =>
        typing({ from: 1, to: 1 + length, text, inside });
      const decide = (
        { session, edit }: Session,
        resolution: Decision["resolution"],
      ) => {
        const ids = new Set<number>();
        JSON.stringify(readModel(session.document), (key, value: unknown) => {
          if (
            key === "info" &&
            typeof value === "object" &&
            value !== null &&
            "id" in value &&
            typeof value.id === "number"
          )
            ids.add(value.id);
          return value;
        });
        edit({ resolution, revisionIds: [...ids] });
      };

      test("counts from when it is accepted", async () => {
        const session = await opened();
        session.suggest(over("new"));
        session.edit(typeOver("typed", TWIN));
        decide(session, "accept");
        expect(outcome(await session.save())).toEqual({
          value: "new",
          text: ["LnewR", "new"],
          reports: ["boundControlReplaced"],
        });
      });

      test("leaves the value an earlier rejection restored", async () => {
        const session = await openSession(
          await packageOf({
            body: `${paragraph(BLOCK, `${run("L")}${control(id === "stated" ? 40 : undefined, REPLACEMENT)}${run("R")}`)}${paragraph(TWIN, control(41, run("new")))}`,
            store: store("new"),
          }),
        );
        decide(session, "reject");
        const restored = (own: string) => ({
          value: "old",
          text: [`L${own}R`, "old"],
          reports: [],
        });
        expect(outcome(await session.save())).toEqual(restored("old"));
        session.suggest(over("next"));
        expect(outcome(await session.save())).toEqual(restored("next"));
        decide(session, "reject");
        expect(outcome(await session.save())).toEqual(restored("old"));
      });

      test("leaves the value typed there before until it is accepted", async () => {
        const session = await opened();
        session.edit(over("first"));
        session.suggest(over("new", 5));
        expect(outcome(await session.save())).toEqual({
          value: "first",
          text: ["LnewR", "first"],
          reports: [],
        });
        session.edit(typeOver("typed", TWIN));
        decide(session, "reject");
        expect(outcome(await session.save())).toEqual({
          value: "typed",
          text: ["LtypedR", "typed"],
          reports: [],
        });
      });
    },
  );

  const TAKEN = { value: "new", twin: run("new"), third: run("new") };
  const removeFirst = typing({ from: 0, to: 3, text: "" });

  test("rejected keeps its restoration when the control is then removed", async () => {
    const session = await openSession(await threeControls(TAKEN));
    session.edit(reject(DELETION, INSERTION));
    session.edit(removeFirst);
    const removed = { value: "old", text: ["", "old", "old"], reports: [] };
    expect(outcome(await session.save())).toEqual(removed);
    session.edit("undo");
    expect(outcome(await session.save())).toEqual(agreed("old"));
    session.edit("undo");
    session.edit("redo");
    session.edit("redo");
    expect(outcome(await session.save())).toEqual(removed);
  });

  test("a value typed in a twin stands when a rejected control is removed before it", async () => {
    const outcomeOf = async (edits: Edit[]) =>
      outcome(await editAndSave(await threeControls(TAKEN), edits));
    expect(
      await outcomeOf([
        reject(DELETION, INSERTION),
        removeFirst,
        typeOver("typed", TWIN),
      ]),
    ).toEqual({ value: "typed", text: ["", "typed", "typed"], reports: [] });
  });

  test("no one judged writes nothing when its control is removed", async () => {
    const saved = await editAndSave(await threeControls(TAKEN), [
      typing({ from: 0, to: 6, text: "" }),
    ]);
    expect(outcome(saved)).toEqual({
      value: "new",
      text: ["", "new", "new"],
      reports: [],
    });
  });

  test("accepted with the value typed last replaces nothing", async () => {
    expect(
      outcome(
        await editAndSave(await threeControls(), [
          typeOver("red", TWIN),
          typeOver("new", THIRD),
          accept(DELETION, INSERTION),
        ]),
      ),
    ).toEqual(agreed("new"));
  });

  describe("of a paragraph break", () => {
    const BREAK = 9;
    const CUT = 10;
    /** A control of two paragraphs, the break between them a suggestion. */
    const lines = (text: string) =>
      text
        .split("\n")
        .map((line) => run(line))
        .join("<w:r><w:br/></w:r>");
    const twoParagraphs = (
      kind: "ins" | "del",
      value: string,
      second = run("B"),
    ) =>
      packageOf({
        body: `${control(40, `${paragraph(BLOCK, `<w:pPr><w:rPr><w:${kind} w:id="${String(BREAK)}" w:author="A"/></w:rPr></w:pPr>${run("A")}`)}${paragraph("10000004", second)}`)}${paragraph(TWIN, control(41, lines(value)))}${paragraph(THIRD, control(42, lines(value)))}`,
        store: store(value),
      });
    const both = (value: string) => [value, value];

    test.each([
      ["inserted, no one judged", "ins", "AB", [], "AB", ["A", "B"]],
      ["inserted, accepted", "ins", "AB", [accept(BREAK)], "A\nB", ["A", "B"]],
      ["inserted, rejected", "ins", "AB", [reject(BREAK)], "AB", ["AB"]],
      ["deleted, no one judged", "del", "A\nB", [], "A\nB", ["A", "B"]],
      ["deleted, accepted", "del", "A\nB", [accept(BREAK)], "AB", ["AB"]],
      ["deleted, rejected", "del", "A\nB", [reject(BREAK)], "A\nB", ["A", "B"]],
      // The file arrived with the suggestion taken into the property.
      ["inserted, already taken", "ins", "A\nB", [], "A\nB", ["A", "B"]],
      [
        "inserted, already taken, rejected",
        "ins",
        "A\nB",
        [reject(BREAK)],
        "AB",
        ["AB"],
      ],
      ["deleted, already taken", "del", "AB", [], "AB", ["A", "B"]],
      [
        "deleted, already taken, rejected",
        "del",
        "AB",
        [reject(BREAK)],
        "A\nB",
        ["A", "B"],
      ],
    ] satisfies [
      string,
      "ins" | "del",
      string,
      Decision[],
      string,
      string[],
    ][])("%s", async (_, kind, held, decisions, value, own) => {
      expect(
        outcome(await editAndSave(await twoParagraphs(kind, held), decisions)),
      ).toEqual({ value, text: [...own, ...both(value)], reports: [] });
    });

    test.each([
      ["inserted", "ins", "ABZ", "AB", "A\nB", ["A", "B"]],
      ["deleted", "del", "A\nBZ", "A\nB", "AB", ["AB"]],
    ] satisfies [string, "ins" | "del", string, string, string, string[]][])(
      "%s and pending beside an accepted deletion counts as it stood",
      async (_, kind, held, value, then, own) => {
        const session = await openSession(
          await twoParagraphs(
            kind,
            held,
            `${run("B")}${change("del", CUT, "Z")}`,
          ),
        );
        session.edit(accept(CUT));
        const pending = await session.save();
        expect(outcome(pending)).toEqual({
          value,
          text: ["A", "B", ...both(value)],
          reports: [],
        });
        expect(pending.body).toContain(`<w:${kind} w:id="${String(BREAK)}"`);
        session.edit(accept(BREAK));
        expect(outcome(await session.save())).toEqual({
          value: then,
          text: [...own, ...both(then)],
          reports: [],
        });
      },
    );

    test.each([
      ["inserted", "ins", "AB", "A\nB", ["A", "B"]],
      ["deleted", "del", "A\nB", "AB", ["AB"]],
    ] satisfies [string, "ins" | "del", string, string, string[]][])(
      "%s and accepted after a twin was typed in says it replaced that",
      async (_, kind, held, value, own) => {
        expect(
          outcome(
            await editAndSave(await twoParagraphs(kind, held), [
              typeOver("typed", TWIN, held.length),
              accept(BREAK),
            ]),
          ),
        ).toEqual({
          value,
          text: [...own, ...both(value)],
          reports: ["boundControlReplaced"],
        });
      },
    );

    test("inserted and then deleted is no break either way", async () => {
      const source = await packageOf({
        body: `${control(40, `${paragraph(BLOCK, `<w:pPr><w:rPr><w:ins w:id="9" w:author="A"/><w:del w:id="10" w:author="B"/></w:rPr></w:pPr>${run("A")}`)}${paragraph("10000004", run("B"))}`)}${paragraph(TWIN, control(41, run("AB")))}`,
        store: store("AB"),
      });
      for (const decision of [accept(BREAK, CUT), reject(BREAK, CUT)])
        expect(outcome(await editAndSave(source, [decision]))).toEqual({
          value: "AB",
          text: ["AB", "AB"],
          reports: [],
        });
      expect(outcome(await editAndSave(source, [accept(BREAK)]))).toEqual({
        value: "A\nB",
        text: ["A", "B", "A\nB"],
        reports: [],
      });
    });

    test("made and accepted in the editor follows the same rule", async () => {
      const session = await openSession(
        await packageOf({
          body: `${control(40, paragraph(BLOCK, run("AB")))}${paragraph(TWIN, control(41, run("AB")))}`,
          store: store("AB"),
        }),
      );
      session.suggest({
        type: "splitParagraph",
        at: at(1),
        newBlockId: "10000004",
      });
      expect(outcome(await session.save())).toEqual({
        value: "AB",
        text: ["A", "B", "AB"],
        reports: [],
      });
      const [block] = session.document().package.document.content;
      const breaks =
        block?.type === "blockSdt"
          ? block.content.flatMap((held) =>
              held.type === "paragraph" ? (held.pPrMark?.info.id ?? []) : [],
            )
          : [];
      session.edit(accept(...breaks));
      expect(outcome(await session.save())).toEqual({
        value: "A\nB",
        text: ["A", "B", "A\nB"],
        reports: [],
      });
    });
  });

  test("accepted elsewhere in one control only gives way to the store on opening", async () => {
    const source = await threeControls({ first: run("new") });
    expect(outcome(await editAndSave(source, []))).toEqual(agreed("old"));
    expect((await readBack(source)).text).toEqual(["old", "old", "old"]);
  });

  test("is accepted alike by the editor, the reviewer and another in the room", async () => {
    const source = await threeControls();
    const editor = await openSession(source);
    const room = await openSession(source);
    editor.session.onCommitted((committed) => {
      const state = EditorState.create({
        schema,
        doc: room.session.projection.doc,
      });
      publishCanonicalProjection({
        session: room.session,
        state,
        commit: room.session
          .prepareRemote(state, {
            type: "rebased",
            batches: committed.batches.map((batch, index) => ({
              ...batch,
              schema: DOCUMENT_OP_SCHEMA_VERSION,
              actor: "another",
              baseRev: index,
              revision: index + 1,
            })),
          })
          .unwrap(),
      }).unwrap();
    });
    editor.edit(accept(DELETION, INSERTION));
    const reviewer = await FolioDocxReviewer.fromBuffer(source);
    expect(reviewer.acceptChange(DELETION)).toBe(true);
    expect(reviewer.acceptChange(INSERTION)).toBe(true);
    const files = [
      await editor.save(),
      await room.save(),
      await readBack(await reviewer.toBuffer()),
    ];
    for (const { value, text, store: part, body } of files) {
      expect({ value, text }).toEqual({
        value: "new",
        text: ["new", "new", "new"],
      });
      expect([part, body]).toEqual([
        files[0]?.store ?? "",
        files[0]?.body ?? "",
      ]);
    }
  });

  test("of formatting states nothing, accepted or not", async () => {
    const session = await openSession(
      await threeControls({ first: run("old") }),
    );
    session.suggest({
      type: "formatRun",
      from: at(0),
      to: at(3),
      patch: { bold: true },
    });
    const pending = await session.save();
    expect(pending.body).toContain("<w:rPrChange");
    expect(outcome(pending)).toEqual(agreed("old"));
    const reviewer = await FolioDocxReviewer.fromBuffer(pending.buffer);
    reviewer.acceptAll();
    const saved = await readBack(await reviewer.toBuffer());
    expect([saved.value, saved.text]).toEqual(["old", ["old", "old", "old"]]);
  });

  const moved = (name: "moveFrom" | "moveTo", content: string) =>
    `<w:${name} w:id="${name === "moveFrom" ? "7" : "8"}" w:author="A">${content}</w:${name}>`;

  test.each([
    ["out of it", moved("moveFrom", run("old")), "", "", "old"],
    [
      "into it",
      `${run("old")}${moved("moveTo", run("new"))}`,
      "oldnew",
      "oldnew",
      "old",
    ],
  ])(
    "that moves text %s is stated once accepted",
    async (_, first, shown, accepted, rejected) => {
      const source = await threeControls({ first });
      const pending = await editAndSave(source, []);
      expect([pending.value, pending.text]).toEqual([
        "old",
        [shown, "old", "old"],
      ]);
      for (const [decide, value] of [
        ["acceptAll", accepted],
        ["rejectAll", rejected],
      ] as const) {
        const reviewer = await FolioDocxReviewer.fromBuffer(source);
        reviewer[decide]();
        const saved = await readBack(await reviewer.toBuffer());
        // Moved out whole, it leaves the value to the others.
        const isGone = value === "";
        expect([saved.value, saved.text]).toEqual([
          isGone ? "old" : value,
          isGone ? ["", "old", "old"] : [value, value, value],
        ]);
      }
    },
  );

  test.each(["footnote", "endnote"] as const)(
    "in a %s follows the same rule",
    async (kind) => {
      const source = await packageOf({
        body: paragraph(
          BLOCK,
          `${control(40, run("old"))}<w:r><w:${kind}Reference w:id="1"/></w:r>`,
        ),
        notes: {
          kind,
          content: paragraph("20000001", control(41, REPLACEMENT)),
        },
        store: store("old"),
      });
      for (const [decide, value] of [
        [undefined, "old"],
        ["acceptAll", "new"],
        ["rejectAll", "old"],
      ] as const) {
        const reviewer = await FolioDocxReviewer.fromBuffer(source);
        if (decide !== undefined) reviewer[decide]();
        const saved = await readBack(await reviewer.toBuffer());
        expect(saved.value).toBe(value);
        expect(saved.text[0]?.startsWith(value)).toBe(true);
        expect(saved.notes).toContain(decide === undefined ? "new" : value);
      }
    },
  );

  test("in a header follows the same rule", async () => {
    const source = await packageOf({
      body: paragraph(BLOCK, control(40, run("old"))),
      header: paragraph("30000001", control(41, REPLACEMENT)),
      store: store("old"),
    });
    for (const [decide, value] of [
      ["acceptAll", "new"],
      ["rejectAll", "old"],
    ] as const) {
      const reviewer = await FolioDocxReviewer.fromBuffer(source);
      const untouched = await readBack(await reviewer.toBuffer());
      expect([untouched.value, untouched.text]).toEqual(["old", ["old"]]);
      expect(untouched.header).toContain(REPLACEMENT);
      reviewer[decide]();
      const saved = await readBack(await reviewer.toBuffer());
      expect([saved.value, saved.text]).toEqual([value, [value]]);
      expect(saved.header).toContain(`>${value}</w:t>`);
      expect(saved.header).not.toContain("<w:ins");
    }
  });
});

/*
 * Every short suggestion that cuts one of two controls on a value: a text
 * pasted in, a strike, either first, then left, accepted or rejected. The value
 * is what the control shows once decided, what it was before that, and nothing
 * while a prompt is all that is left of one. Listed are the cases that hold
 * another value. A case that joins them, or leaves them, fails the test.
 */
describe("a control in pieces", () => {
  const TEXT = "abc";
  const outcomes = ["pending", "accept", "reject"] as const;
  const pasteAt = (offset: number): EditorIntent => ({
    type: "replaceFragment",
    from: at(1 + offset),
    to: at(1 + offset),
    paragraphs: [
      {
        type: "paragraph",
        paraId: "10000009",
        content: [{ type: "run", content: [{ type: "text", text: "Q" }] }],
      },
    ],
    openStart: 1,
    openEnd: 1,
  });
  type Inline = { type: string; content?: unknown; properties?: unknown };
  /** What each control of the first paragraph shows with every change made. */
  const shownIn = (document: Document): string[] => {
    const textOf = (nodes: unknown): string =>
      Array.isArray(nodes)
        ? nodes
            .map((node: Inline & { text?: string }) => {
              if (node.type === "deletion") return "";
              return node.type === "text"
                ? (node.text ?? "")
                : textOf(node.content);
            })
            .join("")
        : "";
    const [first] = document.package.document.content;
    const controls: string[] = [];
    const visit = (nodes: unknown, isStruck: boolean): void => {
      if (!Array.isArray(nodes)) return;
      for (const node of nodes as Inline[])
        if (node.type === "inlineSdt")
          controls.push(isStruck ? "" : textOf(node.content));
        else visit(node.content, isStruck || node.type === "deletion");
    };
    visit(first?.type === "paragraph" ? first.content : [], false);
    return controls;
  };
  const changesIn = (document: Document): number[] => [
    ...new Set(
      [...JSON.stringify(document).matchAll(/"info":\{"id":(\d+)/gu)].map(
        ([, id]) => Number(id),
      ),
    ),
  ];

  const casesHolding = async (isPrompt: boolean, isPasteFirst: boolean) => {
    const properties = isPrompt ? "<w:showingPlcHdr/>" : "";
    const untouched = isPrompt ? "" : TEXT;
    const source = await packageOf({
      body: `${paragraph(BLOCK, `${run("L")}${control(40, run(TEXT), properties)}${run("R")}`)}${paragraph("10000002", control(41, run(TEXT), properties))}`,
      store: `<deal xmlns="urn:contract"><party>${untouched}</party></deal>`,
    });
    const silent: string[] = [];
    const reported: string[] = [];
    for (const offset of [1, 2])
      for (const [from, to] of [
        [0, 1],
        [0, 2],
        [0, 3],
        [0, 4],
        [1, 2],
        [1, 3],
        [1, 4],
        [2, 3],
        [2, 4],
      ] as const)
        for (const outcome of outcomes) {
          // The control is only that long with the pasted text in it.
          if (!isPasteFirst && to === 4) continue;
          const paste = pasteAt(offset);
          const strike = typing({ from: 1 + from, to: 1 + to, text: "" });
          const session = await openSession(source);
          for (const intent of isPasteFirst ? [paste, strike] : [strike, paste])
            session.suggest(intent);
          const revisionIds = changesIn(session.document());
          // A strike of the pasted text alone leaves nothing to decide.
          if (outcome !== "pending" && revisionIds.length > 0)
            session.edit({ resolution: outcome, revisionIds });
          const shown = shownIn(session.document());
          const saved = await session.save();
          const [only] = shown;
          const isDecidedWhole =
            outcome === "accept" &&
            shown.length === 1 &&
            !(isPrompt && only === TEXT);
          const value =
            isDecidedWhole && only !== undefined && only !== ""
              ? only
              : untouched;
          if (saved.value === value) continue;
          const steps = isPasteFirst
            ? `paste ${offset}, strike ${from}-${to}`
            : `strike ${from}-${to}, paste ${offset}`;
          (boundDiagnostics(saved).length === 0 ? silent : reported).push(
            `${steps}, ${outcome}: ${saved.value} for ${shown.join("|")}`,
          );
        }
    return { silent, reported };
  };

  /*
   * The pasted text stands between two pieces, or did until it was accepted.
   * The first piece states the value, the second keeps its text without the
   * binding, and the save says so, unless that one is struck.
   */
  const IN_TWO = [
    "paste 1, strike 2-3, pending: a for a|c",
    "paste 1, strike 2-3, accept: a for a|c",
    "paste 2, strike 0-1, pending: ab for b|c",
    "paste 2, strike 0-1, accept: b for b|c",
    "paste 2, strike 1-2, pending: ab for a|c",
    "paste 2, strike 1-2, accept: a for a|c",
    "strike 0-1, paste 1, pending: a for |bc",
    "strike 0-2, paste 1, pending: a for |c",
    "strike 1-2, paste 1, pending: a for a|c",
    "strike 1-2, paste 1, accept: a for a|c",
    "strike 1-3, paste 1, pending: a for a|",
    "strike 2-3, paste 1, pending: a for a|b",
    "strike 2-3, paste 1, accept: a for a|b",
    "strike 0-1, paste 2, pending: ab for b|c",
    "strike 0-1, paste 2, accept: b for b|c",
    "strike 0-2, paste 2, pending: ab for |c",
    "strike 1-2, paste 2, pending: ab for a|c",
    "strike 1-2, paste 2, accept: a for a|c",
    "strike 1-3, paste 2, pending: ab for a|",
    "strike 2-3, paste 2, pending: ab for ab|",
  ];

  // The piece after the pasted text is struck whole and no one decided yet.
  const REST_STRUCK = [
    "paste 1, strike 1-4, pending: a for a|",
    "paste 1, strike 2-4, pending: a for a|",
    "paste 2, strike 1-4, pending: ab for a|",
    "paste 2, strike 2-4, pending: ab for ab|",
  ];

  // Each piece of a prompt counts as text typed in.
  test.each([
    { name: "the value", isPrompt: false, first: "paste" },
    { name: "the value", isPrompt: false, first: "strike" },
    { name: "no value for a prompt", isPrompt: true, first: "paste" },
    { name: "no value for a prompt", isPrompt: true, first: "strike" },
  ])(
    "holds $name but where it stands in two pieces, which the save reports, $first first",
    async ({ isPrompt, first }) => {
      const isOfOrder = (steps: string) => steps.startsWith(first);
      expect(await casesHolding(isPrompt, first === "paste")).toEqual({
        silent: REST_STRUCK.filter(isOfOrder),
        reported: IN_TWO.filter(isOfOrder),
      });
    },
  );
});

/**
 * Text that reads the same as before an edit, in the same paragraph, is no sign
 * that no one edited it, unless controls were cut or joined and nothing else.
 */
describe("an edit that leaves the text of its paragraph as it was", () => {
  const TWIN = "10000002";
  const inside = { start: true, end: true } as const;
  const over = (from: number, to: number, text: string, blockId = BLOCK) =>
    typing({ from, to, text, blockId, inside });
  const party = (text: string) => control(40, run(text));
  const other = { xpath: "/p:deal/p:other" };
  /** The controls of the first paragraph, and one on the same value below. */
  const deal = (controls: string, value: string, more = "") => ({
    body: `${paragraph(BLOCK, `${run("L")}${controls}${run("R")}`)}${paragraph(TWIN, `${run("M")}${control(41, run(value))}${run("N")}`)}`,
    store: `<deal xmlns="urn:contract"><party>${value}</party>${more}</deal>`,
  });

  type Case = {
    name: string;
    parts: PackageParts;
    edits: readonly Edit[];
    value: string;
    text: string[];
  };
  test.each<Case>([
    {
      name: "text moved between two controls on the value",
      parts: deal(`${party("ab")}${control(42, run("ab"))}`, "ab"),
      edits: [over(2, 4, "ba")],
      value: "bab",
      text: ["LbabbabR", "MbabN"],
    },
    {
      name: "text moved between two controls of repeated letters",
      parts: deal(`${party("aa")}${control(42, run("aa"))}`, "aa"),
      edits: [over(2, 4, "aa")],
      value: "aaa",
      text: ["LaaaaaaR", "MaaaN"],
    },
    {
      name: "text moved between controls on different values",
      parts: deal(
        `${party("ab")}${control(42, run("cd"), "", other)}`,
        "ab",
        "<other>cd</other>",
      ),
      edits: [over(2, 4, "bc")],
      value: "a",
      text: ["LabcdR", "MaN"],
    },
    {
      name: "text moved between controls of two paragraphs",
      parts: deal(party("abc"), "abc"),
      edits: [
        {
          type: "replaceText",
          from: at(3),
          to: at(2, TWIN),
          text: "ca",
        },
      ],
      value: "bc",
      text: ["LbccabcN"],
    },
    {
      name: "a control emptied, whose twin was typed in since",
      parts: deal(party("abc"), "abc"),
      edits: [over(1, 4, ""), over(1, 4, "new", TWIN)],
      value: "new",
      text: ["LnewR", "MnewN"],
    },
    {
      name: "a letter taken off after a twin was typed in",
      parts: deal(party("abc"), "abc"),
      edits: [over(1, 4, "new", TWIN), over(3, 4, ""), over(3, 3, "c")],
      value: "ab",
      text: ["LabcR", "MabN"],
    },
  ])("counts: $name", async ({ parts, edits, value, text }) => {
    const saved = await editAndSave(await packageOf(parts), edits);
    expect({ value: saved.value, text: saved.text }).toEqual({ value, text });
  });

  /*
   * Two controls side by side show the same, one with a suggestion made in it,
   * the other typed in. One is deleted, after a value was typed below.
   */
  describe.each([
    { ids: "without ids", first: undefined, second: undefined },
    { ids: "with ids", first: 40, second: 42 },
  ])("two controls that show the same, $ids", ({ first, second }) => {
    type Deleted = {
      name: string;
      from: number;
      text: string;
      reports: string[];
    };
    test.each<Deleted>([
      { name: "with the suggestion", from: 1, text: "LnewR", reports: [] },
      {
        name: "without it",
        from: 5,
        text: "LaNbcR",
        // The suggestion no one decided keeps its control at another text.
        reports: ["boundControlUnmatched"],
      },
    ])("the one $name deleted", async ({ from, text, reports }) => {
      const session = await openSession(
        await packageOf(
          deal(
            `${control(first, run("abc"))}${control(second, run("abc"))}`,
            "abc",
          ),
        ),
      );
      session.suggest(typing({ from: 2, text: "N" }));
      session.edit(typing({ from: 6, text: "N" }));
      session.edit(over(1, 4, "new", TWIN));
      session.edit(typing({ from, to: from + 4, text: "" }));
      const saved = await session.save();
      expect({ value: saved.value, text: saved.text }).toEqual({
        value: "new",
        text: [text, "MnewN"],
      });
      expect(boundDiagnostics(saved)).toEqual(reports);
    });
  });

  test("accepted in one of two controls on the value says that it replaced the other", async () => {
    const session = await openSession(
      await packageOf(deal(`${party("ab")}${control(42, run("ab"))}`, "ab")),
    );
    session.suggest(over(2, 4, "ba"));
    const revisionIds = [
      ...new Set(
        [
          ...JSON.stringify(session.document()).matchAll(
            /"info":\{"id":(\d+)/gu,
          ),
        ].map(([, id]) => Number(id)),
      ),
    ];
    session.edit({ resolution: "accept", revisionIds });
    const saved = await session.save();
    expect(saved.value).toBe("bab");
    expect(boundDiagnostics(saved)).toEqual(["boundControlReplaced"]);
  });
});

/** Every change no one decided, once each. */
const pendingIn = (document: Document): number[] => [
  ...new Set(
    [...JSON.stringify(document).matchAll(/"info":\{"id":(\d+)/gu)].map(
      ([, id]) => Number(id),
    ),
  ),
];
const TWIN_BLOCK = "10000002";
/** Controls on one value: those of the first paragraph, and one below. */
const linked = (controls: string, value: string): PackageParts => ({
  body: `${paragraph(BLOCK, `${run("L")}${controls}${run("R")}`)}${paragraph(TWIN_BLOCK, control(41, run(value)))}`,
  store: `<deal xmlns="urn:contract"><party>${value}</party></deal>`,
});
const pasted = (offset: number, text = "Q"): EditorIntent => ({
  type: "replaceFragment",
  from: at(offset),
  to: at(offset),
  paragraphs: [
    {
      type: "paragraph",
      paraId: "10000009",
      content: [{ type: "run", content: [{ type: "text", text }] }],
    },
  ],
  openStart: 1,
  openEnd: 1,
});
const strike = (from: number, to: number) => typing({ from, to, text: "" });
const over = (text: string, length: number) =>
  typing({
    blockId: TWIN_BLOCK,
    from: 0,
    to: length,
    text,
    inside: { start: true, end: true },
  });
type Opened = Awaited<ReturnType<typeof openSession>>;
const decideAll = (session: Opened, resolution: "accept" | "reject") =>
  session.edit({ resolution, revisionIds: pendingIn(session.document()) });
/** The value, the text of each paragraph, and what the save reports. */
const outcomeOf = async (session: Opened) => {
  const saved = await session.save();
  return {
    value: saved.value,
    text: saved.text,
    reports: boundDiagnostics(saved),
  };
};

/** Every strike over text pasted or typed in that leaves some on both sides. */
describe.each([
  { ids: "with an id", id: 40 },
  { ids: "without one", id: undefined },
])("a strike inside a control $ids", ({ id }) => {
  const strikes = ["abcd", "abcde"].flatMap((value) =>
    Array.from({ length: value.length - 1 }, (_, index) => index + 1).flatMap(
      (offset) =>
        Array.from({ length: offset }, (_, index) => index + 1).flatMap(
          (from) =>
            Array.from(
              { length: value.length - offset },
              (_, index) => index + offset,
            ).flatMap((to) =>
              from === offset && to === offset
                ? []
                : [{ value, offset, from, to }],
            ),
        ),
    ),
  );
  const orders = ["together", "in turn", "last first"] as const;
  test.each(
    (["pasted", "typed"] as const).flatMap((route) =>
      (["accept", "reject"] as const).flatMap((resolution) =>
        orders.map((order) => ({ route, resolution, order })),
      ),
    ),
  )(
    "over text $route in: $resolution $order leaves one control and its text as the value",
    async ({ route, resolution, order }) => {
      const wrong: string[] = [];
      for (const { value, offset, from, to } of strikes) {
        const session = await openSession(
          await packageOf(linked(control(id, run(value)), value)),
        );
        session.suggest(
          route === "pasted"
            ? pasted(1 + offset)
            : typing({ from: 1 + offset, text: "Q" }),
        );
        session.suggest(strike(1 + from, 2 + to));
        const changes = pendingIn(session.document());
        if (order === "last first") changes.reverse();
        for (const revisionIds of order === "together"
          ? [changes]
          : changes.map((change) => [change]))
          if (
            revisionIds.every((change) =>
              pendingIn(session.document()).includes(change),
            )
          )
            session.edit({ resolution, revisionIds });
        const saved = await session.save();
        const left =
          resolution === "reject"
            ? value
            : `${value.slice(0, from)}${value.slice(to)}`;
        const isRight =
          saved.value === left &&
          saved.text.join() === `L${left}R,${left}` &&
          [...saved.body.matchAll(/<w:sdt>/gu)].length === 2 &&
          [...saved.body.matchAll(/<w:dataBinding /gu)].length === 2 &&
          boundDiagnostics(saved).length === 0;
        if (!isRight)
          wrong.push(
            `${value}, ${offset}, strike ${from}-${to}: ${saved.value}`,
          );
      }
      expect(wrong).toEqual([]);
    },
    60_000,
  );
});

describe.each([
  { ids: "with ids", first: 40, second: 42 },
  { ids: "without ids", first: undefined, second: undefined },
])("which control is which goes by its place, $ids", ({ first, second }) => {
  const opened = async (value: string) =>
    openSession(await packageOf(linked(control(first, run(value)), value)));

  test.each([true, false])(
    "text accepted in one as its neighbour goes is an edit (twin typed in first: %p)",
    async (isTwinFirst) => {
      const session = await openSession(
        await packageOf(
          linked(
            `${control(first, run("ab"))}${control(second, run("ab"))}`,
            "ab",
          ),
        ),
      );
      if (isTwinFirst) session.edit(over("new", 2));
      session.suggest(typing({ from: 2, text: "ba" }));
      session.suggest(strike(5, 7));
      if (!isTwinFirst) session.edit(over("new", 2));
      decideAll(session, "accept");
      expect(await outcomeOf(session)).toEqual({
        value: "abab",
        text: ["LababR", "abab"],
        reports: ["boundControlReplaced"],
      });
    },
  );

  test.each(["together", "in turn", "last first"])(
    "a paste and a strike of the first piece rejected %s give it back",
    async (order) => {
      const session = await opened("abc");
      session.suggest(pasted(2));
      session.suggest(strike(1, 2));
      const changes = pendingIn(session.document());
      if (order === "last first") changes.reverse();
      for (const revisionIds of order === "together"
        ? [changes]
        : changes.map((change) => [change]))
        session.edit({ resolution: "reject", revisionIds });
      expect(await outcomeOf(session)).toEqual({
        value: "abc",
        text: ["LabcR", "abc"],
        reports: [],
      });
    },
  );

  test("three pieces struck out of their order leave the value", async () => {
    const session = await opened("abc");
    session.suggest(pasted(2));
    session.suggest(pasted(4, "Z"));
    session.suggest(strike(5, 6));
    session.suggest(strike(1, 4));
    expect((await session.save()).value).toBe("abc");
    decideAll(session, "accept");
    expect(await outcomeOf(session)).toEqual({
      value: "abc",
      text: ["LZR", "abc"],
      reports: [],
    });
  });

  test("the piece left where the first one went is the control", async () => {
    const session = await opened("abcd");
    session.suggest(pasted(3));
    session.edit(strike(1, 3));
    expect(await outcomeOf(session)).toEqual({
      value: "cd",
      text: ["LQcdR", "cd"],
      reports: [],
    });
  });

  test("the first piece cut and pasted back keeps its text", async () => {
    const session = await opened("abcd");
    session.suggest(pasted(3));
    const [block] = session.document().package.document.content;
    const content =
      block?.type === "paragraph"
        ? block.content.filter(({ type }) => type === "inlineSdt").slice(0, 1)
        : [];
    session.edit(strike(1, 3));
    session.edit({
      type: "replaceFragment",
      from: at(1),
      to: at(1),
      paragraphs: [{ type: "paragraph", paraId: "1000000A", content }],
      openStart: 1,
      openEnd: 1,
    });
    expect(await outcomeOf(session)).toEqual({
      value: "cd",
      text: ["LabQcdR", "cd"],
      reports: ["boundControlUnbound"],
    });
  });

  test("a paragraph split between the pieces leaves the first one the control", async () => {
    const session = await opened("abcd");
    session.suggest(pasted(3, "QQ"));
    session.edit(over("new", 4));
    session.edit({
      type: "splitParagraph",
      at: at(4),
      newBlockId: "10000005",
    });
    decideAll(session, "reject");
    expect((await outcomeOf(session)).value).toBe("new");
  });

  /** Text pasted in, and the first piece deleted: the second stands in for it. */
  const standIn = async () => {
    const session = await opened("abcd");
    session.suggest(pasted(3));
    session.edit(strike(1, 3));
    return session;
  };
  const NOTHING_CUT = { value: "abcd", text: ["LabcdR", "abcd"], reports: [] };
  test.each<{
    name: string;
    steps: readonly ((session: Opened) => void)[];
    outcome: Awaited<ReturnType<typeof outcomeOf>>;
  }>([
    {
      name: "the piece that stands in goes as well",
      steps: [(session) => session.edit(strike(2, 4))],
      outcome: { value: "cd", text: ["LQR", "cd"], reports: [] },
    },
    {
      name: "the first one is back by undo",
      steps: [
        (session) => session.edit("undo"),
        (session) => decideAll(session, "reject"),
      ],
      outcome: NOTHING_CUT,
    },
    {
      name: "the first one is back by undo and gone by redo",
      steps: [
        (session) => session.edit("undo"),
        (session) => session.edit("redo"),
      ],
      outcome: { value: "cd", text: ["LQcdR", "cd"], reports: [] },
    },
    {
      name: "the other control is typed in, then all is undone",
      steps: [
        (session) => session.edit(over("new", 4)),
        (session) => session.edit("undo"),
        (session) => session.edit("undo"),
        (session) => decideAll(session, "reject"),
      ],
      outcome: NOTHING_CUT,
    },
    {
      name: "the other control is typed in",
      steps: [(session) => session.edit(over("new", 4))],
      outcome: { value: "new", text: ["LQnewR", "new"], reports: [] },
    },
    {
      name: "another types in it",
      steps: [(session) => session.fromAnother(typing({ from: 3, text: "Z" }))],
      outcome: { value: "cZd", text: ["LQcZdR", "cZd"], reports: [] },
    },
    {
      name: "another types in the other control, and the deletion is undone",
      steps: [
        (session) => session.fromAnother(over("new", 4)),
        (session) => session.edit("undo"),
        (session) => decideAll(session, "reject"),
      ],
      outcome: { value: "new", text: ["LnewR", "new"], reports: [] },
    },
  ])("a piece stands in, and $name", async ({ steps, outcome }) => {
    const session = await standIn();
    for (const step of steps) step(session);
    expect(await outcomeOf(session)).toEqual(outcome);
  });

  test.each<{
    gone: string;
    from: number;
    to: number;
    value: string;
    reports: string[];
  }>([
    {
      gone: "first",
      from: 1,
      to: 2,
      value: "b",
      reports: ["boundControlUnbound"],
    },
    { gone: "first two", from: 1, to: 4, value: "cd", reports: [] },
  ])(
    "of three pieces the first one left is the control with the $gone gone",
    async ({ from, to, value, reports }) => {
      const session = await opened("abcd");
      session.suggest(pasted(2));
      session.suggest(pasted(4, "Z"));
      session.edit(strike(from, to));
      const { value: stored, reports: told } = await outcomeOf(session);
      expect({ stored, told }).toEqual({ stored: value, told: reports });
      session.edit("undo");
      decideAll(session, "reject");
      expect(await outcomeOf(session)).toEqual(NOTHING_CUT);
    },
  );

  test("a strike of the first piece rejected gives the control back", async () => {
    const session = await opened("abcd");
    session.suggest(pasted(3));
    session.suggest(strike(1, 3));
    decideAll(session, "accept");
    expect((await outcomeOf(session)).value).toBe("cd");
    session.edit("undo");
    decideAll(session, "reject");
    expect(await outcomeOf(session)).toEqual(NOTHING_CUT);
  });

  // Text typed in a piece is typed in the control, when it was typed.
  test.each<{
    name: string;
    steps: readonly ((session: Opened) => void)[];
    outcome: Awaited<ReturnType<typeof outcomeOf>>;
  }>([
    {
      name: "typed in the second piece after the other control",
      steps: [
        (session) => session.edit(over("new", 4)),
        (session) => session.edit(typing({ from: 5, text: "Z" })),
      ],
      outcome: { value: "abcZd", text: ["LabcZdR", "abcZd"], reports: [] },
    },
    {
      name: "typed in the first piece after the other control",
      steps: [
        (session) => session.edit(over("new", 4)),
        (session) => session.edit(typing({ from: 2, text: "Z" })),
      ],
      outcome: { value: "aZbcd", text: ["LaZbcdR", "aZbcd"], reports: [] },
    },
    {
      name: "typed in the second piece before the other control",
      steps: [
        (session) => session.edit(typing({ from: 5, text: "Z" })),
        (session) => session.edit(over("new", 4)),
      ],
      outcome: { value: "new", text: ["LnewR", "new"], reports: [] },
    },
    {
      name: "deleted from the second piece after the other control",
      steps: [
        (session) => session.edit(over("new", 4)),
        (session) => session.edit(strike(4, 5)),
      ],
      outcome: { value: "abd", text: ["LabdR", "abd"], reports: [] },
    },
    {
      name: "taken out with the second piece after the other control",
      steps: [
        (session) => session.edit(over("new", 4)),
        (session) => session.edit(strike(4, 6)),
      ],
      outcome: { value: "ab", text: ["LabR", "ab"], reports: [] },
    },
  ])("pieces joined keep the order of what is $name", async (entry) => {
    const session = await opened("abcd");
    session.suggest(pasted(3));
    for (const step of entry.steps) step(session);
    decideAll(session, "reject");
    expect(await outcomeOf(session)).toEqual(entry.outcome);
  });

  test("a later piece deleted beside a struck first one leaves that one's text", async () => {
    const session = await opened("abcd");
    session.edit(pasted(2));
    session.suggest(strike(1, 2));
    session.edit(strike(3, 6));
    expect(await outcomeOf(session)).toEqual({
      value: "a",
      text: ["LQR", "a"],
      reports: [],
    });
  });

  // As it is: the piece left is not taken for the control while it is struck.
  test.each<{
    end: "left pending" | "reject" | "accept";
    text: string;
    reports: string[];
  }>([
    { end: "left pending", text: "LQR", reports: [] },
    { end: "reject", text: "LbcdR", reports: ["boundControlUnbound"] },
    { end: "accept", text: "LQR", reports: [] },
  ])(
    "the first piece deleted beside a struck later one leaves the value, the strike $end",
    async ({ end, text, reports }) => {
      const session = await opened("abcd");
      session.suggest(pasted(2));
      session.suggest(strike(3, 6));
      session.edit(strike(1, 2));
      if (end !== "left pending") decideAll(session, end);
      expect(await outcomeOf(session)).toEqual({
        value: "abcd",
        text: [text, "abcd"],
        reports,
      });
    },
  );

  test("a piece that reads as a deleted control did is not that one", async () => {
    const session = await opened("abcd");
    session.edit(over("d", 4));
    session.edit({
      type: "replaceText",
      from: at(0, TWIN_BLOCK),
      to: at(1, TWIN_BLOCK),
      text: "",
    });
    session.suggest(pasted(4));
    decideAll(session, "reject");
    expect((await outcomeOf(session)).value).toBe("d");
  });

  // Whoever opens it then knows no edit that cut them.
  test.each<{ twin: string; isEdited: boolean; reports: string[] }>([
    { twin: "left alone", isEdited: false, reports: [] },
    { twin: "typed in", isEdited: true, reports: ["boundControlReplaced"] },
  ])(
    "pieces there on opening, joined with the other control $twin",
    async ({ isEdited, reports }) => {
      const earlier = await opened("abc");
      earlier.suggest(pasted(2));
      const session = sessionOver(structuredClone(earlier.document()));
      if (isEdited) session.edit(over("new", 3));
      decideAll(session, "reject");
      expect(await outcomeOf(session)).toEqual({
        value: "abc",
        text: ["LabcR", "abc"],
        reports,
      });
    },
  );
});

// Text typed into a control that is struck cuts it, and one part is then deleted.
test.each([
  { ids: "with ids", id: 40, kept: "first", value: "a" },
  { ids: "with ids", id: 40, kept: "second", value: "bcd" },
  { ids: "without ids", id: undefined, kept: "first", value: "a" },
  { ids: "without ids", id: undefined, kept: "second", value: "bcd" },
])(
  "a control cut while it is struck, its $kept part kept, $ids, holds $value",
  async ({ id, kept, value }) => {
    const session = await openSession(
      await packageOf(linked(control(id, run("abcd")), "abcd")),
    );
    session.suggest(strike(1, 5));
    session.edit(typing({ from: 2, text: "Q" }));
    const [first, second] = pendingIn(session.document());
    if (first === undefined || second === undefined)
      throw new Error("The control is not cut");
    const [left, gone] = kept === "first" ? [first, second] : [second, first];
    session.edit({ resolution: "reject", revisionIds: [left] });
    session.edit({ resolution: "accept", revisionIds: [gone] });
    const shown = kept === "first" ? `L${value}QR` : `LQ${value}R`;
    expect(await outcomeOf(session)).toEqual({
      value,
      text: [shown, value],
      reports: [],
    });
  },
);

/*
 * Accepting the strike of a part is the edit, and rejecting one is none: the
 * loss counts from when it was accepted, once the rest is back.
 */
describe.each([
  { ids: "with ids", id: 40 },
  { ids: "without ids", id: undefined },
])(
  "a control cut while it is struck, its parts decided apart, $ids",
  ({ id }) => {
    type Step =
      "twin" | "undo" | `${"accept" | "reject"} ${"first" | "second"}`;
    type Decided = {
      steps: readonly Step[];
      value: string;
      text: string;
      reports?: readonly string[];
    };
    const outcomeAfter = async (steps: readonly Step[]) => {
      const session = await openSession(
        await packageOf(linked(control(id, run("abcd")), "abcd")),
      );
      session.suggest(strike(1, 5));
      session.edit(typing({ from: 2, text: "Q" }));
      const [first, second, ...others] = pendingIn(session.document());
      if (first === undefined || second === undefined || others.length > 0)
        throw new Error("The control is not cut in two");
      for (const step of steps)
        switch (step) {
          case "undo":
            session.edit("undo");
            break;
          case "twin":
            session.edit(over("new", 4));
            break;
          case "accept first":
            session.edit({ resolution: "accept", revisionIds: [first] });
            break;
          case "accept second":
            session.edit({ resolution: "accept", revisionIds: [second] });
            break;
          case "reject first":
            session.edit({ resolution: "reject", revisionIds: [first] });
            break;
          case "reject second":
            session.edit({ resolution: "reject", revisionIds: [second] });
            break;
          default:
            step satisfies never;
        }
      return outcomeOf(session);
    };
    const replaced = ["boundControlReplaced"];
    test.each<Decided>([
      // Both accepted: the control is gone, and no part of it was the value.
      { steps: ["accept first", "accept second"], value: "abcd", text: "LQR" },
      { steps: ["accept second", "accept first"], value: "abcd", text: "LQR" },
      {
        steps: ["twin", "accept first", "accept second"],
        value: "new",
        text: "LQR",
      },
      {
        steps: ["accept first", "twin", "accept second"],
        value: "new",
        text: "LQR",
      },
      {
        steps: ["accept first", "accept second", "twin"],
        value: "new",
        text: "LQR",
      },
      // The rest still struck states what the control stood for.
      { steps: ["accept first"], value: "abcd", text: "LQR" },
      { steps: ["accept second"], value: "abcd", text: "LQR" },
      { steps: ["twin", "accept first"], value: "new", text: "LQR" },
      { steps: ["accept first", "twin"], value: "new", text: "LQR" },
      { steps: ["accept first", "undo"], value: "abcd", text: "LQR" },
      { steps: ["accept second", "undo"], value: "abcd", text: "LQR" },
      // One accepted, the other back.
      {
        steps: ["accept first", "reject second"],
        value: "bcd",
        text: "LQbcdR",
      },
      { steps: ["accept second", "reject first"], value: "a", text: "LaQR" },
      {
        steps: ["reject second", "accept first"],
        value: "bcd",
        text: "LQbcdR",
      },
      { steps: ["reject first", "accept second"], value: "a", text: "LaQR" },
      {
        steps: ["twin", "accept first", "reject second"],
        value: "bcd",
        text: "LQbcdR",
        reports: replaced,
      },
      {
        steps: ["twin", "accept second", "reject first"],
        value: "a",
        text: "LaQR",
        reports: replaced,
      },
      {
        steps: ["accept first", "twin", "reject second"],
        value: "new",
        text: "LQnewR",
      },
      {
        steps: ["accept second", "twin", "reject first"],
        value: "new",
        text: "LnewQR",
      },
      {
        steps: ["accept first", "reject second", "twin"],
        value: "new",
        text: "LQnewR",
      },
      {
        steps: ["accept second", "reject first", "twin"],
        value: "new",
        text: "LnewQR",
      },
      {
        steps: ["reject second", "twin", "accept first"],
        value: "bcd",
        text: "LQbcdR",
        reports: replaced,
      },
      {
        steps: ["reject first", "twin", "accept second"],
        value: "a",
        text: "LaQR",
        reports: replaced,
      },
      // An accept undone is none, and one after it counts by itself.
      {
        steps: ["accept first", "undo", "accept second", "reject first"],
        value: "a",
        text: "LaQR",
      },
      {
        steps: ["accept second", "undo", "accept first", "reject second"],
        value: "bcd",
        text: "LQbcdR",
      },
      {
        steps: ["accept first", "reject second", "undo", "undo"],
        value: "abcd",
        text: "LQR",
      },
      {
        // The first part is struck again: the second is a later piece.
        steps: ["twin", "accept first", "undo", "reject second"],
        value: "new",
        text: "LQbcdR",
        reports: ["boundControlUnbound"],
      },
    ])("$steps", async ({ steps, value, text, reports = [] }) => {
      expect(await outcomeAfter(steps)).toEqual({
        value,
        text: [text, value],
        reports: [...reports],
      });
    });

    test.each([
      "together",
      "in turn",
      "last first",
      "from the middle",
    ] as const)(
      "all accepted %s leaves the value of one cut in three",
      async (order) => {
        const session = await openSession(
          await packageOf(linked(control(id, run("abcd")), "abcd")),
        );
        session.suggest(strike(1, 5));
        session.edit(typing({ from: 2, text: "Q" }));
        session.edit(typing({ from: 5, text: "Z" }));
        const changes = pendingIn(session.document());
        expect(changes).toHaveLength(3);
        const picks = {
          together: [[0, 1, 2]],
          "in turn": [[0], [1], [2]],
          "last first": [[2], [1], [0]],
          "from the middle": [[1], [0], [2]],
        }[order];
        for (const pick of picks)
          session.edit({
            resolution: "accept",
            revisionIds: changes.filter((_, index) => pick.includes(index)),
          });
        expect(await outcomeOf(session)).toEqual({
          value: "abcd",
          text: ["LQZR", "abcd"],
          reports: [],
        });
      },
    );
  },
);

/** A strike over a control in pieces takes out the text pasted between them. */
describe.each([
  { ids: "with ids", first: 40, second: 42 },
  { ids: "without ids", first: undefined, second: undefined },
])("pieces struck together, $ids", ({ first, second }) => {
  const outcomeAfter = async (
    controls: string,
    value: string,
    steps: readonly ((session: Opened) => void)[],
  ) => {
    const session = await openSession(await packageOf(linked(controls, value)));
    for (const step of steps) step(session);
    return outcomeOf(session);
  };
  const reject = (session: Opened) => decideAll(session, "reject");

  test.each<{
    name: string;
    value: string;
    steps: readonly ((session: Opened) => void)[];
  }>([
    {
      name: "two",
      value: "abcd",
      steps: [
        (session) => session.suggest(pasted(2)),
        (session) => session.suggest(strike(1, 6)),
      ],
    },
    {
      name: "two of repeated letters",
      value: "aaa",
      steps: [
        (session) => session.suggest(pasted(2)),
        (session) => session.suggest(strike(1, 5)),
      ],
    },
    {
      name: "three",
      value: "abcd",
      steps: [
        (session) => session.suggest(pasted(2)),
        (session) => session.suggest(pasted(4, "Z")),
        (session) => session.suggest(strike(1, 7)),
      ],
    },
  ])("$name are the whole control once rejected", async (entry) => {
    const { value, steps } = entry;
    const whole = { value, text: [`L${value}R`, value], reports: [] };
    const outcomeWith = (after: readonly ((session: Opened) => void)[]) =>
      outcomeAfter(control(first, run(value)), value, [...steps, ...after]);
    expect(await outcomeWith([reject])).toEqual(whole);
    expect(
      await outcomeWith([
        (session) => session.edit("undo"),
        (session) => session.edit("redo"),
        reject,
      ]),
    ).toEqual(whole);
    expect(
      await outcomeWith([(session) => session.edit("undo"), reject]),
    ).toEqual(whole);
  });

  test("text typed in a later one is the control's, when it was typed", async () => {
    expect(
      await outcomeAfter(control(first, run("abcd")), "abcd", [
        (session) => session.suggest(pasted(3)),
        (session) => session.edit(over("new", 4)),
        (session) => session.edit(typing({ from: 5, text: "Z" })),
        (session) => session.suggest(strike(1, 7)),
        reject,
      ]),
    ).toEqual({ value: "abcZd", text: ["LabcZdR", "abcZd"], reports: [] });
  });

  test("those of two controls side by side stay two controls", async () => {
    expect(
      await outcomeAfter(
        `${control(first, run("abcd"))}${control(second, run("abcd"))}`,
        "abcd",
        [
          (session) => session.suggest(pasted(3)),
          (session) => session.suggest(pasted(8, "Z")),
          (session) => session.suggest(strike(1, 11)),
          reject,
        ],
      ),
    ).toEqual({ value: "abcd", text: ["LabcdabcdR", "abcd"], reports: [] });
  });
});

// The strike joins the first two of three pieces; the third stays apart.
test.each([
  { value: "abc", isStrikeFirst: true },
  { value: "abc", isStrikeFirst: false },
  { value: "aaa", isStrikeFirst: true },
  { value: "aaa", isStrikeFirst: false },
])(
  "pieces of $value joined by a strike keep their text once (strike decided first: $isStrikeFirst)",
  async ({ value, isStrikeFirst }) => {
    const session = await openSession(
      await packageOf(linked(control(undefined, run(value)), value)),
    );
    session.suggest(pasted(2));
    session.suggest(pasted(4, "Z"));
    session.suggest(strike(1, 4));
    const [struck, paste, ...others] = pendingIn(session.document());
    if (struck === undefined || paste === undefined || others.length > 0)
      throw new Error("The strike and the paste are not all that is pending");
    const decisions = [
      { resolution: "reject" as const, revisionIds: [struck] },
      { resolution: "accept" as const, revisionIds: [paste] },
    ];
    for (const decision of isStrikeFirst ? decisions : decisions.toReversed())
      session.edit(decision);
    const joined = value.slice(0, 2);
    expect(await outcomeOf(session)).toEqual({
      value: joined,
      text: [`L${joined}Z${value.slice(2)}R`, joined],
      reports: ["boundControlUnbound"],
    });
  },
);

describe.each([
  { ids: "with ids", id: 40 },
  { ids: "without ids", id: undefined },
])("a control cut while it is struck, all rejected, $ids", ({ id }) => {
  const opened = async () =>
    openSession(await packageOf(linked(control(id, run("abcd")), "abcd")));

  // The text typed in stands between the parts: the first one is the control.
  test.each(["together", "first part first", "second part first"])(
    "states its first part, and the save reports the other, %s",
    async (order) => {
      const session = await opened();
      session.suggest(strike(1, 5));
      session.edit(typing({ from: 2, text: "Q" }));
      const changes = pendingIn(session.document());
      if (order === "second part first") changes.reverse();
      for (const revisionIds of order === "together"
        ? [changes]
        : changes.map((change) => [change]))
        session.edit({ resolution: "reject", revisionIds });
      expect(await outcomeOf(session)).toEqual({
        value: "a",
        text: ["LaQbcdR", "a"],
        reports: ["boundControlUnbound"],
      });
    },
  );

  // The document keeps two controls, though nothing stands between them.
  test.each(["before", "after"])(
    "keeps its text whole with the text typed in deleted %s the strike is rejected",
    async (when) => {
      const session = await opened();
      session.suggest(strike(1, 5));
      session.edit(typing({ from: 2, text: "Q" }));
      if (when === "before") session.edit(strike(2, 3));
      decideAll(session, "reject");
      if (when === "after") session.edit(strike(2, 3));
      expect(await outcomeOf(session)).toEqual({
        value: "a",
        text: ["LabcdR", "a"],
        reports: ["boundControlUnbound"],
      });
    },
  );

  test.each([
    { name: "in order", picks: [0, 0, 0, 0] },
    { name: "from the last", picks: [9, 9, 9, 9] },
    { name: "from the second", picks: [1, 1, 3, 0] },
  ])("is as it was where a piece was cut again, $name", async ({ picks }) => {
    const session = await opened();
    session.suggest(pasted(2));
    session.suggest(strike(3, 6));
    session.suggest(pasted(4, "Z"));
    const order = [...picks];
    for (
      let left = pendingIn(session.document());
      left.length > 0;
      left = pendingIn(session.document())
    ) {
      const pick = Math.min(order.shift() ?? 0, left.length - 1);
      session.edit({
        resolution: "reject",
        revisionIds: left.slice(pick, pick + 1),
      });
    }
    expect(await outcomeOf(session)).toEqual({
      value: "abcd",
      text: ["LabcdR", "abcd"],
      reports: [],
    });
  });
});

/*
 * A piece with others beside it goes by its own text. What the control lost
 * counts once it stands alone or is whole again, from when it lost it.
 */
describe.each([
  { ids: "with ids", id: 40 },
  { ids: "without ids", id: undefined },
])("a control in three pieces that loses the middle one, $ids", ({ id }) => {
  // L a Q b Q cd R, and the other control edited after the cuts.
  const inThree = async ({ isTwinEdited = true } = {}) => {
    const session = await openSession(
      await packageOf(linked(control(id, run("abcd")), "abcd")),
    );
    session.suggest(pasted(3));
    session.suggest(pasted(2));
    if (isTwinEdited) session.edit(over("new", 4));
    return session;
  };

  test("leaves the value to an edit of the other one made before", async () => {
    const session = await inThree();
    session.edit(strike(3, 4));
    expect(await outcomeOf(session)).toEqual({
      value: "new",
      text: ["LnewQQcdR", "new"],
      reports: ["boundControlUnbound"],
    });
  });

  test("states what is left once the pieces join", async () => {
    const session = await inThree();
    session.edit(strike(3, 4));
    decideAll(session, "reject");
    expect(await outcomeOf(session)).toEqual({
      value: "acd",
      text: ["LacdR", "acd"],
      reports: [],
    });
  });

  test("lost it when it was deleted, not when the pieces join", async () => {
    const session = await inThree({ isTwinEdited: false });
    session.edit(strike(3, 4));
    session.edit(over("new", 4));
    decideAll(session, "reject");
    expect(await outcomeOf(session)).toEqual({
      value: "new",
      text: ["LnewR", "new"],
      reports: [],
    });
  });

  test("goes by its first piece, struck and rejected", async () => {
    const session = await inThree();
    session.suggest(strike(1, 2));
    session.edit(strike(3, 4));
    const [first] = pendingIn(session.document());
    if (first === undefined) throw new Error("The first piece is not struck");
    session.edit({ resolution: "reject", revisionIds: [first] });
    expect(await outcomeOf(session)).toEqual({
      value: "new",
      text: ["LnewQQcdR", "new"],
      reports: ["boundControlUnbound"],
    });
  });

  test("states what is left, the last piece struck and rejected", async () => {
    const session = await inThree();
    session.suggest(strike(5, 7));
    session.edit(strike(3, 4));
    decideAll(session, "reject");
    expect(await outcomeOf(session)).toEqual({
      value: "acd",
      text: ["LacdR", "acd"],
      reports: [],
    });
  });

  // Listed limit: the next piece is struck, and loses the binding.
  test("deleted at its first piece beside a struck one, reports the next", async () => {
    const session = await inThree();
    session.suggest(strike(3, 4));
    session.edit(strike(1, 2));
    const [, struck] = pendingIn(session.document());
    if (struck === undefined) throw new Error("The middle piece is not struck");
    session.edit({ resolution: "reject", revisionIds: [struck] });
    expect(await outcomeOf(session)).toEqual({
      value: "new",
      text: ["LQbQcdR", "new"],
      reports: ["boundControlUnbound"],
    });
  });

  test("counts an accepted strike of it once the pieces join", async () => {
    const session = await inThree({ isTwinEdited: false });
    for (const [from, to] of [
      [1, 2],
      [3, 4],
      [5, 7],
    ] as const)
      session.suggest(strike(from, to));
    session.edit(over("new", 4));
    const [first, , middle, , last] = pendingIn(session.document());
    if (first === undefined || middle === undefined || last === undefined)
      throw new Error("The pieces are not struck one by one");
    session.edit({ resolution: "accept", revisionIds: [middle] });
    session.edit({ resolution: "reject", revisionIds: [first, last] });
    expect(await outcomeOf(session)).toEqual({
      value: "new",
      text: ["LnewQQcdR", "new"],
      reports: ["boundControlUnbound"],
    });
    decideAll(session, "reject");
    expect(await outcomeOf(session)).toMatchObject({
      value: "acd",
      text: ["LacdR", "acd"],
    });
  });

  // A copy of the first piece, or that piece moved, lost nothing itself.
  test.each(["copied", "moved"])(
    "keeps what it lost to itself, its first piece %s",
    async (how) => {
      const session = await inThree();
      session.edit(strike(3, 4));
      const [block] = structuredClone(
        session.document().package.document.content,
      );
      const piece =
        block?.type === "paragraph"
          ? block.content.find(({ type }) => type === "inlineSdt")
          : undefined;
      if (piece === undefined) throw new Error("There is no first piece");
      if (how === "moved") session.edit(strike(1, 6));
      session.edit({
        type: "replaceFragment",
        from: at(0),
        to: at(0),
        paragraphs: [
          { type: "paragraph", paraId: "1000000A", content: [piece] },
        ],
        openStart: 1,
        openEnd: 1,
      });
      // An edit that leaves its text as it was.
      session.suggest(strike(0, 1));
      const [struck] = pendingIn(session.document());
      if (struck === undefined) throw new Error("The piece is not struck");
      session.edit({ resolution: "reject", revisionIds: [struck] });
      const { value, text } = await outcomeOf(session);
      expect({ value, twin: text[1] }).toEqual({ value: "new", twin: "new" });
    },
  );

  test("lost nothing once the deletion is undone", async () => {
    const session = await inThree();
    session.edit(strike(3, 4));
    session.edit("undo");
    decideAll(session, "reject");
    expect(await outcomeOf(session)).toEqual({
      value: "new",
      text: ["LnewR", "new"],
      reports: [],
    });
  });
});

test("a deletion undone after another typed in the piece left joins what was typed", async () => {
  const session = await openSession(
    await packageOf(linked(control(undefined, run("abcd")), "abcd")),
  );
  session.suggest(pasted(3));
  session.edit(strike(1, 3));
  session.fromAnother(typing({ from: 3, text: "Z" }));
  session.edit("undo");
  decideAll(session, "reject");
  expect(await outcomeOf(session)).toEqual({
    value: "abcZd",
    text: ["LabcZdR", "abcZd"],
    reports: [],
  });
});

test("a pasted control given the id of the one deleted is a copy", async () => {
  const pasteInto = async (id: number) => {
    const session = await openSession(
      await packageOf({
        body: `${paragraph(BLOCK, control(id, run("aa")))}${paragraph(TWIN_BLOCK, control(41, run("aa")))}`,
        store: `<deal xmlns="urn:contract"><party>aa</party></deal>`,
      }),
    );
    session.edit(strike(1, 2));
    const [block] = structuredClone(
      session.document().package.document.content,
    );
    session.edit("undo");
    session.edit(strike(0, 2));
    session.edit(over("new", 2));
    session.edit({
      type: "replaceFragment",
      from: at(0),
      to: at(0),
      paragraphs: [
        {
          type: "paragraph",
          paraId: "1000000A",
          content: block?.type === "paragraph" ? block.content : [],
        },
      ],
      openStart: 1,
      openEnd: 1,
    });
    const [landed] = session.document().package.document.content;
    const [item] = landed?.type === "paragraph" ? landed.content : [];
    return {
      given: item?.type === "inlineSdt" ? item.properties.id : undefined,
      outcome: await outcomeOf(session),
    };
  };
  // The id a paste gives depends on the document alone.
  const { given } = await pasteInto(40);
  expect(given).toBeDefined();
  const again = await pasteInto(given ?? 0);
  expect(again).toEqual({
    given,
    outcome: { value: "new", text: ["new", "new"], reports: [] },
  });
});
