import { panic } from "better-result";
import { expect, test } from "bun:test";
import { Fragment, Slice } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  CLIENT_BATCH_KINDS,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  type OpStory,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import { CanonicalPublicOperations } from "../canonical/canonicalPublicOperations";
import { openCanonicalDocxSession } from "../canonical/canonicalRoomBase";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import {
  BLOCK_TREE_DESCENT,
  visitBlockTreeRecords,
  visitParagraphRuns,
} from "../docx/paragraphTraversal";
import { createDocx, createEmptyDocx } from "../docx/rezip";
import { readModel } from "../types/documentModel";
import { canonicalCopy, prepareCanonicalPaste } from "./canonicalClipboard";
import { prepareCanonicalCommands } from "./canonicalStructure";

const office =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ns = `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="${office}"`;
const rect = (text: string, x: number, unit = "pt") =>
  `<v:rect style="position:absolute;left:${x}${unit};top:0;width:100${unit};height:50${unit}"><v:textbox><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect>`;
const group = (children: string) =>
  `<v:group style="width:300pt;height:60pt" coordsize="300,60">${children}</v:group>`;
const line = '<v:line from="0,0" to="100pt,0"/>';
const image =
  '<v:shape style="width:12pt;height:12pt"><v:imagedata r:id="rIdImage"/></v:shape>';
const first = rect("Alpha", 0);
const samples = {
  boxes: group(first + rect("Bravo", 150)),
  unpainted: group(
    (rect("Alpha", 0, "") + rect("Bravo", 150, "")).replaceAll(
      "<v:rect ",
      '<v:rect filled="f" stroked="f" ',
    ),
  ),
  unitless: group(rect("Alpha", 0, "") + rect("Bravo", 150, "")),
  line: group(first + line),
  siblings: first + line,
  picture: group(first + image),
  oval: group(first + '<v:oval style="width:20pt;height:20pt"/>'),
  single: first,
};
const locations = [
  "body",
  "cell",
  "header",
  "footer",
  "footnote",
  "endnote",
] as const;
type Place = (typeof locations)[number];
const fixture = async (place: Place, inner: string) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const host = `<w:p><w:r><w:t>Host</w:t></w:r><w:r><w:pict>${inner}</w:pict></w:r></w:p>`;
  let story: OpStory = "main";
  let file = "document",
    section = "",
    body = host;
  const rel = (id: string, type: string, target: string) =>
    `<Relationship Id="${id}" Type="${office}/${type}" Target="${target}"/>`;
  let mainRel = "";
  if (place === "cell")
    body = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${host}</w:tc></w:tr></w:tbl>`;
  else if (place !== "body") {
    const note = place === "footnote" || place === "endnote";
    const type = note ? place + "s" : place;
    file = note ? type : place + "1";
    mainRel = rel("rIdStory", type, file + ".xml");
    if (note) {
      story = { kind: place, id: 1 };
      body = `<w:p><w:r><w:${place}Reference w:id="1"/></w:r></w:p>`;
      zip.set(
        "word/" + file + ".xml",
        `<w:${type} ${ns}><w:${place} w:id="1">${host}</w:${place}></w:${type}>`,
      );
    } else {
      story = { kind: place, rId: "rIdStory" };
      body = "";
      section = `<w:${place}Reference r:id="rIdStory" w:type="default"/>`;
      const root = place === "header" ? "hdr" : "ftr";
      zip.set("word/" + file + ".xml", `<w:${root} ${ns}>${host}</w:${root}>`);
    }
    const types = await (
      zip.entry("[Content_Types].xml") ?? panic("Missing package part")
    ).text();
    zip.set(
      "[Content_Types].xml",
      types.replace(
        "</Types>",
        `<Override PartName="/word/${file}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/></Types>`,
      ),
    );
  }
  if (inner.includes("imagedata")) {
    const link = rel("rIdImage", "image", "media/dot.png");
    if (file === "document") mainRel += link;
    else
      zip.set(
        `word/_rels/${file}.xml.rels`,
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${link}</Relationships>`,
      );
    zip.set(
      "word/media/dot.png",
      Uint8Array.from(
        atob(
          "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
        ),
        (c) => c.charCodeAt(0),
      ),
    );
  }
  const rels = "word/_rels/document.xml.rels";
  zip.set(
    rels,
    (await (zip.entry(rels) ?? panic("Missing package part")).text()).replace(
      "</Relationships>",
      mainRel + "</Relationships>",
    ),
  );
  zip.set(
    "word/document.xml",
    `<w:document ${ns}><w:body><w:p><w:r><w:t>Tail</w:t></w:r></w:p>${body}<w:sectPr>${section}</w:sectPr></w:body></w:document>`,
  );
  return {
    story,
    part: "word/" + file + ".xml",
    bytes: (await zip.generate()).slice().buffer,
  };
};
for (const place of locations)
  for (const [name, markup] of Object.entries(samples)) {
    test(place + " keeps " + name + " after Enter and typing", async () => {
      const { story, part, bytes } = await fixture(place, markup);
      const { session } = (await openCanonicalDocxSession(bytes)).unwrap();
      const body = session.projection.doc;
      const initial = EditorState.create({
        doc: body,
        selection: TextSelection.create(body, 3),
      });
      publishCanonicalProjection({
        session,
        state: initial,
        commit: session.prepareSplit(initial).unwrap(),
      }).unwrap();
      const doc = session.projectStory(story).unwrap().doc;
      const at = (text: string) => {
        let position = -1;
        doc.descendants((node, p) => {
          if (node.text === text) position = p;
        });
        return position;
      };
      const single = name === "single";
      const protectedBox = !single && name !== "picture" && name !== "unitless";
      if (protectedBox) {
        const inside = at("Alpha");
        expect(inside).toBeGreaterThan(0);
        const typing = EditorState.create({
          doc,
          selection: TextSelection.create(doc, inside),
        });
        const edit = session.prepareReplace(typing, {
          story,
          from: inside,
          to: inside,
          text: "X",
          semantic: "typing",
        });
        expect(edit.isErr()).toBe(true);
        if (edit.isErr())
          expect(edit.error.message).toContain("cannot be saved");
      }
      const from = at(single ? "Alpha" : "Host");
      expect(from).toBeGreaterThan(0);
      const state = EditorState.create({
        doc,
        selection: TextSelection.create(doc, from),
      });
      const commit = session
        .prepareReplace(state, {
          story,
          from,
          to: from,
          text: "New",
          semantic: "typing",
        })
        .unwrap();
      publishCanonicalProjection({ session, state, commit }).unwrap();
      for (const selectiveSave of [true, false]) {
        const { buffer } = await serializeCanonicalSave({
          snapshot: session.captureSaveSnapshot(),
          featureFlags: { selectiveSave },
        });
        const zip = await ZipArchive.read(buffer);
        const xml = await (
          zip.entry(part) ?? panic("Missing package part")
        ).text();
        const reopened = (await openCanonicalDocxSession(buffer)).unwrap()
          .session;
        const visible = reopened.projectStory(story).unwrap().doc.textContent;
        expect(visible).toContain(single ? "NewAlpha" : "NewHost");
        if (protectedBox) {
          const captures: string[] = [];
          doc.descendants((node) => {
            if (node.type.name === "textBox")
              captures.push(node.attrs["_docxAlternateContent"].xml);
          });
          expect(captures).toHaveLength(1);
          expect(xml).toContain(
            captures[0] ?? panic("Missing original drawing"),
          );
        }
        if (!single) {
          expect(xml.match(/<w:pict\b/gu)).toHaveLength(1);
          expect(xml).toContain("Alpha");
          if (markup.includes("Bravo")) expect(xml).toContain("Bravo");
          if (markup.includes("v:line")) expect(xml).toContain("<v:line");
          if (markup.includes("v:oval")) expect(xml).toContain("<v:oval");
          if (name === "picture") {
            expect(xml).toContain("v:imagedata");
            expect(zip.entry("word/media/dot.png")).toBeDefined();
          }
          expect(visible.includes("Alpha")).toBe(protectedBox);
        }
      }
    });
  }

const openBody = async (inner = samples.boxes) => {
  const { bytes } = await fixture("body", inner);
  const { session } = (await openCanonicalDocxSession(bytes)).unwrap();
  const doc = session.projection.doc;
  return {
    session,
    state: EditorState.create({ doc, selection: TextSelection.create(doc, 2) }),
  };
};
const savedBody = async (buffer: ArrayBuffer) => {
  const zip = await ZipArchive.read(buffer);
  return (
    zip.entry("word/document.xml") ?? panic("Missing package part")
  ).text();
};

test("a peer editing the first box on an older client still publishes to both views", async () => {
  const source = samples.boxes.replace("<w:p>", '<w:p w14:paraId="20000001">');
  const { session, state } = await openBody(source);
  const at = { story: "main" as const, blockId: "20000001", offset: 0 };
  const ops: DocumentOp[] = [
    {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at,
      text: "X",
      runProps: INHERIT_RUN_PROPS,
    },
  ];
  const anchor = session.projection.inputAddressAt(2).unwrap();
  expect(
    session
      .prepareOps(state, ops, { type: "text", anchor, head: anchor })
      .isErr(),
  ).toBe(true);
  // Build the same model the earlier reader exposed, with the first shape only.
  const older = structuredClone(readModel(session.document));
  delete older.originalBuffer;
  visitBlockTreeRecords(older.package.document.content, (record) => {
    if (record.type === "paragraph")
      visitParagraphRuns(record, (run) => {
        for (const item of run.content)
          if (item.type === "shape") delete item.alternateContent;
      });
    return BLOCK_TREE_DESCENT.descend;
  });
  const peer = createCanonicalSession(older).unwrap();
  const shown = EditorState.create({ doc: peer.projection.doc });
  const edit = peer
    .prepareOps(shown, ops, { type: "text", anchor, head: anchor })
    .unwrap();
  const sent = publishCanonicalProjection({
    session: peer,
    state: shown,
    commit: edit,
  }).unwrap().state;
  expect(await savedBody(await createDocx(readModel(peer.document)))).toContain(
    "XAlpha",
  );
  const commit = session
    .prepareRemote(state, {
      type: "rebased",
      batches: [
        {
          kind: CLIENT_BATCH_KINDS.EDIT,
          schema: DOCUMENT_OP_SCHEMA_VERSION,
          opId: "old-1",
          actor: "peer",
          revision: 1,
          baseRev: 0,
          ops,
        },
      ],
    })
    .unwrap();
  const next = publishCanonicalProjection({ session, state, commit }).unwrap()
    .state;
  expect(next.doc.textContent).toContain("XAlpha");
  expect(next.doc.textContent).toEqual(sent.doc.textContent);
  for (const selectiveSave of [true, false]) {
    const { buffer } = await serializeCanonicalSave({
      snapshot: session.captureSaveSnapshot(),
      featureFlags: { selectiveSave },
    });
    const xml = await savedBody(buffer);
    // An older peer can still change this shape. Its visible text wins when
    // rebuilding, and the unmodeled siblings cannot accompany that edit.
    expect(xml).toContain("XAlpha");
    expect(xml).not.toContain("Bravo");
  }
});

for (const across of [false, true])
  test(
    "copy the paragraph with its picture " +
      (across ? "to another document" : "beside itself"),
    async () => {
      const source = await openBody();
      const { doc } = source.state;
      const selection = TextSelection.create(
        doc,
        doc.child(0).nodeSize + 1,
        doc.content.size - 2,
      );
      const copy = canonicalCopy(
        source.state.apply(source.state.tr.setSelection(selection)),
      );
      const { session, state } = across
        ? await openBody(first.replace("Alpha", "Other"))
        : source;
      const commit = prepareCanonicalPaste({
        session,
        state,
        slice: copy.slice,
        pasteTarget: 2,
        sourceDocument: readModel(source.session.document),
        sourceCopy: copy,
      }).unwrap();
      const next = publishCanonicalProjection({
        session,
        state,
        commit,
      }).unwrap().state;
      const xml = await savedBody(
        await createDocx(readModel(session.document)),
      );
      expect(xml.match(/Alpha/gu)).toHaveLength(across ? 1 : 2);
      expect(xml.includes("Bravo")).toBe(!across);
      expect(
        await savedBody(await createDocx(readModel(source.session.document))),
      ).toContain("Bravo");
      const from = positionOfText(next, "Alpha");
      expect(
        session
          .prepareReplace(next, {
            from,
            to: from,
            text: "X",
            semantic: "typing",
          })
          .isOk(),
      ).toBe(true);
      const undone = publishCanonicalProjection({
        session,
        state: next,
        commit: session.prepareUndo(next).unwrap(),
      }).unwrap().state;
      expect(undone.doc.eq(state.doc)).toBe(true);
      const redone = publishCanonicalProjection({
        session,
        state: undone,
        commit: session.prepareRedo(undone).unwrap(),
      }).unwrap().state;
      expect(redone.doc.eq(next.doc)).toBe(true);
    },
  );

function positionOfText(state: EditorState, text: string) {
  let at = -1;
  state.doc.descendants((node, p) => {
    if (at === -1 && node.text === text) at = p;
  });
  expect(at).toBeGreaterThan(0);
  return at;
}

test("paste and Replace All cannot change the contents of the group", async () => {
  const { session, state } = await openBody();
  const from = positionOfText(state, "Alpha");
  const caret = state.apply(
    state.tr.setSelection(TextSelection.create(state.doc, from)),
  );
  expect(
    prepareCanonicalPaste({
      session,
      state: caret,
      slice: new Slice(Fragment.from(state.schema.text("X")), 0, 0),
      plain: true,
    }).isErr(),
  ).toBe(true);
  const replace = (p: number) => ({
    type: "replaceText" as const,
    from: p,
    to: p + 1,
    text: "X",
  });
  expect(
    prepareCanonicalCommands(session, state, [
      replace(from),
      replace(2),
    ]).isErr(),
  ).toBe(true);
});

test("the assistant and reviewer can read the first box and receive a refusal", async () => {
  const { session, state } = await openBody();
  const { bytes } = await fixture("body", samples.boxes);
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes);
  const block = reviewer.getContent().find((item) => item.text === "Alpha");
  expect(block).toBeDefined();
  const batch = {
    version: 1 as const,
    mode: "direct" as const,
    operations: [
      {
        id: "edit",
        type: "replaceInBlock" as const,
        blockId: block?.id ?? panic("Missing first text box"),
        find: "Alpha",
        replace: "New",
      },
    ],
  };
  const executor = new CanonicalPublicOperations({
    snapshotState: ({ doc }) => createFolioAIEditSnapshot(doc),
    undoLimit: 2,
    session,
    getState: () => state,
    publish: () => {
      throw new Error("Unexpected edit");
    },
  });
  const editor = executor.apply({
    snapshot: createFolioAIEditSnapshot(state.doc),
    undefinedReferences: "refuse",
    batch,
  });
  const result = reviewer.applyDocumentOperations(batch, {
    undefinedReferences: "refuse",
  });
  for (const skipped of [editor.skipped, result.skipped]) {
    expect(skipped).toMatchObject([
      {
        id: "edit",
        reason: "unsupportedBlock",
        canonicalRefusal: { condition: "invalidRequest" },
      },
    ]);
  }
  expect(await savedBody(await reviewer.toBuffer())).toContain("Bravo");
});

for (const resolution of ["accept", "reject"] as const)
  test(resolution + " beside and inside a composite drawing", async () => {
    const ins = (id: number, text: string) =>
      '<w:ins w:id="' +
      String(id) +
      '" w:author="Reviewer"><w:r><w:t>' +
      text +
      "</w:t></w:r></w:ins>";
    const inner = samples.boxes.replace(
      "<w:r><w:t>Alpha</w:t></w:r>",
      ins(7, "Alpha"),
    );
    const { bytes } = await fixture("body", inner);
    const zip = await ZipArchive.read(bytes);
    zip.set(
      "word/document.xml",
      (await savedBody(bytes)).replace(
        "<w:r><w:t>Host</w:t></w:r>",
        ins(8, "Host"),
      ),
    );
    const { session } = (
      await openCanonicalDocxSession((await zip.generate()).slice().buffer)
    ).unwrap();
    const state = EditorState.create({ doc: session.projection.doc });
    const inside = session.prepareResolve(state, {
      resolution,
      revisionIds: [7],
    });
    expect(inside.isErr()).toBe(true);
    const outside = session
      .prepareResolve(state, { resolution, revisionIds: [8] })
      .unwrap();
    publishCanonicalProjection({ session, state, commit: outside }).unwrap();
    const xml = await savedBody(await createDocx(readModel(session.document)));
    expect(xml).toContain("Bravo");
    expect(xml).toContain("Alpha");
    expect(xml.includes("Host")).toBe(resolution === "accept");
  });

test("removing the picture with its paragraph is allowed and undo restores the entire drawing", async () => {
  const { session, state } = await openBody();
  const blockId = session.projection
    .inputAddressAt(positionOfText(state, "Host"))
    .unwrap().blockId;
  const anchor = session.projection.inputAddressAt(2).unwrap();
  const commit = session
    .prepareOps(
      state,
      [
        {
          type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
          story: "main",
          blockIds: [blockId],
        },
      ],
      { type: "text", anchor, head: anchor },
    )
    .unwrap();
  const after = publishCanonicalProjection({ session, state, commit }).unwrap()
    .state;
  expect(
    await savedBody(await createDocx(readModel(session.document))),
  ).not.toContain("Alpha");
  publishCanonicalProjection({
    session,
    state: after,
    commit: session.prepareUndo(after).unwrap(),
  }).unwrap();
  expect(
    await savedBody(await createDocx(readModel(session.document))),
  ).toContain("Bravo");
});
