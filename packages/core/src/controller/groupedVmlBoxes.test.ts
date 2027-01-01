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

import { createCanonicalEditorHarness } from "../../../../test/canonicalEditorHarness";
import {
  FolioDocxReviewer,
  openComparisonReviewer,
} from "../ai-edits/headless";
import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import { carryDrawingCaptures } from "../canonical/canonicalLockGuard";
import { CanonicalPublicOperations } from "../canonical/canonicalPublicOperations";
import { openCanonicalDocxSession } from "../canonical/canonicalRoomBase";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { normalizeCanonicalSource } from "../canonical/canonicalSourceNormalization";
import { compareDocx } from "../compare/compare";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import {
  BLOCK_TREE_DESCENT,
  visitBlockTreeRecords,
  visitParagraphRuns,
} from "../docx/paragraphTraversal";
import { createDocx, createEmptyDocx } from "../docx/rezip";
import { replayableShapeAlternateContent } from "../docx/shapeAlternateContent";
import { replaceFindMatches } from "../prosemirror/replaceFindMatches";
import type { ShapeContent } from "../types/content";
import type { Document } from "../types/document";
import { readModel } from "../types/documentModel";
import { createDefaultFindOptions, findInDocument } from "../utils/findReplace";
import { canonicalCopy, prepareCanonicalPaste } from "./canonicalClipboard";
import { canonicalReviewHeldRevisionIds } from "./canonicalReview";
import { prepareCanonicalCommands } from "./canonicalStructure";

const office =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ns = `xmlns:sketch="urn:sample:legacy" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="${office}"`;
const rect = (text: string, x: number, unit = "pt") =>
  `<v:rect style="position:absolute;left:${x}${unit};top:0;width:100${unit};height:50${unit}"><v:textbox><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect>`;
const group = (children: string) =>
  `<v:group style="width:300pt;height:60pt" coordsize="300,60">${children}</v:group>`;
const line =
  '<v:line from="0,0" to="100pt,0" o:allowincell="f"><sketch:mark/><w10:wrap type="square"/></v:line>';
const image =
  '<v:shape style="width:12pt;height:12pt"><v:imagedata r:id="rIdImage"/></v:shape>';
const first = rect("Alpha", 0);
const samples = {
  nested: first.replace(
    "</w:t>",
    `</w:t></w:r><w:r><w:pict>${rect("Bravo", 0)}</w:pict>`,
  ),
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
          expect(edit.error.ground).toMatchObject({
            rule: "contentControlLock",
          });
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
          expect(xml.match(/<w:pict\b/gu)).toHaveLength(
            name === "nested" ? 2 : 1,
          );
          expect(xml).toContain("Alpha");
          if (markup.includes("Bravo")) expect(xml).toContain("Bravo");
          if (markup.includes("v:line")) {
            expect(xml).toContain("<v:line");
            expect(xml).toContain('xmlns:sketch="urn:sample:legacy"');
            expect(xml).toContain("xmlns:w10=");
            expect(xml).toContain("xmlns:o=");
          }
          if (markup.includes("v:oval")) expect(xml).toContain("<v:oval");
          if (name === "picture") {
            expect(xml).toContain("v:imagedata");
            expect(zip.entry("word/media/dot.png")).toBeDefined();
            const rels = await zip
              .entry(part.replace("word/", "word/_rels/") + ".rels")
              ?.text();
            expect(rels).toContain("rIdImage");
            expect(rels).toContain("media/dot.png");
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

for (const marked of [false, true])
  for (const mode of ["direct", "tracked-changes"] as const)
    test(
      "the assistant and reviewer skip just the box in " +
        mode +
        (marked ? " with an existing revision" : ""),
      async () => {
        const markup = marked
          ? samples.boxes.replace(
              "<w:r><w:t>Alpha</w:t></w:r>",
              inserted(7, "Alpha"),
            )
          : samples.boxes;
        const { session, state } = await openBody(markup);
        const { bytes } = await fixture("body", markup);
        const reviewer = await FolioDocxReviewer.fromBuffer(bytes);
        const block = reviewer
          .getContent()
          .find((item) => item.text === "Alpha");
        expect(block).toBeDefined();
        const batch = {
          version: 1 as const,
          mode,
          operations: [
            {
              id: "outside",
              type: "replaceInBlock" as const,
              blockId:
                reviewer.getContent().find((x) => x.text === "Tail")?.id ??
                panic("No body"),
              find: "Tail",
              replace: "Else",
            },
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
          publish: (commit) => {
            publishCanonicalProjection({ session, state, commit }).unwrap();
            return true;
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
              reason: "contentControlLock",
              message: expect.stringContaining("a drawing kept as the file"),
            },
          ]);
        }
        expect(session.projection.doc.textContent).toContain("Else");
        const legacy = await FolioDocxReviewer.fromBuffer(bytes);
        const old = legacy.applyOperations(batch.operations, {
          mode,
          undefinedReferences: "refuse",
        });
        expect(old.skipped.map((item) => item.id)).toEqual(["edit"]);
        for (const copy of [legacy, reviewer]) {
          const xml = await savedBody(await copy.toBuffer());
          expect(xml).toContain("Else");
          expect(xml).toContain("Bravo");
        }
      },
    );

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
    const held = canonicalReviewHeldRevisionIds({
      editor: {
        getCanonicalStoryProjection: () => state.doc,
        getDocument: () => session.document,
      },
      state,
      story: "main",
      target: { type: "revisions", ids: [7, 8] },
    });
    expect([...held[resolution]]).toEqual([7]);
    const caret = positionOfText(state, "Alpha") + 1;
    const atCaret = canonicalReviewHeldRevisionIds({
      editor: {
        getCanonicalStoryProjection: () => state.doc,
        getDocument: () => session.document,
      },
      state,
      story: "main",
      target: { type: "range", selection: { from: caret, to: caret } },
    });
    expect([...atCaret[resolution]]).toEqual([7]);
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

for (const removeParagraph of [true, false])
  test(
    "undo restores the whole drawing after deleting " +
      (removeParagraph ? "the paragraph" : "the picture"),
    async () => {
      const { session, state } = await openBody();
      const blockId = session.projection
        .inputAddressAt(positionOfText(state, "Host"))
        .unwrap().blockId;
      const anchor = session.projection.inputAddressAt(2).unwrap();
      let at = -1;
      state.doc.descendants((node, pos) => {
        if (node.type.name === "textBoxAnchor") at = pos;
      });
      expect(at).toBeGreaterThan(0);
      const commit = !removeParagraph
        ? session
            .prepareReplace(state, {
              from: at,
              to: at + 1,
              text: "",
              semantic: "typing",
            })
            .unwrap()
        : session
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
      const after = publishCanonicalProjection({
        session,
        state,
        commit,
      }).unwrap().state;
      expect(
        await savedBody(await createDocx(readModel(session.document))),
      ).not.toContain("Alpha");
      const restored = publishCanonicalProjection({
        session,
        state: after,
        commit: session.prepareUndo(after).unwrap(),
      }).unwrap().state;
      for (const selectiveSave of [true, false]) {
        const { buffer } = await serializeCanonicalSave({
          snapshot: session.captureSaveSnapshot(),
          featureFlags: { selectiveSave },
        });
        expect(await savedBody(buffer)).toContain("Bravo");
      }
      const redone = publishCanonicalProjection({
        session,
        state: restored,
        commit: session.prepareRedo(restored).unwrap(),
      }).unwrap().state;
      expect(redone.doc.eq(after.doc)).toBe(true);
    },
  );

const inserted = (id: number, word: string) =>
  `<w:ins w:id="${String(id)}" w:author="Reviewer"><w:r><w:t>${word}</w:t></w:r></w:ins>`;

for (const place of ["body", "cell", "header", "footnote"] as const) {
  for (const resolution of ["accept", "reject"] as const)
    for (const mixed of [true, false]) {
      test(
        place +
          " " +
          resolution +
          " all leaves only the locked revision pending, mixed " +
          String(mixed),
        async () => {
          const { bytes, part } = await fixture(
            place,
            samples.boxes.replace(
              "<w:r><w:t>Alpha</w:t></w:r>",
              inserted(7, "Alpha"),
            ),
          );
          const zip = await ZipArchive.read(bytes);
          if (mixed) {
            const file = zip.entry(part) ?? panic("Missing story");
            zip.set(
              part,
              (await file.text()).replace(
                "<w:r><w:t>Host</w:t></w:r>",
                inserted(8, "Host"),
              ),
            );
          }
          const source = (await zip.generate()).slice().buffer;
          const reviewer = await FolioDocxReviewer.fromBuffer(source);
          const viewed = await ZipArchive.read(
            await createDocx(reviewer.toResolvedDocument(resolution)),
          );
          const view = await viewed.entry(part)?.text();
          expect(view).toContain("Bravo");
          expect(view).toContain("Alpha");
          expect(view?.includes("Host")).toBe(
            !mixed || resolution === "accept",
          );
          const all =
            resolution === "accept"
              ? reviewer.acceptAll()
              : reviewer.rejectAll();
          expect(all.resolved).toBe(mixed ? 1 : 0);
          expect(all.skipped).toMatchObject([
            { id: 7, reason: "unsupported", element: "w:pict" },
          ]);
          const saved = await ZipArchive.read(await reviewer.toBuffer());
          const xml = await saved.entry(part)?.text();
          expect(xml).toContain("Bravo");
          expect(xml).toContain("Alpha");
          expect(xml?.includes("Host")).toBe(!mixed || resolution === "accept");
          if (place === "body" || place === "cell") {
            const { session } = (
              await openCanonicalDocxSession(source)
            ).unwrap();
            const state = EditorState.create({ doc: session.projection.doc });
            const decision = session.prepareResolve(state, {
              resolution,
              revisionIds: mixed ? [7, 8] : [7],
            });
            if (!mixed) {
              expect(decision.isErr()).toBe(true);
              return;
            }
            const commit = decision.unwrap();
            expect(commit.lockHeld).toEqual([7]);
            const next = publishCanonicalProjection({
              session,
              state,
              commit,
            }).unwrap().state;
            const back = publishCanonicalProjection({
              session,
              state: next,
              commit: session.prepareUndo(next).unwrap(),
            }).unwrap().state;
            expect(back.doc.eq(state.doc)).toBe(true);
          }
        },
      );
    }
}

test("the dialog replaces the body hit and counts the text box separately", async () => {
  const { session } = await openBody(samples.boxes.replace("Alpha", "Tail"));
  const document = readModel(session.document);
  const matches = findInDocument(document, "Tail", createDefaultFindOptions());
  expect(matches).toHaveLength(2);
  const harness = createCanonicalEditorHarness(document, "editing");
  try {
    expect(replaceFindMatches(harness.view, matches, "Done")).toEqual({
      replacedCount: 1,
      skippedCount: 1,
    });
    expect(harness.view.state.doc.textContent).toBe("DoneHostTail");
    expect(harness.history.undo()).toBe(true);
    expect(harness.view.state.doc.textContent).toBe("TailHostTail");
  } finally {
    harness.dispose();
  }
});

for (const other of [first, samples.boxes.replace("Bravo", "Second")])
  test(
    "a repeated shape id does not hold a neighboring edit " +
      String(other.length),
    async () => {
      const picture = (text: string) =>
        text.replace("<v:rect ", '<v:rect id="5" ');
      const { session, state } = await openBody(
        picture(samples.boxes) +
          "</w:pict></w:r><w:r><w:pict>" +
          picture(other),
      );
      const from = positionOfText(state, "Host");
      const commit = session
        .prepareReplace(state, {
          from,
          to: from,
          text: "New",
          semantic: "typing",
        })
        .unwrap();
      publishCanonicalProjection({ session, state, commit }).unwrap();
      const xml = await savedBody(
        await createDocx(readModel(session.document)),
      );
      expect(xml).toContain("NewHost");
      expect(xml).toContain("Bravo");
      if (other.includes("Second")) expect(xml).toContain("Second");
    },
  );
test("a line drawn in the box's own text remains with its editable text", async () => {
  const { session, state } = await openBody(
    first.replace("</w:t>", "</w:t></w:r><w:r><w:pict>" + line + "</w:pict>"),
  );
  const from = positionOfText(state, "Alpha");
  const commit = session
    .prepareReplace(state, { from, to: from, text: "New", semantic: "typing" })
    .unwrap();
  publishCanonicalProjection({ session, state, commit }).unwrap();
  for (const selectiveSave of [true, false]) {
    const { buffer } = await serializeCanonicalSave({
      snapshot: session.captureSaveSnapshot(),
      featureFlags: { selectiveSave },
    });
    const xml = await savedBody(buffer);
    expect(xml).toContain("NewAlpha");
    expect(xml).toContain("<v:line");
  }
});

test("the saved proposal inside the drawing is named, the proposal beside it restages", async () => {
  const { bytes } = await fixture("body", samples.boxes);
  // The comparison opener can record a suggestion without the editor's locks.
  const source = await openComparisonReviewer(bytes, { author: "Editor" });
  const operation = (id: string, find: string) => ({
    id,
    type: "replaceInBlock" as const,
    blockId:
      source.getContent().find((x) => x.text === find)?.id ??
      panic("Missing target"),
    find,
    replace: "Edited",
  });
  const applied = source.applyOperations(
    [operation("inside", "Alpha"), operation("beside", "Tail")],
    { mode: "suggested", undefinedReferences: "refuse" },
  );
  expect(applied.applied).toHaveLength(2);
  const reader = await FolioDocxReviewer.fromBuffer(bytes);
  expect(
    reader.loadPendingSuggestions(source.exportPendingSuggestions()),
  ).toEqual([
    { status: "stale", suggestionId: "inside", reason: "applyFailed" },
    { status: "restaged", suggestionId: "beside" },
  ]);
  expect(reader.acceptSuggestion("beside")).toBe(true);
  const xml = await savedBody(await reader.toBuffer());
  expect(xml).toContain("Edited");
  expect(xml).toContain("Alpha");
  expect(xml).toContain("Bravo");
});

test("undo and redo of a letter beside a group preserve both boxes", async () => {
  const { session, state } = await openBody();
  const from = positionOfText(state, "Host");
  const changed = publishCanonicalProjection({
    session,
    state,
    commit: session
      .prepareReplace(state, {
        from,
        to: from,
        text: "New",
        semantic: "typing",
      })
      .unwrap(),
  }).unwrap().state;
  const back = publishCanonicalProjection({
    session,
    state: changed,
    commit: session.prepareUndo(changed).unwrap(),
  }).unwrap().state;
  expect(back.doc.eq(state.doc)).toBe(true);
  const again = publishCanonicalProjection({
    session,
    state: back,
    commit: session.prepareRedo(back).unwrap(),
  }).unwrap().state;
  expect(again.doc.eq(changed.doc)).toBe(true);
  const xml = await savedBody(await createDocx(readModel(session.document)));
  expect(xml).toContain("NewHost");
  expect(xml).toContain("Bravo");
});

for (const name of ["boxes", "line"] as const)
  test(
    "a comparison can still mark a change in the first box beside " + name,
    async () => {
      const base = await fixture("body", samples[name]);
      const revised = await fixture(
        "body",
        samples[name].replace("Alpha", "Changed"),
      );
      const result = await compareDocx(base.bytes, revised.bytes, {
        author: "Editor",
        timestamp: "2026-12-07T12:00:00.000Z",
      });
      const xml = await savedBody(result.unwrap().buffer);
      expect(xml).toContain("Changed");
      expect(xml).toContain("Alpha");
    },
  );

const nestedDrawing = "<w:r><w:pict>" + rect("Nested", 0) + "</w:pict></w:r>";
const boxTable = (cell: string) =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' +
  cell +
  "</w:tc></w:tr></w:tbl>";
const withBoxContent = (inline: string, blocks = "") =>
  group(
    first.replace("</w:p>", inline + "</w:p>" + blocks) + rect("Bravo", 150),
  );
const control =
  '<w:sdt><w:sdtPr><w:id w:val="98"/></w:sdtPr><w:sdtContent>' +
  nestedDrawing +
  "</w:sdtContent></w:sdt>";
const revision = (tag: "ins" | "del") =>
  "<w:" +
  tag +
  ' w:id="7" w:author="Reviewer">' +
  nestedDrawing +
  "</w:" +
  tag +
  ">";
const emptyCell = boxTable("<w:p/>");

// Cross inline normalization with block endings. Neither generated ids nor
// closing paragraphs belong in the captured drawing.
for (const [kind, inline] of Object.entries({
  insertion: revision("ins"),
  deletion: revision("del"),
  hyperlink: '<w:hyperlink w:anchor="mark">' + nestedDrawing + "</w:hyperlink>",
  field: '<w:fldSimple w:instr="PAGE">' + nestedDrawing + "</w:fldSimple>",
  control,
  drawing: nestedDrawing,
  empty: "<w:r/>",
  mixed: control + "<w:r/>" + revision("ins"),
}))
  for (const [ending, blocks] of Object.entries({
    paragraph: "",
    table: boxTable("<w:p><w:r><w:t>Cell</w:t></w:r></w:p>"),
    emptyCell,
    nestedTable: boxTable(emptyCell + "<w:p/>"),
    tableDrawing: boxTable("<w:p>" + nestedDrawing + "</w:p>"),
  }))
    test(
      "a grouped drawing survives opening and editing beside " +
        kind +
        " ending in " +
        ending,
      async () => {
        const { bytes } = await fixture("body", withBoxContent(inline, blocks));
        const { session, document } = (
          await openCanonicalDocxSession(bytes)
        ).unwrap();
        const host = document.package.document.content[1];
        const run = host?.type === "paragraph" ? host.content[1] : undefined;
        const item = run?.type === "run" ? run.content[0] : undefined;
        if (item?.type !== "shape") return panic("Missing grouped shape");
        const xml =
          item.alternateContent?.verbatimXml ??
          panic("Missing original drawing");
        expect(xml).toContain("Bravo");
        const state = EditorState.create({ doc: session.projection.doc });
        const inside = positionOfText(state, "Alpha");
        const edit = session.prepareReplace(state, {
          from: inside,
          to: inside,
          text: "X",
          semantic: "typing",
        });
        expect(edit.isErr()).toBe(true);
        if (edit.isErr())
          expect(edit.error.ground).toMatchObject({
            rule: "contentControlLock",
          });
        const from = positionOfText(state, "Host");
        const commit = session
          .prepareReplace(state, {
            from,
            to: from,
            text: "New",
            semantic: "typing",
          })
          .unwrap();
        publishCanonicalProjection({ session, state, commit }).unwrap();
        const check = async (buffer: ArrayBuffer) => {
          const body = await savedBody(buffer);
          expect(body).toContain("NewHost");
          expect(body).toContain(xml);
        };
        for (const selectiveSave of [true, false]) {
          const { buffer } = await serializeCanonicalSave({
            snapshot: session.captureSaveSnapshot(),
            featureFlags: { selectiveSave },
          });
          await check(buffer);
        }
        const reviewer = await FolioDocxReviewer.fromBuffer(bytes);
        const blockId =
          reviewer.getContent().find((x) => x.text.includes("Host"))?.id ??
          panic("Missing host");
        expect(
          reviewer.applyDocumentOperations(
            {
              version: 1,
              mode: "direct",
              operations: [
                {
                  id: "host",
                  type: "replaceInBlock",
                  blockId,
                  find: "Host",
                  replace: "NewHost",
                },
              ],
            },
            { undefinedReferences: "refuse" },
          ).skipped,
        ).toEqual([]);
        await check(await reviewer.toBuffer());
        await check(await createDocx(reviewer.toDocument()));
      },
    );

const HELD_CONTROL = 97;
const openHeldControl = async (lock: string) => {
  const { bytes } = await fixture("body", withBoxContent("", emptyCell));
  const zip = await ZipArchive.read(bytes);
  zip.set(
    "word/document.xml",
    (await savedBody(bytes))
      .replace(
        "<w:r><w:pict>",
        `<w:sdt><w:sdtPr><w:id w:val="${String(HELD_CONTROL)}"/>${lock && `<w:lock w:val="${lock}"/>`}</w:sdtPr><w:sdtContent><w:r><w:t>Held</w:t></w:r><w:r><w:pict>`,
      )
      .replace(
        "</w:pict></w:r></w:p><w:sectPr>",
        "</w:pict></w:r></w:sdtContent></w:sdt></w:p><w:sectPr>",
      ),
  );
  const { session, document } = (
    await openCanonicalDocxSession((await zip.generate()).slice().buffer)
  ).unwrap();
  return {
    document,
    session,
    state: EditorState.create({ doc: session.projection.doc }),
  };
};
type HeldSession = Pick<
  Awaited<ReturnType<typeof openHeldControl>>,
  "session" | "state"
>;
const typeBefore = ({ session, state }: HeldSession, word: string) => {
  const from = positionOfText(state, word);
  return session.prepareReplace(state, {
    from,
    to: from,
    text: "X",
    semantic: "typing",
  });
};
const published = (
  { session, state }: HeldSession,
  commit: ReturnType<typeof typeBefore>,
): HeldSession => ({
  session,
  state: publishCanonicalProjection({
    session,
    state,
    commit: commit.unwrap(),
  }).unwrap().state,
});

for (const lock of ["", "contentLocked", "sdtContentLocked"])
  test(
    "typing beside a rebuilt group in a control held by " + (lock || "no lock"),
    async () => {
      const opened = await openHeldControl(lock);
      const once = published(opened, typeBefore(opened, "Host"));
      const twice = published(once, typeBefore(once, "XHost"));
      const back = published(twice, twice.session.prepareUndo(twice.state));
      expect(back.state.doc.textContent).toBe(once.state.doc.textContent);
      const again = published(back, back.session.prepareRedo(back.state));
      expect(again.state.doc.textContent).toBe(twice.state.doc.textContent);
      const xml = await savedBody(
        await createDocx(readModel(again.session.document)),
      );
      expect(xml).toContain("XXHost");
      expect(xml).toContain("Bravo");
    },
  );

const heldHost = (document: Document) => {
  const host = document.package.document.content[1];
  if (host?.type !== "paragraph") return panic("Missing host");
  const held = host.content.find((item) => item.type === "inlineSdt");
  if (held?.type !== "inlineSdt") return panic("Missing control");
  for (const run of held.content)
    if (run.type === "run")
      for (const item of run.content)
        if (item.type === "shape" && item.alternateContent)
          return { host, item, capture: item.alternateContent };
  return panic("Missing grouped shape");
};
/** The operation giving the host paragraph what `change` makes of it. */
const rewriteHost = (
  { session }: HeldSession,
  change: (held: ReturnType<typeof heldHost>) => void,
): DocumentOp => {
  const { host } = heldHost(readModel(session.document));
  const copy = structuredClone(readModel(session.document));
  const next = heldHost(copy);
  change(next);
  return {
    type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
    story: "main",
    blockId: host.paraId ?? panic("Missing host id"),
    expected: host.content,
    content: next.host.content,
  };
};
const applyOp = ({ session, state }: HeldSession, op: DocumentOp) => {
  const anchor = session.projection.inputAddressAt(2).unwrap();
  return session.prepareOps(state, [op], {
    type: "text",
    anchor,
    head: anchor,
  });
};

for (const lock of ["contentLocked", "sdtContentLocked"])
  for (const prior of [undefined, "Tail", "Host"])
    test(`${lock} holds a rebuilt group ${prior ? "after typing in " + prior : "at once"}`, async () => {
      const opened = await openHeldControl(lock);
      const now = prior ? published(opened, typeBefore(opened, prior)) : opened;
      const { session, state } = now;
      let drawing = -1;
      state.doc.descendants((node, at) => {
        if (node.type.name === "textBoxAnchor") drawing = at;
      });
      expect(drawing).toBeGreaterThan(0);
      const standing = session.document;
      const read = heldHost(opened.document).capture;
      const captureAsRead = rewriteHost(now, ({ item }) => {
        item.alternateContent = read;
      });
      const attempts = {
        text: typeBefore(now, "Held"),
        box: typeBefore(now, "Alpha"),
        deletedDrawing: session.prepareReplace(state, {
          from: drawing,
          to: drawing + 1,
          text: "",
          semantic: "typing",
        }),
        replacedDrawing: applyOp(
          now,
          rewriteHost(now, ({ item, capture }) => {
            item.alternateContent = {
              ...capture,
              verbatimXml: capture.verbatimXml.replace("Bravo", "Other"),
            };
          }),
        ),
        resizedDrawing: applyOp(
          now,
          rewriteHost(now, ({ item }) => {
            item.shape.size.width += 1;
          }),
        ),
        captureAsRead: applyOp(now, captureAsRead),
        captureAsReadByPeer: session.prepareRemote(state, {
          type: "rebased",
          batches: [
            {
              kind: CLIENT_BATCH_KINDS.EDIT,
              schema: DOCUMENT_OP_SCHEMA_VERSION,
              opId: "peer-1",
              actor: "peer",
              revision: 1,
              baseRev: 0,
              ops: [captureAsRead],
            },
          ],
        }),
        unwrappedControl: applyOp(
          now,
          rewriteHost(now, ({ host }) => {
            host.content = host.content.flatMap((item) =>
              item.type === "inlineSdt" ? item.content : [item],
            );
          }),
        ),
        removedControl: applyOp(
          now,
          rewriteHost(now, ({ host }) => {
            host.content = host.content.filter(
              (item) => item.type !== "inlineSdt",
            );
          }),
        ),
      };
      const refused = Object.fromEntries(
        Object.entries(attempts).map(([name, result]) => [
          name,
          result.isErr() ? (result.error.ground?.rule ?? "other") : "allowed",
        ]),
      );
      const held = "contentControlLock";
      // `contentLocked` lets the whole control go, as Word does.
      const removal = lock === "contentLocked" ? "allowed" : held;
      expect(refused).toEqual({
        text: held,
        box: held,
        deletedDrawing: held,
        replacedDrawing: held,
        resizedDrawing: held,
        captureAsRead: held,
        captureAsReadByPeer: held,
        unwrappedControl: removal,
        removedControl: removal,
      });
      expect(session.document).toBe(standing);
      for (const selectiveSave of [true, false]) {
        const { buffer } = await serializeCanonicalSave({
          snapshot: session.captureSaveSnapshot(),
          featureFlags: { selectiveSave },
        });
        const xml = await savedBody(buffer);
        for (const text of ["Held", "Alpha", "Bravo"])
          expect(xml).toContain(text);
        expect(xml.match(/<v:rect\b/gu)).toHaveLength(2);
      }
    });

test("a host edit before normalization stays edited on cloning and reopening", async () => {
  const { bytes } = await fixture("body", withBoxContent("", emptyCell));
  const { document } = (await openCanonicalDocxSession(bytes)).unwrap();
  const copy = structuredClone(document);
  visitBlockTreeRecords(copy.package.document.content, (record) => {
    if (record.type === "paragraph")
      visitParagraphRuns(record, (run) => {
        for (const item of run.content)
          if (item.type === "text" && item.text === "Alpha")
            item.text = "EditedAlpha";
      });
    return BLOCK_TREE_DESCENT.descend;
  });
  let model = copy;
  for (let round = 0; round < 2; round++) {
    const session = createCanonicalSession(structuredClone(model)).unwrap();
    expect(session.projection.doc.textContent).toContain("EditedAlpha");
    model = readModel(session.document);
    const xml = await savedBody(await createDocx(model));
    expect(xml).toContain("EditedAlpha");
  }
});

test("an enclosing insertion held by a drawing can still be read as rejected", async () => {
  const { bytes } = await fixture(
    "body",
    samples.boxes.replace("<w:r><w:t>Alpha</w:t></w:r>", inserted(7, "Alpha")),
  );
  const zip = await ZipArchive.read(bytes);
  zip.set(
    "word/document.xml",
    (await savedBody(bytes))
      .replace("<w:r><w:t>Host</w:t></w:r>", "")
      .replace(
        "<w:r><w:pict>",
        '<w:ins w:id="8" w:author="Reviewer"><w:r><w:pict>',
      )
      .replace("</w:pict></w:r>", "</w:pict></w:r></w:ins>"),
  );
  const source = (await zip.generate()).slice().buffer;
  const reviewer = await FolioDocxReviewer.fromBuffer(source);
  const redline = await savedBody(
    await createDocx(reviewer.toResolvedDocument("reject")),
  );
  expect(redline).toContain("Bravo");
  expect(reviewer.rejectAll().skipped).toEqual(
    expect.arrayContaining(
      [7, 8].map((id) =>
        expect.objectContaining({
          id,
          reason: "unsupported",
          element: "w:pict",
        }),
      ),
    ),
  );
});

for (const place of locations)
  for (const count of [1, 2])
    test(
      place + " keeps a closing group after " + count + " tables",
      async () => {
        const { bytes, part, story } = await fixture(
          place,
          withBoxContent("", emptyCell),
        );
        const zip = await ZipArchive.read(bytes);
        const host = "<w:p><w:r><w:t>Host";
        const xml = await (zip.entry(part) ?? panic("Missing story")).text();
        zip.set(part, xml.replace(host, emptyCell.repeat(count) + host));
        const { session } = (
          await openCanonicalDocxSession((await zip.generate()).slice().buffer)
        ).unwrap();
        const doc = session.projectStory(story).unwrap().doc;
        const inside = positionOfText(EditorState.create({ doc }), "Alpha");
        const state = EditorState.create({
          doc,
          selection: TextSelection.create(doc, inside),
        });
        const result = session.prepareReplace(state, {
          story,
          from: inside,
          to: inside,
          text: "X",
          semantic: "typing",
        });
        expect(result.isErr()).toBe(true);
        if (result.isErr())
          expect(result.error.ground).toMatchObject({
            rule: "contentControlLock",
          });
      },
    );

for (const changed of ["none", "first", "last"]) {
  test(
    "a shared capture after a block insertion with " + changed + " copy edited",
    async () => {
      const { bytes } = await fixture("body", withBoxContent("", emptyCell));
      const { document } = (await openCanonicalDocxSession(bytes)).unwrap();
      const source = structuredClone(document);
      const blocks = source.package.document.content;
      const groupAt = (block: (typeof blocks)[number] | undefined) => {
        const run = block?.type === "paragraph" ? block.content[1] : undefined;
        const item = run?.type === "run" ? run.content[0] : undefined;
        if (item?.type !== "shape") return panic("Missing original shape");
        return item;
      };
      const host = blocks[1] ?? panic("Missing host");
      const copy = structuredClone(host);
      if (copy.type === "paragraph") copy.paraId = "31ABCDEF";
      groupAt(copy).alternateContent =
        groupAt(host).alternateContent ?? panic("Missing capture");
      blocks.push(copy);
      if (changed !== "none") {
        const inner = groupAt(changed === "first" ? host : copy).shape.textBody
          ?.content[0];
        const run = inner?.type === "paragraph" ? inner.content[0] : undefined;
        const text = run?.type === "run" ? run.content[0] : undefined;
        if (text?.type !== "text") return panic("Missing text");
        text.text = "Edited";
      }
      const target = normalizeCanonicalSource(source).document;
      const out = target.package.document.content;
      // Simulate an opening pass inserting a block before the drawings.
      out.splice(1, 0, { type: "paragraph", content: [] });
      carryDrawingCaptures(source, target);
      expect(
        out
          .slice(2)
          .map((block) => !!replayableShapeAlternateContent(groupAt(block))),
      ).toEqual(changed === "none" ? [true, true] : [false, false]);
    },
  );
}

test("nested drawing captures compare child data without embedding child fingerprints", async () => {
  const chain = (depth: number): string =>
    withBoxContent(
      "",
      boxTable(
        depth === 1
          ? "<w:p/>"
          : "<w:p><w:r><w:pict>" + chain(depth - 1) + "</w:pict></w:r></w:p>",
      ),
    );
  const { session } = await openBody(chain(3));
  const doc = structuredClone(readModel(session.document));
  const captures: ShapeContent[] = [];
  visitBlockTreeRecords(doc.package.document.content, (r) => {
    if (r.type === "paragraph")
      visitParagraphRuns(r, (run) => {
        for (const item of run.content)
          if (item.type === "shape") captures.push(item);
      });
    return BLOCK_TREE_DESCENT.descend;
  });
  expect(captures).toHaveLength(3);
  const [outer, , child] = captures;
  if (!outer || !child?.alternateContent)
    return panic("Missing nested capture");
  const xml = replayableShapeAlternateContent(outer);
  expect(xml).toContain("Bravo");
  const old = child.alternateContent.verbatimFingerprint;
  child.alternateContent.verbatimFingerprint = "Derived only";
  expect(replayableShapeAlternateContent(outer)).toBe(xml);
  child.alternateContent.verbatimFingerprint = old;
  const size = child.shape.size;
  child.shape.size = { ...size, width: size.width + 1 };
  expect(replayableShapeAlternateContent(outer)).toBeUndefined();
  child.shape.size = size;
  const p = child.shape.textBody?.content[0];
  const run = p?.type === "paragraph" ? p.content[0] : undefined;
  const text = run?.type === "run" ? run.content[0] : undefined;
  if (text?.type !== "text") return panic("Missing child text");
  text.text = "Edited";
  expect(replayableShapeAlternateContent(outer)).toBeUndefined();
  text.text = "Alpha";
  expect(replayableShapeAlternateContent(outer)).toBe(xml);
  child.alternateContent.verbatimXml =
    child.alternateContent.verbatimXml.replace("Bravo", "Other");
  expect(replayableShapeAlternateContent(outer)).toBeUndefined();
  let seen = 0;
  session.projection.doc.descendants((node) => {
    if (node.type.name !== "textBox") return;
    const value = node.attrs["_docxAlternateContent"];
    if (seen++ === 0)
      expect(value.fingerprint).toContain('"shapeFingerprint":null');
  });
  expect(seen).toBe(3);
});
