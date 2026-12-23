import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { Fragment, Slice } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  type CanonicalCommit,
  type CanonicalSession,
  createCanonicalSession,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import { createEmptyDocument } from "../utils/createDocument";
import { prepareCanonicalPaste } from "./canonicalClipboard";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${R}" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"`;
const BOX_TEXT =
  '<w:p w14:paraId="20000001"><w:r><w:t>Inside</w:t></w:r></w:p>';
const drawing = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="4000000" cy="2000000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="2000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${BOX_TEXT}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

const HOSTS = {
  // Text beside the box: the paragraph projects, with the box after it.
  inline: `<w:p w14:paraId="10000001"><w:r><w:t>Host</w:t></w:r>${drawing}</w:p>`,
  // Only the box: the box stands where its paragraph was.
  standalone: `<w:p w14:paraId="10000001">${drawing}</w:p>`,
} as const;

const boxedPackage = async (host: string) => {
  const zip = await ZipArchive.read(await createDocx(createEmptyDocument()));
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>${host}` +
      '<w:p w14:paraId="10000002"><w:r><w:t>Next</w:t></w:r></w:p><w:sectPr/></w:body></w:document>',
  );
  return (await zip.generate({ compression: "store" })).buffer;
};

const session = async (
  host: keyof typeof HOSTS,
  mode: "editing" | "suggesting" = "editing",
) => {
  const created = await sessionWithHost(HOSTS[host]);
  if (mode === "suggesting")
    created.setMode({ type: "suggesting", author: "Reviewer" });
  return created;
};

const sessionWithHost = async (host: string) => {
  const parsed = await parseDocx(
    (await prepareCanonicalDocxInput(await boxedPackage(host))).unwrap(),
    { preloadFonts: false, detectVariables: false },
  );
  return createCanonicalSession(parsed).unwrap();
};

const stateFor = (current: CanonicalSession) =>
  EditorState.create({ schema, doc: current.projection.doc });
const accept = (state: EditorState, commit: CanonicalCommit) => {
  const next = state.apply(commit.transaction);
  expect(commit.publish().isOk()).toBe(true);
  return next;
};
const at = (state: EditorState, text: string, offset = text.length) => {
  let found: number | undefined;
  state.doc.descendants((node, position) => {
    if (found !== undefined) return false;
    if (node.isText && node.text === text) found = position + offset;
    return true;
  });
  return found ?? panic(`No text ${text}`);
};
const select = (state: EditorState, from: number, to = from) =>
  state.apply(state.tr.setSelection(TextSelection.create(state.doc, from, to)));

const savedXml = async (current: CanonicalSession) => {
  const saved = await serializeCanonicalSave({
    snapshot: current.captureSaveSnapshot(),
    featureFlags: { selectiveSave: true },
  });
  const zip = await ZipArchive.read(saved.buffer);
  return (await zip.entry("word/document.xml")?.text()) ?? "";
};
const boxCount = (xml: string) => xml.split("<w:txbxContent>").length - 1;

describe("text boxes in the canonical session", () => {
  test("a box beside text leaves the next normalized paragraph at its source position", async () => {
    const original =
      '<w:p w14:paraId="10000003"><w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r><w:r><w:t>Kept</w:t></w:r></w:p>';
    const current = await sessionWithHost(HOSTS.inline + original);
    const state = stateFor(current);
    expect(state.doc.childCount).toBe(4);
    const end = at(state, "Next");
    accept(
      state,
      current.prepareReplace(state, { from: end, to: end, text: "!" }).unwrap(),
    );
    const snapshot = current.captureSaveSnapshot();
    const saved = await serializeCanonicalSave({
      snapshot,
      options: { mode: "full" },
    });
    const xml = await (
      await ZipArchive.read(saved.buffer)
    )
      .entry("word/document.xml")
      ?.text();
    expect(xml).toContain("Next!");
    expect(xml).toContain(original);
  });

  test("a table at the end of a text box allows two baselines and undo across them", async () => {
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${BOX_TEXT}</w:tc></w:tr></w:tbl>`;
    const current = await sessionWithHost(
      HOSTS.inline.replace(BOX_TEXT, table),
    );
    const original = current.document;
    let state = stateFor(current);
    const save = async () => {
      const snapshot = current.captureSaveSnapshot();
      const saved = await serializeCanonicalSave({
        snapshot,
        options: { mode: "full" },
      });
      const xml = await (
        await ZipArchive.read(saved.buffer)
      )
        .entry("word/document.xml")
        ?.text();
      expect(xml).toContain(`<w:txbxContent>${table}</w:txbxContent>`);
      expect(current.beginSaveBaseline(snapshot.version)).toBe(true);
      const reopened = await parseDocx(saved.buffer, { preloadFonts: false });
      expect(current.completeSaveBaseline(snapshot.version, reopened)).toBe(
        true,
      );
      expect(current.captureSaveSnapshot().saveBaseline?.buffer).toBe(
        reopened.originalBuffer,
      );
      return xml;
    };
    const end = at(state, "Next");
    state = accept(
      state,
      current.prepareReplace(state, { from: end, to: end, text: "!" }).unwrap(),
    );
    expect(await save()).toContain("Next!");
    expect(await save()).toContain("Next!");
    accept(state, current.prepareUndo(state).unwrap());
    expect(current.document).toEqual(original);
    expect(await savedXml(current)).toContain(">Next<");
  });

  test("a baseline needs a snapshot of its own version", async () => {
    const current = await session("inline");
    const doc = await parseDocx(await boxedPackage(HOSTS.inline), {
      preloadFonts: false,
    });
    expect(current.beginSaveBaseline(current.version)).toBe(true);
    expect(current.completeSaveBaseline(current.version, doc)).toBe(false);
    current.captureSaveSnapshot();
    const state = stateFor(current);
    const end = at(state, "Next");
    accept(
      state,
      current.prepareReplace(state, { from: end, to: end, text: "!" }).unwrap(),
    );
    expect(current.beginSaveBaseline(current.version)).toBe(true);
    expect(current.completeSaveBaseline(current.version, doc)).toBe(false);
  });

  for (const host of ["inline", "standalone"] as const) {
    test(`a box ${host === "inline" ? "beside text" : "on its own"} opens, and typing beside it saves the box as it was`, async () => {
      const current = await session(host);
      let state = stateFor(current);
      const end = at(state, "Next");
      state = select(state, end);
      state = accept(
        state,
        current
          .prepareReplace(state, { from: end, to: end, text: "!" })
          .unwrap(),
      );
      const xml = await savedXml(current);
      expect(xml).toContain("Next!");
      expect(boxCount(xml)).toBe(1);
      expect(xml).toContain(`<w:txbxContent>${BOX_TEXT}</w:txbxContent>`);
    });

    for (const mode of ["editing", "suggesting"] as const)
      test(`typing inside a box ${host === "inline" ? "beside text" : "on its own"} in ${mode} mode saves into the box, and undo is exact`, async () => {
        const current = await session(host, mode);
        const before = current.document;
        let state = stateFor(current);
        const inside = at(state, "Inside", 3);
        state = select(state, inside);
        state = accept(
          state,
          current
            .prepareReplace(state, { from: inside, to: inside, text: "x" })
            .unwrap(),
        );
        expect(state.doc.eq(current.projection.doc)).toBe(true);
        const xml = await savedXml(current);
        expect(boxCount(xml)).toBe(1);
        const box = xml.slice(
          xml.indexOf("<w:txbxContent>"),
          xml.indexOf("</w:txbxContent>"),
        );
        expect(box).toContain('w14:paraId="20000001"');
        if (mode === "editing") expect(box).toContain("<w:t>Insxide</w:t>");
        else {
          expect(box).toContain("<w:ins ");
          expect(box).toContain("<w:t>x</w:t>");
        }
        state = accept(state, current.prepareUndo(state).unwrap());
        expect(current.document).toEqual(before);
      });

    // A box is a story of its own: no selection runs between it and the
    // story drawing it.
    test(`a selection reaching into a box ${host === "inline" ? "beside text" : "on its own"} refuses`, async () => {
      const current = await session(host);
      const before = current.document;
      let state = stateFor(current);
      const from = at(state, "Inside", 3);
      const to = at(state, "Next", 2);
      state = select(state, from, to);
      expect(
        current.prepareReplace(state, { from, to, text: "" }).isErr(),
      ).toBe(true);
      expect(current.document).toEqual(before);
    });
  }

  test("typing in the paragraph that holds a box rewrites it with the box kept", async () => {
    const current = await session("inline");
    let state = stateFor(current);
    const end = at(state, "Host");
    state = select(state, end);
    state = accept(
      state,
      current.prepareReplace(state, { from: end, to: end, text: "!" }).unwrap(),
    );
    const xml = await savedXml(current);
    expect(xml).toContain("Host!");
    expect(xml).toContain(`<w:txbxContent>${BOX_TEXT}</w:txbxContent>`);
    expect(boxCount(xml)).toBe(1);
  });

  for (const mode of ["editing", "suggesting"] as const)
    test(`Backspace after a standalone box in ${mode} mode refuses and changes nothing`, async () => {
      const current = await session("standalone", mode);
      const before = current.document;
      let state = stateFor(current);
      state = select(state, at(state, "Next", 0));
      expect(current.prepareJoin(state, "backward").isErr()).toBe(true);
      expect(current.document).toEqual(before);
    });

  for (const mode of ["editing", "suggesting"] as const)
    test(`a deletion over a whole box in ${mode} mode matches its projection, and undo is exact`, async () => {
      const current = await session("inline", mode);
      const before = current.document;
      let state = stateFor(current);
      const from = at(state, "Host", 2);
      const to = at(state, "Next", 2);
      state = select(state, from, to);
      state = accept(
        state,
        current.prepareReplace(state, { from, to, text: "" }).unwrap(),
      );
      expect(state.doc.eq(current.projection.doc)).toBe(true);
      // Editing removes the selected box with its anchor; a suggestion keeps
      // it, marked deleted, until it is resolved.
      expect(boxCount(await savedXml(current))).toBe(
        mode === "editing" ? 0 : 1,
      );
      state = accept(state, current.prepareUndo(state).unwrap());
      expect(current.document).toEqual(before);
    });

  for (const host of ["inline", "standalone"] as const)
    test(`every position in the text of a box ${host === "inline" ? "beside text" : "on its own"} addresses its paragraph, and one at the box's edge names no text`, async () => {
      const { projection } = await session(host);
      let inText = 0;
      let atEdge = 0;
      projection.doc.descendants((node, position) => {
        if (node.type.name !== "textBox") return true;
        for (
          let inside = position + 1;
          inside < position + node.nodeSize;
          inside += 1
        ) {
          const address = projection.addressAt(inside);
          if (projection.doc.resolve(inside).parent.isTextblock) {
            inText += 1;
            expect(address.unwrap()).toMatchObject({ blockId: "20000001" });
          } else {
            atEdge += 1;
            expect(address.isErr() && address.error.ground).toEqual({
              condition: CANONICAL_CONDITION.invalidRequest,
            });
          }
        }
        return false;
      });
      expect(inText).toBe("Inside".length + 1);
      expect(atEdge).toBe(2);
    });

  for (const mode of ["editing", "suggesting"] as const)
    test(`pasting inside a box in ${mode} mode saves into the box, and undo is exact`, async () => {
      const current = await session("inline", mode);
      const before = current.document;
      let state = stateFor(current);
      state = select(state, at(state, "Inside", 3));
      state = accept(
        state,
        prepareCanonicalPaste({
          session: current,
          state,
          slice: new Slice(Fragment.from(schema.text("pasted")), 0, 0),
          plain: true,
        }).unwrap(),
      );
      expect(state.doc.eq(current.projection.doc)).toBe(true);
      const xml = await savedXml(current);
      expect(boxCount(xml)).toBe(1);
      const box = xml.slice(
        xml.indexOf("<w:txbxContent>"),
        xml.indexOf("</w:txbxContent>"),
      );
      expect(box).toContain('w14:paraId="20000001"');
      expect(box).toMatch(/Ins<\/w:t>.*>pasted<\/w:t>.*>ide<\/w:t>/u);
      if (mode === "editing") expect(box).not.toContain("<w:ins ");
      else expect(box).toContain("<w:ins ");
      state = accept(state, current.prepareUndo(state).unwrap());
      expect(current.document).toEqual(before);
    });

  test("a comment range opened in a box's own paragraph and closed after it opens", async () => {
    const zip = await ZipArchive.read(await createDocx(createEmptyDocument()));
    zip.set(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>` +
        `<w:p w14:paraId="10000001"><w:commentRangeStart w:id="1"/>${drawing}</w:p>` +
        '<w:p w14:paraId="10000002"><w:r><w:t>Next</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p><w:sectPr/></w:body></w:document>',
    );
    zip.set(
      "word/comments.xml",
      `<?xml version="1.0" encoding="UTF-8"?><w:comments ${NS}><w:comment w:id="1" w:author="Reviewer"><w:p w14:paraId="30000001"><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>`,
    );
    const rels =
      (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "";
    zip.set(
      "word/_rels/document.xml.rels",
      rels.replace(
        "</Relationships>",
        `<Relationship Id="rIdComments" Type="${R}/comments" Target="comments.xml"/></Relationships>`,
      ),
    );
    const types = (await zip.entry("[Content_Types].xml")?.text()) ?? "";
    zip.set(
      "[Content_Types].xml",
      types.replace(
        "</Types>",
        '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>',
      ),
    );
    const parsed = await parseDocx(
      (
        await prepareCanonicalDocxInput(
          (await zip.generate({ compression: "store" })).buffer,
        )
      ).unwrap(),
      { preloadFonts: false, detectVariables: false },
    );
    expect(parsed.package.document.comments).toHaveLength(1);
    const opened = createCanonicalSession(parsed);
    expect(opened.isOk()).toBe(true);
  });
});
