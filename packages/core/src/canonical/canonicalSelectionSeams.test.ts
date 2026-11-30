/**
 * Inside an inline content control's end and just after it are two editor
 * positions for one text position. A selection that ends (or starts) at
 * either one comes back at that same one after undo and redo, so history
 * restores the selection exactly.
 */
import { expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "./canonicalSession";

const PARAGRAPH =
  '<w:p><w:r><w:t xml:space="preserve">Lead </w:t></w:r>' +
  '<w:sdt><w:sdtPr><w:tag w:val="control"/></w:sdtPr><w:sdtContent>' +
  "<w:r><w:t>inside</w:t></w:r></w:sdtContent></w:sdt>" +
  '<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>';

const controlPackage = async () => {
  const zip = await ZipArchive.read(await createDocx(fromMarkdown("Body")));
  const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
  const start = xml.search(/<w:p[ >]/u);
  const end = xml.indexOf("</w:p>", start) + "</w:p>".length;
  expect(start).toBeGreaterThan(0);
  zip.set(
    "word/document.xml",
    `${xml.slice(0, start)}${PARAGRAPH}${xml.slice(end)}`,
  );
  return (await prepareCanonicalDocxInput(await zip.generate()))
    .unwrap()
    .slice().buffer;
};

/** Where the inline control in the first paragraph starts and ends. */
const controlEdges = (state: EditorState) => {
  let edges: { before: number; after: number } | undefined;
  state.doc.descendants((node, pos) => {
    if (edges !== undefined) return false;
    if (node.isInline && !node.isText && node.content.size > 0) {
      edges = { before: pos, after: pos + node.nodeSize };
      return false;
    }
    return true;
  });
  if (edges === undefined)
    throw new Error("The package has no inline control.");
  return edges;
};

for (const edge of ["inside the end", "after"] as const)
  for (const direction of ["forward", "backward"] as const)
    test(`a selection ${direction} to ${edge} of an inline control survives undo and redo`, async () => {
      const session = createCanonicalSession(
        await parseDocx(await controlPackage()),
      ).unwrap();
      let state = EditorState.create({ doc: session.projection.doc });
      const { after } = controlEdges(state);
      const end = edge === "after" ? after : after - 1;
      const [anchor, head] = direction === "forward" ? [1, end] : [end, 1];
      state = state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, anchor, head)),
      );
      const before = state.selection.toJSON();
      state = publishCanonicalProjection({
        state,
        session,
        commit: session
          .prepareReplace(state, { from: 1, to: end, text: "a" })
          .unwrap(),
      }).unwrap().state;
      const edited = state.selection.toJSON();
      state = publishCanonicalProjection({
        state,
        session,
        commit: session.prepareUndo(state).unwrap(),
      }).unwrap().state;
      expect(state.selection.toJSON()).toEqual(before);
      state = publishCanonicalProjection({
        state,
        session,
        commit: session.prepareRedo(state).unwrap(),
      }).unwrap().state;
      expect(state.selection.toJSON()).toEqual(edited);
    });
