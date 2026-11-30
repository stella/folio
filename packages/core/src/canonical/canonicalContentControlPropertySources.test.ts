/**
 * A paragraph inside a block content control (or a custom XML wrapper) keeps
 * its source identity through an edit and its undo, as a body paragraph does:
 * the undo restores the projection exactly and the edit keeps reading the
 * paragraph's properties from where the source read them.
 */
import { expect, test } from "bun:test";
import type { Node as ProseNode } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR } from "../docx/paragraphPropertySource";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "./canonicalSession";

const WRAPPERS = {
  blockSdt: [
    '<w:sdt><w:sdtPr><w:tag w:val="wrapped"/></w:sdtPr><w:sdtContent>',
    "</w:sdtContent></w:sdt>",
  ],
  blockCustomXml: [
    '<w:customXml w:uri="urn:example" w:element="wrapped">',
    "</w:customXml>",
  ],
} as const;

/** A package whose first body paragraph is wrapped by `open` … `close`. */
const wrappedPackage = async (open: string, close: string) => {
  const zip = await ZipArchive.read(
    await createDocx(fromMarkdown("Inside the wrapper\n\nAfter the wrapper")),
  );
  const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
  const start =
    xml.indexOf("<w:p>") >= 0 ? xml.indexOf("<w:p>") : xml.indexOf("<w:p ");
  const end = xml.indexOf("</w:p>", start) + "</w:p>".length;
  expect(start).toBeGreaterThan(0);
  zip.set(
    "word/document.xml",
    `${xml.slice(0, start)}${open}${xml.slice(start, end)}${close}${xml.slice(end)}`,
  );
  return (await prepareCanonicalDocxInput(await zip.generate()))
    .unwrap()
    .slice().buffer;
};

const firstTextBlock = (doc: ProseNode) => {
  let found: { node: ProseNode; pos: number } | undefined;
  doc.descendants((node, pos) => {
    if (found !== undefined) return false;
    if (!node.isTextblock) return true;
    found = { node, pos };
    return false;
  });
  if (found === undefined) throw new Error("The package has no text block.");
  return found;
};

for (const [wrapper, [open, close]] of Object.entries(WRAPPERS))
  test(`a paragraph inside ${wrapper} keeps its source through an edit and its undo`, async () => {
    const session = createCanonicalSession(
      await parseDocx(await wrappedPackage(open, close)),
    ).unwrap();
    let state = EditorState.create({ doc: session.projection.doc });
    const first = firstTextBlock(state.doc);
    expect(state.doc.resolve(first.pos + 1).node(1).type.name).not.toBe(
      "paragraph",
    );
    const token = first.node.attrs[PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR];
    expect(typeof token).toBe("string");
    const from = first.pos + 1;
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, from, from)),
    );
    const before = state.doc.toJSON();
    state = publishCanonicalProjection({
      state,
      session,
      commit: session
        .prepareReplace(state, { from, to: from, text: "a" })
        .unwrap(),
    }).unwrap().state;
    expect(
      firstTextBlock(state.doc).node.attrs[PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR],
    ).toBe(token);
    state = publishCanonicalProjection({
      state,
      session,
      commit: session.prepareUndo(state).unwrap(),
    }).unwrap().state;
    expect(state.doc.toJSON()).toEqual(before);
  });
