/**
 * Typing over exactly the words a comment covers, through the canonical
 * session and the save: directly, the comment goes with its words; tracked,
 * it stays on the struck words and the typed words follow its range;
 * accepting that leaves the comment no words, so it goes.
 */
import { expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  createCanonicalEditorHarness,
  resolveCanonicalHarnessDocument,
  saveCanonicalHarnessDocument,
} from "../../../../test/canonicalEditorHarness";
import { parseShapeDocument } from "../__tests__/editorHarness";
import { ensureParaIds } from "../docx/ensureParaIds";
import type { Document } from "../types/document";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const COMMENTED = "Please remit funds.";
const COMMENT_TEXT = "Check the account";
const TYPED = "New words";

const commentedPackage = async (): Promise<Uint8Array> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${R}/comments" Target="comments.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${HEAD}<w:document xmlns:w="${W}"><w:body>` +
      "<w:p><w:r><w:t>Opening words</w:t></w:r></w:p>" +
      `<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>${COMMENTED}</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>` +
      "<w:p><w:r><w:t>Closing words</w:t></w:r></w:p>" +
      "</w:body></w:document>",
  );
  zip.set(
    "word/comments.xml",
    `${HEAD}<w:comments xmlns:w="${W}"><w:comment w:id="1" w:author="Reviewer" w:date="2024-01-01T00:00:00Z"><w:p><w:r><w:t>${COMMENT_TEXT}</w:t></w:r></w:p></w:comment></w:comments>`,
  );
  return (await ensureParaIds(new Uint8Array(await zip.generate()))).docx;
};

/** The saved body and comments parts. */
const savedParts = async (source: Document) => {
  const { bytes } = await saveCanonicalHarnessDocument(source);
  const zip = await ZipArchive.read(bytes.slice().buffer);
  return {
    body: (await zip.entry("word/document.xml")?.text()) ?? "",
    comments: (await zip.entry("word/comments.xml")?.text()) ?? "",
  };
};

/** Type over exactly the commented words, a key at a time. */
const typeOverComment = async (mode: "editing" | "suggesting") => {
  const source = await parseShapeDocument(await commentedPackage());
  const driver = createCanonicalEditorHarness(source, mode);
  try {
    expect((await savedParts(driver.snapshot())).comments).toContain(
      COMMENT_TEXT,
    );
    // "Opening words" is the first paragraph; the commented words open the second.
    const from = 1 + "Opening words".length + 2;
    driver.dispatch(
      driver.state.tr.setSelection(
        TextSelection.create(driver.state.doc, from, from + COMMENTED.length),
      ),
    );
    for (const key of TYPED) driver.typeText(key);
    expect(driver.refusals).toEqual([]);
    return driver.snapshot();
  } finally {
    driver.dispose();
  }
};

test("typed directly, the comment goes with the words it covered", async () => {
  const { body, comments } = await savedParts(await typeOverComment("editing"));
  expect(comments).not.toContain(COMMENT_TEXT);
  expect(body).not.toContain('w:id="1"');
  expect(body).toContain(`<w:t>${TYPED}</w:t>`);
});

test("typed while tracking, the comment stays on the struck words and the typed words follow it", async () => {
  const typed = await typeOverComment("suggesting");
  const { body, comments } = await savedParts(typed);
  expect(comments).toContain(COMMENT_TEXT);
  expect(body).toMatch(
    new RegExp(
      `<w:commentRangeStart w:id="1"/><w:del\\b[^>]*><w:r><w:delText>${COMMENTED.replace(".", "\\.")}</w:delText></w:r></w:del><w:commentRangeEnd w:id="1"/>.*<w:ins\\b[^>]*>.*${TYPED}.*</w:ins>`,
      "u",
    ),
  );

  const accepted = await savedParts(
    resolveCanonicalHarnessDocument(typed, "accept").model,
  );
  expect(accepted.comments).not.toContain(COMMENT_TEXT);
  expect(accepted.body).not.toContain('w:id="1"');
  expect(accepted.body).not.toContain("<w:del");
  expect(accepted.body).not.toContain("<w:ins");
  expect(accepted.body).toContain(`<w:t>${TYPED}</w:t>`);
});
