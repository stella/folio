/**
 * New styles and lists in packages whose part for them, or whose main
 * document part, is missing or holds nothing: the saved file has to define
 * what its paragraphs name.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import type { Document } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { parseNumbering } from "./numberingParser";
import { parseDocx } from "./parser";
import { createDocx, repackDocx } from "./rezip";

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const LIST_XML =
  `<w:numbering ${W}><w:abstractNum w:abstractNumId="4"><w:multiLevelType w:val="singleLevel"/>` +
  '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>' +
  '<w:num w:numId="7"><w:abstractNumId w:val="4"/></w:num></w:numbering>';

/** A new document's package after `change`, opened. */
const opened = async (change: (zip: ZipArchive) => void): Promise<Document> => {
  const zip = await ZipArchive.read(await createDocx(createEmptyDocument()));
  change(zip);
  return parseDocx((await zip.generate()).buffer);
};

const saved = async (document: Document): Promise<Document> =>
  parseDocx(await repackDocx(document));

describe("a list added to a document whose numbering part holds none", () => {
  for (const [name, part] of [
    ["is empty", ""],
    ["closes its own root", `<w:numbering ${W}/>`],
    ["has a root without definitions", `<w:numbering ${W}></w:numbering>`],
    ["has another root", `<w:styles ${W}></w:styles>`],
  ] as const)
    test(`is written where the part ${name}`, async () => {
      const document = await opened((zip) => {
        zip.set("word/numbering.xml", part);
      });
      document.package.numbering = parseNumbering(LIST_XML).definitions;
      const { numbering } = (await saved(document)).package;
      expect(numbering?.nums.map(({ numId }) => numId)).toEqual([7]);
      expect(
        numbering?.abstractNums.map(({ abstractNumId }) => abstractNumId),
      ).toEqual([4]);
    });
});

test("a style added to a package without a main document part is written", async () => {
  const document = await opened((zip) => {
    zip.delete("word/document.xml");
    zip.delete("word/styles.xml");
  });
  document.package.styles = {
    styles: [{ type: "paragraph", styleId: "Clause", name: "Clause" }],
  };
  const { styles } = (await saved(document)).package;
  expect(styles?.styles.map(({ styleId }) => styleId)).toContain("Clause");
});
