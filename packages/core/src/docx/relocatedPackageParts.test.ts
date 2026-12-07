/**
 * The main document names its styles, settings and notes through its
 * relationships (ECMA-376 Part 1, §11.3.10–11.3.12), and nothing binds those
 * parts to their conventional names. A package that names them elsewhere opens
 * with them, saves an edit with them at the names every reader finds, and
 * compares as the same package would at the conventional names.
 */

import { describe, expect, test } from "bun:test";

import { readDocxZip } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { compareDocx } from "../compare/compare";
import { packageWithMainAt } from "./__tests__/mainDocumentAtAnotherPath";
import { moveToStandardPartPaths } from "./mainDocumentPart";
import { parseDocx } from "./parser";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const STYLE_ID = "Relocated";
const RELOCATED_STYLE = `<w:style w:type="paragraph" w:styleId="${STYLE_ID}"><w:name w:val="Relocated Style"/><w:rPr><w:b/></w:rPr></w:style>`;
const FOOTNOTES = `<?xml version="1.0" encoding="UTF-8"?><w:footnotes xmlns:w="${W}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:t>Relocated note</w:t></w:r></w:p></w:footnote></w:footnotes>`;
const FOOTNOTES_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";

const MOVES = [
  ["word/styles.xml", "word/custom/styles-alt.xml", "custom/styles-alt.xml"],
  [
    "word/settings.xml",
    "word/custom/settings-alt.xml",
    "/word/custom/settings-alt.xml",
  ],
] as const;

type PackageLayout = "relocated" | "conventional";

/**
 * A package holding one styled paragraph with a footnote, its main document,
 * styles, settings and footnotes at the conventional names or elsewhere.
 */
const packageWith = async (layout: PackageLayout): Promise<ArrayBuffer> => {
  const mainPath =
    layout === "relocated" ? "word/main.xml" : "word/document.xml";
  const zip = await readDocxZip(await packageWithMainAt(mainPath));
  const relationshipsPath = mainPath.replace(/([^/]+)$/u, "_rels/$1.rels");
  const main = (await zip.entry(mainPath)?.text()) ?? "";
  const styles = (await zip.entry("word/styles.xml")?.text()) ?? "";
  let relationships = (await zip.entry(relationshipsPath)?.text()) ?? "";
  let contentTypes = (await zip.entry("[Content_Types].xml")?.text()) ?? "";

  zip.set(
    mainPath,
    main.replace(
      '<w:p w14:paraId="10000001"><w:r><w:t>Authored text</w:t></w:r>',
      `<w:p w14:paraId="10000001"><w:pPr><w:pStyle w:val="${STYLE_ID}"/></w:pPr><w:r><w:t>Authored text</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r>`,
    ),
  );
  zip.set(
    "word/styles.xml",
    styles.replace("</w:styles>", `${RELOCATED_STYLE}</w:styles>`),
  );
  const footnotesPath =
    layout === "relocated" ? "word/notes/foot.xml" : "word/footnotes.xml";
  zip.set(footnotesPath, FOOTNOTES);
  relationships = relationships.replace(
    "</Relationships>",
    `<Relationship Id="rIdNotes" Type="${R}/footnotes" Target="${footnotesPath.slice("word/".length)}"/></Relationships>`,
  );
  contentTypes = contentTypes.replace(
    "</Types>",
    `<Override PartName="/${footnotesPath}" ContentType="${FOOTNOTES_TYPE}"/></Types>`,
  );

  if (layout === "relocated") {
    for (const [from, to, target] of MOVES) {
      // oxlint-disable-next-line no-await-in-loop -- one part at a time
      const bytes = await zip.entry(from)?.bytes();
      if (bytes === undefined)
        throw new Error(`The base package lacks ${from}`);
      zip.delete(from);
      zip.set(to, bytes);
      relationships = relationships.replace(
        `Target="${from.slice("word/".length)}"`,
        `Target="${target}"`,
      );
      contentTypes = contentTypes.replace(
        `PartName="/${from}"`,
        `PartName="/${to}"`,
      );
    }
  }
  zip.set(relationshipsPath, relationships);
  zip.set("[Content_Types].xml", contentTypes);
  return (await zip.generate()).slice().buffer;
};

const styleIds = (bytes: ArrayBuffer): Promise<string[]> =>
  parseDocx(bytes).then(
    (document) =>
      document.package.styles?.styles.map(({ styleId }) => styleId) ?? [],
  );

/** The parts at their conventional names, and none left where they were. */
const expectConventionalParts = async (bytes: ArrayBuffer): Promise<void> => {
  const saved = await readDocxZip(bytes);
  for (const path of [
    "word/document.xml",
    "word/styles.xml",
    "word/settings.xml",
    "word/footnotes.xml",
  ]) {
    expect(saved.has(path)).toBe(true);
  }
  for (const path of [
    "word/main.xml",
    "word/custom/styles-alt.xml",
    "word/custom/settings-alt.xml",
    "word/notes/foot.xml",
  ]) {
    expect(saved.has(path)).toBe(false);
  }
  const relationships =
    (await saved.entry("word/_rels/document.xml.rels")?.text()) ?? "";
  expect(relationships).toContain('Target="styles.xml"');
  expect(relationships).toContain('Target="settings.xml"');
  expect(relationships).toContain('Target="footnotes.xml"');
  const contentTypes = (await saved.entry("[Content_Types].xml")?.text()) ?? "";
  for (const path of [
    "word/styles.xml",
    "word/settings.xml",
    "word/footnotes.xml",
  ]) {
    expect(contentTypes.split(`PartName="/${path}"`)).toHaveLength(2);
  }
};

describe("parts the main document names away from their conventional names", () => {
  test("open with their styles and notes", async () => {
    const bytes = await packageWith("relocated");
    expect(await styleIds(bytes)).toContain(STYLE_ID);
    const document = await parseDocx(bytes);
    expect(document.package.footnotes?.map(({ id }) => id) ?? []).toContain(1);
  });

  test("save an edit with every part at its conventional name", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await packageWith("relocated"),
    );
    const result = reviewer.applyDocumentOperations(
      {
        version: 1,
        mode: "direct",
        operations: [
          {
            id: "edit",
            type: "insertAfterBlock",
            blockId: "10000001",
            text: "Added",
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(result.applied).toHaveLength(1);
    const saved = await reviewer.toBuffer();
    await expectConventionalParts(saved);
    expect(await styleIds(saved)).toContain(STYLE_ID);
    const reopened = await FolioDocxReviewer.fromBuffer(saved);
    expect(reopened.getContent().map(({ text }) => text)).toEqual([
      "Authored text[^1]",
      "Added",
    ]);
  });

  test("compare as the same package at the conventional names", async () => {
    const compared = await compareDocx(
      await packageWith("relocated"),
      await packageWith("conventional"),
      { author: "Reviewer", timestamp: "2026-01-01T00:00:00.000Z" },
    );
    expect(compared.isOk()).toBe(true);
    if (!compared.isOk()) return;
    expect(compared.value.changes).toEqual([]);
    expect(await styleIds(compared.value.buffer)).toContain(STYLE_ID);
  });
});

const OFFICE_EXTENSIONS = "http://schemas.microsoft.com/office/";
const STRICT_R = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const PACKAGE_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";

/** Relationship types a main document names its parts by, and their names. */
const RELATED_PARTS = [
  [`${R}/numbering`, "word/numbering.xml"],
  [`${STRICT_R}/numbering`, "word/numbering.xml"],
  [`${R}/endnotes`, "word/endnotes.xml"],
  [`${R}/comments`, "word/comments.xml"],
  [
    `${OFFICE_EXTENSIONS}2011/relationships/commentsExtended`,
    "word/commentsExtended.xml",
  ],
  [`${OFFICE_EXTENSIONS}2011/relationships/people`, "word/people.xml"],
  [`${R}/fontTable`, "word/fontTable.xml"],
  [`${R}/theme`, "word/theme/theme1.xml"],
] as const;

describe("moveToStandardPartPaths", () => {
  test.each(RELATED_PARTS)(
    "moves the part a main document names as %s to %s",
    async (type, path) => {
      const zip = await readDocxZip(await packageWith("conventional"));
      const relationships =
        (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "";
      zip.set("word/alt/part.xml", "<x/>");
      zip.set(
        "word/alt/_rels/part.xml.rels",
        `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rId1" Type="${R}/image" Target="../media/image1.png"/></Relationships>`,
      );
      zip.set(
        "word/_rels/document.xml.rels",
        relationships.replace(
          "</Relationships>",
          `<Relationship Id="rIdMoved" Type="${type}" Target="alt/part.xml"/></Relationships>`,
        ),
      );

      expect(await moveToStandardPartPaths(zip)).toBe(true);

      expect(zip.has("word/alt/part.xml")).toBe(false);
      expect(await zip.entry(path)?.text()).toBe("<x/>");
      expect(await zip.entry("word/_rels/document.xml.rels")?.text()).toContain(
        `Target="${path.slice("word/".length)}"`,
      );
      // Its own relationships still name the part they named.
      const own = path.replace(/([^/]+)$/u, "_rels/$1.rels");
      expect(await zip.entry(own)?.text()).toContain(
        'Target="/word/media/image1.png"',
      );
    },
  );

  test("leaves a part whose conventional name another relationship names", async () => {
    const zip = await readDocxZip(await packageWith("conventional"));
    const relationships =
      (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "";
    zip.set("word/alt/styles.xml", "<x/>");
    zip.set(
      "word/_rels/document.xml.rels",
      relationships
        .replace(
          `Type="${R}/styles" Target="styles.xml"`,
          `Type="${R}/styles" Target="alt/styles.xml"`,
        )
        .replace(
          "</Relationships>",
          `<Relationship Id="rIdOther" Type="${R}/customXml" Target="styles.xml"/></Relationships>`,
        ),
    );

    expect(await moveToStandardPartPaths(zip)).toBe(false);
    expect(zip.has("word/alt/styles.xml")).toBe(true);
    expect(zip.has("word/styles.xml")).toBe(true);
  });
});
