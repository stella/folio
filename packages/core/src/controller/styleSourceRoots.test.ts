import { panic } from "better-result";
import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { parseDocx } from "../docx/parser";
import { createDocx, repackDocx } from "../docx/rezip";
import { createEmptyDocument } from "../utils/createDocument";

const path = "word/styles.xml";
const read = (buffer: ArrayBuffer) =>
  parseDocx(buffer, { preloadFonts: false });
const withStyles = async (xml: string) => {
  const zip = await ZipArchive.read(await createDocx(createEmptyDocument()));
  zip.set(path, xml);
  return (await zip.generate({ compression: "store" })).buffer;
};
const part = async (buffer: ArrayBuffer) =>
  (await (await ZipArchive.read(buffer)).entry(path)?.text()) ??
  panic("No style table");
const uri = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const entry =
  '<w:style w:type="paragraph" w:styleId="C"><w:name w:val="Original"/></w:style>';
for (const [kind, xml] of Object.entries({
  empty: "",
  unqualified:
    '<styles><style type="paragraph" styleId="C"><name val="Original"/></style></styles>',
  closed: `<w:styles xmlns:w="${uri}"/>`,
  garbage: "unreadable",
})) {
  for (const action of ["unchanged", "add", "edit"]) {
    test(`${kind} styles part on ${action}`, async () => {
      const buffer = await withStyles(xml);
      // A damaged or empty later buffer can have lost the definition being edited.
      const doc = await read(
        action === "edit"
          ? await withStyles(`<w:styles xmlns:w="${uri}">${entry}</w:styles>`)
          : buffer,
      );
      if (action === "unchanged") {
        expect(await part(await repackDocx(doc))).toBe(xml);
        return;
      }
      if (action === "edit") {
        const style =
          doc.package.styles?.styles.find((item) => item.styleId === "C") ??
          panic("Missing original");
        style.name = "Edited";
      } else {
        doc.package.styles ??= { styles: [] };
        doc.package.styles.styles.push({
          type: "paragraph",
          styleId: "Added",
          name: "New",
        });
      }
      const saved = await repackDocx({ ...doc, originalBuffer: buffer });
      if (action === "edit")
        expect(await part(saved)).not.toContain("Original");
      const expected = action === "edit" ? "C" : "Added";
      expect(
        (await read(saved)).package.styles?.styles.find(
          (item) => item.styleId === expected,
        )?.name,
      ).toBe(action === "edit" ? "Edited" : "New");
    });
  }
}
for (const place of ["style", "child"]) {
  test(`an undeclared prefix on the ${place} survives a style edit`, async () => {
    const marker = 'missing:hint="kept"';
    const style = entry.replace(
      place === "style" ? "<w:style " : "<w:name ",
      (tag) => tag + marker + " ",
    );
    const doc = await read(
      await withStyles(`<w:styles xmlns:w="${uri}">${style}</w:styles>`),
    );
    const child =
      doc.package.styles?.styles.find((item) => item.styleId === "C") ??
      panic("Missing style");
    child.rPr = { bold: true };
    const saved = await repackDocx(doc);
    expect(await part(saved)).toContain(marker);
    expect(
      (await read(saved)).package.styles?.styles.find(
        (item) => item.styleId === "C",
      )?.rPr?.bold,
    ).toBe(true);
  });
}

test("edited style attributes keep distinct namespace claims under local bindings", async () => {
  const source = entry.replace(
    "</w:style>",
    '<w:pPr><w:spacing xmlns:x2="urn:local" w:after="120"/></w:pPr></w:style>',
  );
  const doc = await read(
    await withStyles(
      `<w:styles xmlns:w="${uri}" xmlns:x="urn:root">${source}</w:styles>`,
    ),
  );
  const child =
    doc.package.styles?.styles.find((item) => item.styleId === "C") ??
    panic("Missing style");
  child.pPr = {
    spaceAfter: 360,
    spacingPreservedAttributes: ["x", "y"].map((preferredPrefix) => ({
      name: "flag",
      namespace: "urn:" + preferredPrefix,
      value: "1",
      foreignNamespace: { preferredPrefix, compatibility: "required" },
    })),
  };
  const saved = await repackDocx(doc);
  const reopened = (await read(saved)).package.styles?.styles.find(
    (item) => item.styleId === "C",
  );
  expect(
    reopened?.pPr?.spacingPreservedAttributes
      ?.map((item) => item.namespace)
      .sort(),
  ).toEqual(["urn:x", "urn:y"]);
});
