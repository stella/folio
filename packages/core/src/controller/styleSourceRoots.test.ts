import { panic } from "better-result";
import { expect, test } from "bun:test";

import { parseStreamingXmlWithSourceRanges } from "@stll/docx-core/xml";
import { ZipArchive } from "@stll/docx-core/zip";

import { parseDocx } from "../docx/parser";
import {
  createDocx,
  DocxPackageFidelityError,
  repackDocx,
} from "../docx/rezip";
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

const opening = `<w:styles xmlns:w="${uri}" marker="retain"`;
const roots = {
  absent: "",
  selfClosing: opening + "/>",
  expanded: opening + "></w:styles>",
  normal: opening + ">" + entry + "</w:styles>",
  // The import reader accepts text beside the root. The splice parser rejects it.
  tolerant: opening + ">" + entry + "</w:styles>trailing text",
};
for (const [state, xml] of Object.entries(roots)) {
  for (const bodyAuthority of ["model", "canonical"] as const) {
    for (const action of [
      "unchanged",
      "defaults",
      "latent",
      "add",
      "edit",
      "omit",
      "combined",
    ]) {
      test(`${state} style root with ${action} in ${bodyAuthority} mode`, async () => {
        const buffer = await withStyles(xml);
        const doc = await read(buffer);
        doc.package.styles ??= { styles: [] };
        const definitions = doc.package.styles;
        const original = definitions.styles.find(
          (item) => item.styleId === "C",
        );
        if (state === "tolerant")
          expect(parseStreamingXmlWithSourceRanges(xml).status).toBe(
            "unsupported",
          );
        if (state === "normal" || state === "tolerant")
          expect(original).toBeDefined();
        if (action === "defaults" || action === "combined")
          definitions.docDefaults = { pPr: { spaceAfter: 360 } };
        if (action === "latent" || action === "combined")
          definitions.latentStyles = { defUIPriority: 23 };
        if (action === "add" || action === "combined")
          definitions.styles.push({
            styleId: "Added",
            type: "paragraph",
            name: "New",
          });
        if (action === "edit") {
          if (original) original.name = "Edited";
          else
            definitions.styles.push({
              styleId: "C",
              type: "paragraph",
              name: "Edited",
            });
        }
        if (action === "omit") definitions.styles = [];
        const saving = repackDocx(doc, { bodyAuthority });
        if (
          action === "unchanged" ||
          (action === "omit" && (!original || bodyAuthority === "model"))
        ) {
          expect(await part(await saving)).toBe(xml);
          return;
        }
        if (state === "tolerant") {
          await expect(saving).rejects.toBeInstanceOf(DocxPackageFidelityError);
          return;
        }
        const saved = await saving;
        const updated = await part(saved);
        if (state !== "absent") expect(updated).toContain('marker="retain"');
        const result = (await read(saved)).package.styles;
        if (action === "defaults" || action === "combined")
          expect(result?.docDefaults?.pPr?.spaceAfter).toBe(360);
        if (action === "latent" || action === "combined")
          expect(result?.latentStyles?.defUIPriority).toBe(23);
        if (action === "add" || action === "combined")
          expect(
            result?.styles.find((item) => item.styleId === "Added")?.name,
          ).toBe("New");
        if (action === "edit")
          expect(
            result?.styles.find((item) => item.styleId === "C")?.name,
          ).toBe("Edited");
        if (action === "omit") expect(result?.styles).toEqual([]);
        if (action === "combined") {
          expect(updated.indexOf("<w:docDefaults")).toBeLessThan(
            updated.indexOf("<w:latentStyles"),
          );
          expect(updated.indexOf("<w:latentStyles")).toBeLessThan(
            updated.indexOf("<w:style "),
          );
        }
      });
    }
  }
}
