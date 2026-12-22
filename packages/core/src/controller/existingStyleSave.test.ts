import { panic } from "better-result";
import { expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import {
  DOCUMENT_OP_SCHEMA_VERSION,
  packageResourcesOpOf,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createCanonicalSession } from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { prepareCanonicalDocumentInput } from "../docx/canonicalSessionInput";
import { getDocumentSourceStyles } from "../docx/headerFooterVerbatim";
import { parseDocx } from "../docx/parser";
import { createDocx, repackDocx } from "../docx/rezip";
import { attemptSelectiveSave } from "../docx/selectiveSave";
import { schema } from "../prosemirror/schema";
import type { Document } from "../types/document";
import { readModel } from "../types/documentModel";
import { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";
import { createEmptyDocument } from "../utils/createDocument";

const source = async (ids: "present" | "absent" = "present") => {
  const zip = await ZipArchive.read(await createDocx(createEmptyDocument()));
  const xml =
    (await zip.entry("word/styles.xml")?.text()) ?? panic("Missing styles");
  zip.set(
    "word/styles.xml",
    xml.replace("</w:styles>", "<!--preserve-->\n</w:styles>"),
  );
  if (ids === "absent") {
    const body =
      (await zip.entry("word/document.xml")?.text()) ??
      panic("Missing document");
    zip.set("word/document.xml", body.replace(/ w14:paraId="[^"]+"/gu, ""));
  }
  return (await zip.generate({ compression: "store" })).buffer;
};
const read = (bytes: ArrayBuffer) => parseDocx(bytes, { preloadFonts: false });
const title = (doc: Document) =>
  doc.package.styles?.styles.find(({ styleId }) => styleId === "Title") ??
  panic("Missing Title style");
const renamed = "Report title";
const styleBytes = async (bytes: ArrayBuffer) =>
  (await ZipArchive.read(bytes)).entry("word/styles.xml")?.bytes() ??
  panic("Missing styles");
const rename = (before: Document) => {
  const after = structuredClone(before);
  title(after).name = renamed;
  return packageResourcesOpOf({ before, after });
};

for (const save of [createDocx, repackDocx]) {
  for (const bodyAuthority of [undefined, "model", "canonical"] as const) {
    for (const copy of ["parsed", "cloned"] as const) {
      test(`${save.name} saves an existing style rename (${bodyAuthority ?? "default"}, ${copy})`, async () => {
        const parsed = await read(await source());
        const doc = copy === "parsed" ? parsed : structuredClone(parsed);
        expect(getDocumentSourceStyles(doc).type).toBe(
          copy === "parsed" ? "captured" : "missing",
        );
        title(doc).name = renamed;
        const diagnostics: unknown[] = [];
        const bytes = await save(doc, {
          bodyAuthority,
          onDiagnostic: (diagnostic) => diagnostics.push(diagnostic),
        });
        expect({ diagnostics, name: title(await read(bytes)).name }).toEqual({
          diagnostics: [],
          name: renamed,
        });
      });
    }
  }
}

test("reviewer saves a journal style rename", async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
    author: "Editor",
  });
  reviewer.applyRoomJournal([
    {
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      actor: "editor",
      opId: "rename",
      baseRev: 0,
      revision: 1,
      ops: [rename(reviewer.toDocument())],
    },
  ]);
  expect(title(reviewer.toDocument()).name).toBe(renamed);
  const saved = await reviewer.save();
  if (saved.type === "repackRefused") return panic("Save refused");
  expect(title(await read(saved.buffer)).name).toBe(renamed);
});

for (const mode of Object.values(FOLIO_DOCX_SERIALIZATION_MODE)) {
  for (const path of ["operation", "loaded", "missing-id", "clone"] as const) {
    test(`editor saves a rename (${mode}, ${path})`, async () => {
      const parsed = await read(
        await source(path === "missing-id" ? "absent" : "present"),
      );
      const doc = path === "clone" ? structuredClone(parsed) : parsed;
      if (path !== "operation") title(doc).name = renamed;
      if (path === "missing-id") {
        const paragraph = doc.package.document.content.at(0);
        if (paragraph?.type !== "paragraph")
          return panic("Missing fixture paragraph");
        expect(paragraph.paraId).toBeUndefined();
      }
      const prepared = (await prepareCanonicalDocumentInput(doc)).unwrap();
      const session = createCanonicalSession(prepared).unwrap();
      if (path === "operation") {
        const state = EditorState.create({
          schema,
          doc: session.projection.doc,
        });
        const commit = session
          .prepareOperations(state, [rename(readModel(session.document))])
          .unwrap();
        state.apply(commit.transaction);
        commit.publish().unwrap();
      }
      const saved = await serializeCanonicalSave({
        snapshot: session.captureSaveSnapshot(),
        options: { mode },
      });
      expect({
        loaded: title(readModel(session.document)).name,
        saved: title(await read(saved.buffer)).name,
        diagnostics: saved.diagnostics.filter(
          ({ part }) => part === "word/styles.xml",
        ),
      }).toEqual({ loaded: renamed, saved: renamed, diagnostics: [] });
    });
  }
}

test("reviewer model saved with createDocx retains an existing style rename", async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
    author: "Editor",
  });
  const doc = reviewer.toDocument();
  title(doc).name = renamed;
  const diagnostics: unknown[] = [];
  const saved = await createDocx(doc, {
    onDiagnostic: (diagnostic) => diagnostics.push(diagnostic),
  });
  expect(title(await read(await reviewer.toBuffer())).name).toBe("Title");
  expect({ name: title(await read(saved)).name, diagnostics }).toEqual({
    name: renamed,
    diagnostics: [],
  });
});

test("unchanged styles keep their source bytes across save paths", async () => {
  const bytes = await source();
  const original = await styleBytes(bytes);
  const doc = await read(bytes);
  for (const model of [doc, structuredClone(doc)]) {
    for (const save of [createDocx, repackDocx]) {
      for (const bodyAuthority of [undefined, "model", "canonical"] as const) {
        expect(await styleBytes(await save(model, { bodyAuthority }))).toEqual(
          original,
        );
      }
    }
    const session = createCanonicalSession(model).unwrap();
    for (const mode of Object.values(FOLIO_DOCX_SERIALIZATION_MODE)) {
      const saved = await serializeCanonicalSave({
        snapshot: session.captureSaveSnapshot(),
        options: { mode },
      });
      expect(saved.path).toBe(mode === "full" ? "full-repack" : "selective");
      expect(await styleBytes(saved.buffer)).toEqual(original);
    }
  }
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
    author: "Editor",
  });
  expect(await styleBytes(await reviewer.toBuffer())).toEqual(original);
});

for (const writer of ["repack", "selective"] as const) {
  for (const bodyAuthority of ["model", "canonical"] as const) {
    for (const action of ["unchanged", "undo", "edit addition"] as const) {
      test(`${writer} compares against the latest styles part (${bodyAuthority}, ${action})`, async () => {
        const doc = await read(await source());
        const styles = doc.package.styles ?? panic("No style table");
        title(doc).name = renamed;
        styles.styles.push({
          styleId: "Added",
          type: "paragraph",
          name: "First",
        });
        const latest = await ZipArchive.read(await createDocx(doc));
        const part = "word/styles.xml";
        const xml =
          (await latest.entry(part)?.text()) ?? panic("No styles part");
        // Make a rewrite of the same value observable.
        latest.set(
          part,
          xml.replace(
            '<w:name w:val="Report title"/>',
            '<w:name   w:val="Report title"/>',
          ),
        );
        const buffer = (await latest.generate({ compression: "store" })).buffer;
        if (action === "undo") title(doc).name = "Title";
        if (action === "edit addition") {
          const added =
            styles.styles.find((style) => style.styleId === "Added") ??
            panic("Missing addition");
          added.name = "Second";
        }
        const saved =
          writer === "repack"
            ? await repackDocx(
                { ...doc, originalBuffer: buffer },
                { bodyAuthority },
              )
            : ((await attemptSelectiveSave(doc, buffer, {
                changedParaIds: new Set<string>(),
                structuralChange: false,
                hasUntrackedChanges: false,
                bodyAuthority,
              })) ?? panic("Selective save declined"));
        const reopened = await read(saved);
        expect(title(reopened).name).toBe(title(doc).name);
        expect(
          reopened.package.styles?.styles
            .filter((style) => style.styleId === "Added")
            .map((style) => style.name),
        ).toEqual([action === "edit addition" ? "Second" : "First"]);
        if (action === "unchanged")
          expect(await styleBytes(saved)).toEqual(await styleBytes(buffer));
      });
    }
  }
}

for (const prolog of ["<!-- from <template> -->", "<?from <template>?>"]) {
  test(`a tag inside ${prolog} does not replace the styles root`, async () => {
    const bytes = await source();
    const zip = await ZipArchive.read(bytes);
    const xml = new TextDecoder().decode(await styleBytes(bytes));
    zip.set("word/styles.xml", xml.replace("<w:styles", prolog + "<w:styles"));
    const input = (await zip.generate({ compression: "store" })).buffer;
    const doc = await read(input);
    expect(await styleBytes(await repackDocx(doc))).toEqual(
      await styleBytes(input),
    );
    const styles = doc.package.styles ?? panic("Missing styles");
    styles.styles.push({ ...title(doc), styleId: "Added" });
    const output = new TextDecoder().decode(
      await styleBytes(await repackDocx(doc)),
    );
    expect(output).toContain(prolog);
    expect(output).toContain('w:styleId="Added"');
  });
}

test("an unedited styles part without a main namespace survives repack", async () => {
  const zip = await ZipArchive.read(await source());
  zip.set(
    "word/styles.xml",
    '<styles><style type="paragraph" styleId="C"/></styles>',
  );
  const input = (await zip.generate({ compression: "store" })).buffer;
  expect(await styleBytes(await repackDocx(await read(input)))).toEqual(
    await styleBytes(input),
  );
});
