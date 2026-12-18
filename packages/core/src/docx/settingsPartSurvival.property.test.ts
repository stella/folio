/**
 * A save keeps `word/settings.xml` and its relationships as the source wrote
 * them when no edit changes a setting: an attached template, a mail-merge
 * source and any other reference the settings part resolves through its
 * relationships, whichever save path runs and whether review history is kept.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { parseDocx } from "./parser";
import { repackDocx, repackDocxFromRaw } from "./rezip";
import { attemptSelectiveSave } from "./selectiveSave";
import { unzipDocx } from "./unzip";

setDefaultTimeout(propertyTestTimeout(60_000));

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NAMESPACES = {
  transitional: {
    w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    r: R,
  },
  strict: {
    w: "http://purl.oclc.org/ooxml/wordprocessingml/main",
    r: "http://purl.oclc.org/ooxml/officeDocument/relationships",
  },
} as const;
const SETTINGS = "word/settings.xml";
const SETTINGS_RELS = "word/_rels/settings.xml.rels";
const PARAGRAPH_ID = "10000001";

/** Settings children that name an external relationship of the settings part, as Word writes them. */
const REFERENCES = [
  {
    xml: (id: string) => `<w:attachedTemplate r:id="${id}"/>`,
    type: "attachedTemplate",
  },
  {
    xml: (id: string) =>
      `<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:dataSource r:id="${id}"/></w:mailMerge>`,
    type: "mailMergeSource",
  },
] as const;

const TARGETS = [
  "file:///C:/Templates/Normal.dotm",
  "https://example.com/template.dotx",
  "../templates/letter.dotx",
  "recipients.csv",
] as const;

const SAVES = [
  "repack",
  "raw-repack",
  "selective",
  "reviewer-direct",
  "reviewer-tracked",
] as const;

const sourceArbitrary = fc.record({
  profile: fc.constantFrom("transitional" as const, "strict" as const),
  references: fc.uniqueArray(
    fc.record({
      kind: fc.integer({ min: 0, max: REFERENCES.length - 1 }),
      target: fc.constantFrom(...TARGETS),
    }),
    { minLength: 1, maxLength: 2, selector: ({ kind }) => kind },
  ),
  defaultTabStop: fc.option(fc.integer({ min: 1, max: 2000 }), {
    nil: undefined,
  }),
  save: fc.constantFrom(...SAVES),
  reviewHistory: fc.constantFrom("keep" as const, "omit" as const),
});

type Source = typeof sourceArbitrary extends fc.Arbitrary<infer T> ? T : never;

const packageOf = async ({
  profile,
  references,
  defaultTabStop,
}: Source): Promise<{
  buffer: ArrayBuffer;
  settings: string;
  rels: string;
}> => {
  const { w, r } = NAMESPACES[profile];
  const settings =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w:settings xmlns:w="${w}" xmlns:r="${r}">` +
    (defaultTabStop === undefined
      ? ""
      : `<w:defaultTabStop w:val="${defaultTabStop}"/>`) +
    references
      .map(({ kind }, index) => REFERENCES[kind]?.xml(`rId${index + 1}`) ?? "")
      .join("") +
    "</w:settings>";
  const rels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    references
      .map(
        ({ kind, target }, index) =>
          `<Relationship Id="rId${index + 1}" Type="${r}/${REFERENCES[kind]?.type ?? ""}" Target="${target}" TargetMode="External"/>`,
      )
      .join("") +
    "</Relationships>";
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/></Relationships>`,
  );
  zip.set(SETTINGS, settings);
  zip.set(SETTINGS_RELS, rels);
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="${NAMESPACES.transitional.w}" xmlns:r="${R}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="${PARAGRAPH_ID}"><w:r><w:t>Hello world</w:t></w:r></w:p></w:body></w:document>`,
  );
  return { buffer: (await zip.generate()).buffer, settings, rels };
};

const saved = async (
  buffer: ArrayBuffer,
  { save, reviewHistory }: Pick<Source, "save" | "reviewHistory">,
): Promise<ArrayBuffer> => {
  switch (save) {
    case "repack":
      return repackDocx(await parseDocx(buffer, { preloadFonts: false }), {
        updateModifiedDate: false,
      });
    case "raw-repack":
      return repackDocxFromRaw(
        await parseDocx(buffer, { preloadFonts: false }),
        await unzipDocx(buffer),
        { updateModifiedDate: false },
      );
    case "selective": {
      const out = await attemptSelectiveSave(
        await parseDocx(buffer, { preloadFonts: false }),
        buffer,
        {
          changedParaIds: new Set(),
          structuralChange: false,
          hasUntrackedChanges: false,
        },
      );
      if (out === null) throw new Error("The selective save declined.");
      return out;
    }
    case "reviewer-direct":
    case "reviewer-tracked": {
      const reviewer = await FolioDocxReviewer.fromBuffer(buffer, {
        author: "Reviewer",
      });
      const result = reviewer.applyOperations(
        [
          {
            id: "edit",
            type: "replaceInBlock",
            blockId: PARAGRAPH_ID,
            find: "world",
            replace: "there",
          },
        ],
        {
          undefinedReferences: "refuse",
          mode: save === "reviewer-direct" ? "direct" : "tracked-changes",
        },
      );
      expect(result.skipped).toEqual([]);
      const out = await reviewer.save({ repack: "allow", reviewHistory });
      if (out.type === "repackRefused") throw new Error(out.reason);
      return out.buffer;
    }
    default:
      save satisfies never;
      throw new Error("Unknown save path.");
  }
};

describe("settings part survival", () => {
  test("a save keeps the settings part and its relationships as written", async () => {
    await assertProperty(
      fc.asyncProperty(sourceArbitrary, async (source) => {
        const { buffer, settings, rels } = await packageOf(source);
        const zip = await ZipArchive.read(await saved(buffer, source));

        expect(await zip.entry(SETTINGS)?.text()).toBe(settings);
        expect(await zip.entry(SETTINGS_RELS)?.text()).toBe(rels);
      }),
      {
        id: "a save keeps the settings part and its relationships as written",
        numRuns: 60,
      },
    );
  });
});
