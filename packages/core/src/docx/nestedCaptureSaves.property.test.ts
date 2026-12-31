/**
 * A document that opens can be saved and opened again.
 *
 * Each case is held to exactly the limit its own source needs, so one
 * character a save adds inside a nested group and the source was not charged
 * for refuses the saved file. Both writers run, three rounds each.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { XmlResourceLimitError } from "@stll/docx-core/xml/limits";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { openCanonicalDocxSession } from "../canonical/canonicalRoomBase";
import { serializeCanonicalSave } from "./canonicalSave";
import { prepareCanonicalDocxInput } from "./canonicalSessionInput";
import { DocxParseError, parseDocxWithPreviewBudget } from "./parser";
import { createDocx, createEmptyDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const ROUNDS = [1, 2, 3];

/** A paragraph's attributes: both ids, either one, none, or unusable ones. */
const attributes = fc.constantFrom(
  "",
  ' ID:paraId="1A2B3C4D" ID:textId="77777777"',
  ' ID:paraId="1A2B3C4E"',
  ' ID:textId="77777777"',
  ' ID:paraId="00000000"',
  ' ID:paraId="abc"',
);
const declaration = fc.constantFrom(
  "",
  ' xmlns:x="urn:example:x"',
  ` xmlns:own="${W14}"`,
);
const content = fc.constantFrom(
  "",
  "<w:r><w:t>Text</w:t></w:r>",
  '<w:r><w:t xml:space="preserve"> a &amp; b </w:t><w:tab/><w:br></w:br></w:r>',
  "<w:r><w:t> unmarked spaces &quot;quoted&quot; </w:t></w:r>",
  '<w:ins w:id="1" w:author="A"><w:r><w:t>new</w:t></w:r></w:ins>',
  '<w:del w:id="1" w:author="A"><w:r><w:t>old</w:t></w:r></w:del>',
  '<w:del w:id="2" w:author="A"><w:r><w:delText>old</w:delText></w:r></w:del>',
  '<w:bookmarkStart w:id="3" w:name="B"/><w:bookmarkEnd w:id="3"/>',
  '<w:sdt><w:sdtPr><w:id w:val="4"/></w:sdtPr><w:sdtContent><w:r><w:t>c</w:t></w:r></w:sdtContent></w:sdt>',
);
const paragraph = fc
  .tuple(attributes, declaration, content)
  .map(([ids, own, inner]) =>
    inner === "" ? `<w:p${own}${ids}/>` : `<w:p${own}${ids}>${inner}</w:p>`,
  );
const cell = fc.oneof(
  { weight: 4, arbitrary: paragraph.map((inner) => `<w:tc>${inner}</w:tc>`) },
  {
    weight: 1,
    arbitrary: fc.constantFrom("<w:tc/>", "<w:tc><w:tcPr/></w:tc>"),
  },
);
const row = (cells: string): string =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cells}</w:tr></w:tbl>`;
const level = fc.record({
  before: fc.array(paragraph, { maxLength: 3 }).map((all) => all.join("")),
  host: attributes,
  sibling: cell,
  /** Whether the cell that holds the next group ends in a paragraph. */
  closed: fc.boolean(),
});

const caseArbitrary = fc.record({
  levels: fc.array(level, { minLength: 2, maxLength: 4 }),
  idPrefix: fc.constantFrom("w14", "wordml2010"),
});

const packageOf = async ({
  levels,
  idPrefix,
}: {
  levels: readonly {
    before: string;
    host: string;
    sibling: string;
    closed: boolean;
  }[];
  idPrefix: string;
}): Promise<ArrayBuffer> => {
  let inner = "";
  for (const { before, host, sibling, closed } of levels) {
    const nested =
      inner === ""
        ? ""
        : row(
            `${sibling}<w:tc>${closed ? inner : row(`<w:tc>${inner}</w:tc>`)}</w:tc>`,
          );
    inner = `<w:p${host}><w:r><w:pict><v:group style="width:300pt;height:60pt"><v:rect id="Box" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${before}${nested}<w:p/></w:txbxContent></v:textbox></v:rect><v:oval style="width:20pt;height:20pt"></v:oval></v:group></w:pict></w:r></w:p>`;
  }
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="${W}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:${idPrefix}="${W14}"><w:body><w:p><w:r><w:t>Host</w:t></w:r></w:p>${inner}<w:sectPr/></w:body></w:document>`.replaceAll(
      "ID:",
      `${idPrefix}:`,
    ),
  );
  return new Uint8Array(await zip.generate()).buffer;
};

const openAt = (bytes: ArrayBuffer, nestedCaptures: number) =>
  parseDocxWithPreviewBudget(
    bytes,
    { preloadFonts: false },
    { nestedCaptures },
  );

/** The least limit the package opens under: each refusal names what it met. */
const scoreOf = async (bytes: ArrayBuffer): Promise<number> => {
  for (let limit = 0; ;) {
    try {
      // oxlint-disable-next-line no-await-in-loop -- each limit comes from the refusal before it
      await openAt(bytes, limit);
      return limit;
    } catch (error) {
      if (
        !(error instanceof DocxParseError) ||
        !(error.cause instanceof XmlResourceLimitError)
      )
        throw error;
      limit = error.cause.observed;
    }
  }
};

const saveSession = async (bytes: ArrayBuffer): Promise<ArrayBuffer> => {
  const { session } = (await openCanonicalDocxSession(bytes)).unwrap();
  const { buffer } = await serializeCanonicalSave({
    snapshot: session.captureSaveSnapshot(),
    options: { mode: "full" },
  });
  return buffer;
};

test("no save raises the score of a nested document, and every route gives one", async () => {
  await assertProperty(
    fc.property(caseArbitrary, async (shape) => {
      const source = await packageOf(shape);
      const score = await scoreOf(source);
      expect(score).toBeGreaterThan(0);
      const prepared = (await prepareCanonicalDocxInput(source)).unwrap();
      expect(await scoreOf(prepared.slice().buffer)).toBe(score);
      for (const save of [
        async (bytes: ArrayBuffer) => createDocx(await openAt(bytes, score)),
        saveSession,
      ]) {
        let bytes = source;
        for (const _round of ROUNDS) {
          // oxlint-disable-next-line no-await-in-loop -- each round reads what the one before saved
          bytes = await save(bytes);
          // oxlint-disable-next-line no-await-in-loop -- each round reads what the one before saved
          expect(await scoreOf(bytes)).toBe(score);
        }
      }
    }),
    { id: "no save raises the score of a nested document", numRuns: 60 },
  );
});
