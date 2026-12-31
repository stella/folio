/**
 * A document that opens can be saved and opened again.
 *
 * Each case is held to exactly the limit its own source needs, so one
 * character a save adds inside a nested group and the source was not charged
 * for refuses the saved file. Both writers run, three rounds each.
 */
import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState, TextSelection } from "prosemirror-state";

import { XmlResourceLimitError } from "@stll/docx-core/xml/limits";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { openCanonicalDocxSession } from "../canonical/canonicalRoomBase";
import { publishCanonicalProjection } from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { DocxParseError, parseDocxWithPreviewBudget } from "../docx/parser";
import { createDocx, createEmptyDocx } from "../docx/rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const ROUNDS = [1, 2, 3];
const HOST = "Host";
const BESIDE = "Beside";

/** A paragraph's attributes: both ids, either one, none, or unusable ones. */
const attributes = fc.constantFrom(
  "",
  ' ID:paraId="1A2B3C4D" ID:textId="77777777"',
  ' ID:paraId="1A2B3C4E"',
  ' ID:textId="77777777"',
  ' ID:paraId="00000000"',
  ' ID:paraId="abc"',
  ` ID:paraId="${"A".repeat(300)}"`,
);
const declaration = fc.constantFrom(
  "",
  ' xmlns:x="urn:example:x"',
  ` xmlns:own="${W14}"`,
  ` xmlns:x="urn:${"x".repeat(300)}" x:${"n".repeat(300)}="v"`,
);
const content = fc.constantFrom(
  "",
  "<w:r><w:t>Text</w:t></w:r>",
  '<w:r><w:t xml:space="preserve"> a &amp; b </w:t><w:tab/><w:br></w:br></w:r>',
  `<w:r><w:t xml:space="${"s".repeat(300)}">c</w:t></w:r>`,
  '<far:mark far:kind="v"/>',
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
/** What ends a box: a paragraph, or a table, which leaves it one short. */
const BOX_ENDS = ["paragraph", "table"] as const;
type BoxEnd = (typeof BOX_ENDS)[number];
const boxEnd = fc.constantFrom(...BOX_ENDS);
const row = (cells: string): string =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cells}</w:tr></w:tbl>`;
const group = (host: string, box: string): string =>
  `<w:p${host}><w:r><w:pict><v:group style="width:300pt;height:60pt"><v:rect id="Box" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${box}</w:txbxContent></v:textbox></v:rect><v:oval style="width:20pt;height:20pt"></v:oval></v:group></w:pict></w:r></w:p>`;
const cell = fc.oneof(
  { weight: 4, arbitrary: paragraph.map((inner) => `<w:tc>${inner}</w:tc>`) },
  {
    weight: 1,
    arbitrary: fc.constantFrom(
      "<w:tc/>",
      "<w:tc><w:tcPr/></w:tc>",
      '<w:tc><w:p xmlns:w="urn:example:w"/></w:tc>',
      '<w:tc><w:p/><other:p xmlns:other="urn:example:w"/></w:tc>',
    ),
  },
  {
    weight: 2,
    arbitrary: fc.constantFrom(
      `<w:tc>${group("", "")}</w:tc>`,
      `<w:tc>${group("", row("<w:tc/>"))}</w:tc>`,
    ),
  },
);
const level = fc.record({
  before: fc.array(paragraph, { maxLength: 3 }).map((all) => all.join("")),
  host: attributes,
  sibling: cell,
  /** Whether the cell that holds the next group ends in a paragraph. */
  closed: fc.boolean(),
  end: boxEnd,
});

const caseArbitrary = fc.record({
  /** The innermost box holds nothing at all. */
  hollow: fc.boolean(),
  levels: fc.array(level, { minLength: 2, maxLength: 4 }),
  /** An ordinary box around the outermost group, by what ends that box. */
  around: fc.option(boxEnd, { nil: undefined }),
  idPrefix: fc.constantFrom("w14", "wordml2010", "i".repeat(170)),
  /** The namespace the body binds for the groups' own markup. */
  far: fc.constantFrom(
    "urn:example:far",
    `urn:${"f".repeat(300)}`,
    `urn:${"f".repeat(1900)}`,
  ),
});

type Drawn<T> = T extends fc.Arbitrary<infer Value> ? Value : never;

const ordinaryBox = (inner: string, end: BoxEnd): string =>
  `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>${BESIDE}</w:t></w:r></w:p>${row(`<w:tc>${inner}</w:tc>`)}${end === "paragraph" ? "<w:p/>" : ""}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

const packageOf = async ({
  hollow,
  levels,
  around,
  idPrefix,
  far,
}: Drawn<typeof caseArbitrary>): Promise<ArrayBuffer> => {
  let inner = "";
  for (const { before, host, sibling, closed, end } of levels) {
    if (inner === "" && hollow) {
      inner = group(host, "");
      continue;
    }
    const holder = closed ? inner : row(`<w:tc>${inner}</w:tc>`);
    const nested = row(`${sibling}<w:tc>${inner === "" ? "" : holder}</w:tc>`);
    inner = group(
      host,
      `${before}${nested}${end === "paragraph" ? "<w:p/>" : ""}`,
    );
  }
  if (around !== undefined) inner = ordinaryBox(inner, around);
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="${W}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:${idPrefix}="${W14}" xmlns:far="${far}"><w:body><w:p><w:r><w:t>${HOST}</w:t></w:r></w:p>${inner}<w:sectPr/></w:body></w:document>`.replaceAll(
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

type SessionSave = {
  mode: "full" | "prefer-selective";
  /** The text typed into first, by its start; nothing is typed without it. */
  typeAt?: string;
};

const saveSession =
  ({ mode, typeAt }: SessionSave) =>
  async (bytes: ArrayBuffer): Promise<ArrayBuffer> => {
    const { session } = (await openCanonicalDocxSession(bytes)).unwrap();
    if (typeAt !== undefined) {
      const { doc } = session.projection;
      let from = -1;
      doc.descendants((node, position) => {
        if (node.text?.endsWith(typeAt)) from = position;
      });
      expect(from).toBeGreaterThan(0);
      const state = EditorState.create({
        doc,
        selection: TextSelection.create(doc, from),
      });
      const commit = session
        .prepareReplace(state, {
          story: "main",
          from,
          to: from,
          text: "N",
          semantic: "typing",
        })
        .unwrap();
      publishCanonicalProjection({ session, state, commit }).unwrap();
    }
    const { buffer } = await serializeCanonicalSave({
      snapshot: session.captureSaveSnapshot(),
      options: { mode },
    });
    if (typeAt !== undefined)
      expect(await bodyOf(buffer)).toContain(`N${typeAt}`);
    return buffer;
  };

const bodyOf = async (bytes: ArrayBuffer): Promise<string> => {
  const zip = await ZipArchive.read(bytes);
  return (
    zip.entry("word/document.xml") ?? panic("Missing the document part.")
  ).text();
};
const groupsIn = (xml: string): number => xml.split("<v:group ").length - 1;

test("no save raises the score of a nested document, and every route gives one", async () => {
  await assertProperty(
    fc.property(caseArbitrary, async (shape) => {
      const source = await packageOf(shape);
      const groups = groupsIn(await bodyOf(source));
      const score = await scoreOf(source);
      expect(score).toBeGreaterThan(0);
      const prepared = (await prepareCanonicalDocxInput(source)).unwrap();
      expect(await scoreOf(prepared.slice().buffer)).toBeLessThanOrEqual(score);
      for (const save of [
        async (bytes: ArrayBuffer) => createDocx(await openAt(bytes, score)),
        saveSession({ mode: "full" }),
        saveSession({ mode: "prefer-selective", typeAt: HOST }),
        saveSession({ mode: "full", typeAt: HOST }),
        ...(shape.around === undefined
          ? []
          : [
              saveSession({ mode: "prefer-selective", typeAt: BESIDE }),
              saveSession({ mode: "full", typeAt: BESIDE }),
            ]),
      ]) {
        let bytes = source;
        for (const _round of ROUNDS) {
          // oxlint-disable-next-line no-await-in-loop -- each round reads what the one before saved
          bytes = await save(bytes);
          // oxlint-disable-next-line no-await-in-loop -- each round reads what the one before saved
          expect(await scoreOf(bytes)).toBeLessThanOrEqual(score);
          // oxlint-disable-next-line no-await-in-loop -- each round reads what the one before saved
          expect(groupsIn(await bodyOf(bytes))).toBe(groups);
        }
      }
    }),
    { id: "no save raises the score of a nested document", numRuns: 30 },
  );
});
