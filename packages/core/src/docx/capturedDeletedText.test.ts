import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
/**
 * Markup kept as it was read has its text spelled for the place a save writes
 * it to: `w:delText` and `w:delInstrText` inside a `w:del`, `w:t` and
 * `w:instrText` anywhere else (ISO/IEC 29500-1 §17.3.3.7). A revision comes
 * and goes around such markup after it was read, so the spelling it was read
 * with decides nothing.
 */
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";

import { ZipArchive } from "@stll/docx-core/zip";

import { propertyTestTimeout } from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { generateRedlineDocx } from "../redline";
import {
  control,
  customXml,
  deleted,
  documentXml,
  field,
  link,
  misspelledText,
  NAMESPACES,
  packageOf,
  revision,
  run,
  tag,
  TARGET,
  textBox,
  wholeField,
} from "./__tests__/deletedTextSpelling";
import { createEmptyDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(30_000));

const SHAPES = {
  "a control in a link": link(control(run("Alpha"))),
  "a control in a tag in a link": link(tag(control(run("Alpha")))),
  "a tag in a control in a link": link(control(customXml(run("Alpha")))),
  "a control in a control in a link": link(
    control(run("Al") + control(run("pha"))),
  ),
  "a whole field in a control in a link": link(
    control(wholeField(run("Alpha"))),
  ),
  "a text box in a control in a link": link(
    control(run("Alpha") + textBox(run("inside"))),
  ),
  "a control in a simple field": field(control(run("Alpha"))),
  "a control in a link in a simple field": field(link(control(run("Alpha")))),
  "a vendor element": `<x:note xmlns:x="urn:example:vendor">${run("Alpha")}</x:note>`,
  "run text in an equation":
    "<m:oMath><m:r><w:t>Alpha</w:t></m:r><m:r><m:t>x</m:t></m:r></m:oMath>",
  "a control under another prefix":
    '<q:hyperlink xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" q:anchor="place"><q:sdt><q:sdtPr><q:id q:val="77"/></q:sdtPr><q:sdtContent><q:r><q:t>Alpha</q:t></q:r></q:sdtContent></q:sdt></q:hyperlink>',
};
const shapes = Object.entries(SHAPES);

const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STORIES = {
  header: { root: "hdr", type: "header", part: "word/header9.xml" },
  footnote: {
    root: "footnotes",
    type: "footnotes",
    part: "word/footnotes.xml",
  },
  endnote: { root: "endnotes", type: "endnotes", part: "word/endnotes.xml" },
  comment: { root: "comments", type: "comments", part: "word/comments.xml" },
} as const;

/** A package whose header, note or comment holds the paragraph. */
const storyPackage = async (
  story: keyof typeof STORIES,
  paragraph: string,
): Promise<{ bytes: ArrayBuffer; part: string }> => {
  const { root, type, part } = STORIES[story];
  const zip = await ZipArchive.read(await createEmptyDocx());
  const add = async (name: string, close: string, xml: string) => {
    const text = (await zip.entry(name)?.text()) ?? panic(`No ${name}`);
    zip.set(name, text.replace(close, `${xml}${close}`));
  };
  expect(zip.entry(part)).toBeUndefined();
  await add(
    "[Content_Types].xml",
    "</Types>",
    `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`,
  );
  await add(
    "word/_rels/document.xml.rels",
    "</Relationships>",
    `<Relationship Id="rIdKept" Type="${RELATIONSHIPS}/${type}" Target="${part.slice("word/".length)}"/>`,
  );
  const inner =
    story === "header"
      ? paragraph
      : `<w:${story} w:id="2" w:author="Author">${paragraph}</w:${story}>`;
  zip.set(part, `<w:${root} ${NAMESPACES}>${inner}</w:${root}>`);
  const reference =
    story === "header"
      ? ""
      : `<w:p><w:r><w:${story}Reference w:id="2"/></w:r></w:p>`;
  const section =
    story === "header"
      ? '<w:sectPr><w:headerReference w:type="default" r:id="rIdKept"/></w:sectPr>'
      : "<w:sectPr/>";
  zip.set(
    "word/document.xml",
    `<w:document ${NAMESPACES} xmlns:r="${RELATIONSHIPS}"><w:body><w:p>${run("Body")}</w:p>${reference}${section}</w:body></w:document>`,
  );
  return { bytes: (await zip.generate()).slice().buffer, part };
};

const open = (bytes: ArrayBuffer, author = "Reviewer") =>
  FolioDocxReviewer.fromBuffer(bytes.slice(0), { author });
const resaved = async (bytes: ArrayBuffer) => (await open(bytes)).toBuffer();
/** Every word of the target paragraph, whichever element spells it. */
const wordsOf = (xml: string): string =>
  [
    ...(
      /<w:p\b[^>]*w14:paraId="10000001"[\s\S]*?(?=<w:p\b[^>]*w14:paraId="10000002")/u.exec(
        xml,
      )?.[0] ?? ""
    ).matchAll(/<\w+:(?:t|delText)\b[^>]*>([^<]*)</gu),
  ]
    .map((match) => match[1])
    .join("");
const deleteTarget = (reviewer: FolioDocxReviewer) => {
  const receipt = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "delete", type: "deleteBlock", blockId: TARGET }],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(receipt.applied).toHaveLength(1);
};

/** The invariant a saved deletion holds, and what its decisions leave. */
const expectDeletion = async (saved: ArrayBuffer, words: string) => {
  const xml = await documentXml(saved);
  expect(xml).toContain("<w:del ");
  expect(misspelledText(xml)).toEqual([]);
  expect(wordsOf(xml)).toBe(words);
  expect(await documentXml(await resaved(saved))).toBe(xml);

  const rejecting = await open(saved);
  rejecting.rejectAll();
  const rejected = await documentXml(await rejecting.toBuffer());
  expect(rejected).not.toMatch(/<w:del[ >]/u);
  expect(misspelledText(rejected)).toEqual([]);
  expect(wordsOf(rejected)).toBe(words);

  const accepting = await open(saved);
  accepting.acceptAll();
  const accepted = await documentXml(await accepting.toBuffer());
  expect(misspelledText(accepted)).toEqual([]);
  expect(accepted).not.toContain("Alpha");
};

describe("a deletion put around kept markup", () => {
  test.each(shapes)("by an operation: %s", async (_name, shape) => {
    const source = await packageOf(shape);
    const words = wordsOf(await documentXml(source));
    const reviewer = await open(source);
    deleteTarget(reviewer);
    await expectDeletion(await reviewer.toBuffer(), words);
  });

  test.each(shapes)("by a comparison: %s", async (_name, shape) => {
    const source = await packageOf(shape);
    const redline = await generateRedlineDocx(source, await packageOf(null), {
      author: "Reviewer",
    });
    await expectDeletion(redline.buffer, wordsOf(await documentXml(source)));
  });
});

describe("a deletion a file already holds", () => {
  const stored = {
    "in a link": (inner: string) => link(revision("del", inner)),
    "around a link": (inner: string) => revision("del", link(inner)),
    "in a simple field": (inner: string) => field(revision("del", inner)),
  };
  for (const [place, wrap] of Object.entries(stored)) {
    test(`${place}, its kept text spelled as live text`, async () => {
      const source = await packageOf(wrap(control(run("Alpha"))));
      const saved = await documentXml(await resaved(source));
      expect(misspelledText(saved)).toEqual([]);
      expect(saved).toMatch(/<w:delText[^>]*>Alpha</u);
    });

    test(`${place}, its kept text spelled as deleted text`, async () => {
      const source = await packageOf(wrap(control(deleted(run("Alpha")))));
      const saved = await documentXml(await resaved(source));
      expect(misspelledText(saved)).toEqual([]);
      expect(saved.match(/Alpha/gu)).toHaveLength(1);
      const reviewer = await open(source);
      reviewer.rejectAll();
      const rejected = await documentXml(await reviewer.toBuffer());
      expect(misspelledText(rejected)).toEqual([]);
      expect(rejected).toMatch(/<w:t[^>]*>Alpha</u);
    });
  }
});

/** Every kind of markup a repair must leave alone, around the live text. */
const CROWDED_PARAGRAPH =
  `<w:p w14:paraId="10000004" w14:textId="77777777"><w:pPr><w:spacing w:after="120"/></w:pPr>` +
  `<w:bookmarkStart w:id="31" w:name="kept"/>${run("live ")}<w:proofErr w:type="spellStart"/>` +
  `${link(revision("del", control(run("Alpha") + wholeField(run("result")))))}<w:bookmarkEnd w:id="31"/>` +
  `<x:note xmlns:x="urn:example:vendor" x:kind="aside">kept</x:note>` +
  `<w:moveFrom w:id="905" w:author="Author">${run("moved ")}</w:moveFrom>` +
  `${revision("ins", run("added")).replace('"901"', '"906"')}` +
  `${textBox(run("inside")).replace("<w:p>", '<w:p w14:paraId="10000005" w14:textId="77777777">')}</w:p>`;
const CROWDED_REPAIRED = CROWDED_PARAGRAPH.replace(
  /<w:del [\s\S]*?<\/w:del>/u,
  deleted,
);

test.each(["header", "footnote", "endnote", "comment"] as const)(
  "a file's live deleted text in a %s: only its names change",
  async (story) => {
    const { bytes, part } = await storyPackage(story, CROWDED_PARAGRAPH);
    const partOf = async (saved: ArrayBuffer) =>
      (await (await ZipArchive.read(saved)).entry(part)?.text()) ??
      panic("The package has the part.");
    const source = await partOf(bytes);
    expect(misspelledText(source)).not.toEqual([]);
    expect(await partOf(await resaved(bytes))).toBe(
      source.replace(CROWDED_PARAGRAPH, () => CROWDED_REPAIRED),
    );
  },
);

test.each([
  ["the body", (paragraph: string) => paragraph],
  [
    "a table cell",
    (paragraph: string) =>
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${paragraph}</w:tc></w:tr></w:tbl>`,
  ],
  [
    "a text box",
    (paragraph: string) =>
      `<w:p w14:paraId="10000006" w14:textId="77777777">${textBox("").replace("<w:p></w:p>", () => paragraph)}</w:p>`,
  ],
])(
  "a file's live deleted text in %s: only its names change",
  async (_name, place) => {
    const zip = await ZipArchive.read(await packageOf(null));
    const plain = (await zip.entry("word/document.xml")?.text()) ?? "";
    const withParagraph = (paragraph: string) =>
      plain.replace("</w:body>", () => `${place(paragraph)}</w:body>`);
    zip.set("word/document.xml", withParagraph(CROWDED_PARAGRAPH));
    const source = (await zip.generate()).slice().buffer;
    const expected = withParagraph(CROWDED_REPAIRED);
    expect(expected).not.toBe(withParagraph(CROWDED_PARAGRAPH));
    expect(await documentXml(await resaved(source))).toBe(expected);

    const reviewer = await open(source);
    const receipt = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          {
            id: "edit",
            type: "replaceInBlock",
            blockId: "10000002",
            find: "Next",
            replace: "Last",
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(receipt.applied).toHaveLength(1);
    const edited = await documentXml(await reviewer.toBuffer());
    expect(edited).toContain(place(CROWDED_REPAIRED));
    expect(edited).toContain("Last");
  },
);

test("a file spelled rightly is saved as it was", async () => {
  const source = await packageOf(
    link(revision("del", control(deleted(run("Alpha"))))),
  );
  expect(await documentXml(await resaved(source))).toBe(
    await documentXml(source),
  );
});

test.each(["ins", "moveFrom"] as const)(
  "a w:%s nested in a deletion keeps the spelling it was read with",
  async (change) => {
    for (const kept of [run("Alpha"), link(run("Alpha"))]) {
      const source = await packageOf(
        revision("del", revision(change, kept).replace('"901"', '"902"')),
      );
      expect(await documentXml(await resaved(source))).toBe(
        await documentXml(source),
      );
    }
  },
);

test.each([
  "<!-- </w:del> -->",
  "<?note </w:del> ?>",
  '<w:r><w:tab/><!-- <w:t " --></w:r>',
])("a file's live deleted text is found after %s", async (before) => {
  const source = await packageOf(before + revision("del", run("Alpha")));
  expect(await documentXml(await resaved(source))).toBe(
    (await documentXml(source)).replace(run("Alpha"), () =>
      deleted(run("Alpha")),
    ),
  );
});

test("run text under another prefix is spelled as deleted", async () => {
  const ruby = (name: string) =>
    `<o:rubyBase><o:r><o:${name}>Alpha</o:${name}></o:r></o:rubyBase>`;
  const reviewer = await open(
    await packageOf(
      `<w:r><o:ruby xmlns:o="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${ruby("t")}</o:ruby></w:r>`,
    ),
  );
  deleteTarget(reviewer);
  const saved = await reviewer.toBuffer();
  expect(await documentXml(saved)).toContain(ruby("delText"));
  const reopened = await open(saved);
  reopened.rejectAll();
  expect(await documentXml(await reopened.toBuffer())).toContain(ruby("t"));
});

test("a rejected equation keeps an inner deletion and foreign markup", async () => {
  const inner =
    `<w:del w:id="902" w:author="Other"><m:r><w:delText>x</w:delText></m:r></w:del>` +
    `<m:r><x:delText xmlns:x="urn:example:vendor">y</x:delText></m:r>`;
  const reviewer = await open(
    await packageOf(revision("del", `<m:oMath>${inner}</m:oMath>`)),
  );
  reviewer.rejectAll();
  expect(await documentXml(await reviewer.toBuffer())).toContain(inner);
});

test("an equation's deleted run text is live again after a rejection", async () => {
  const equation = (name: string) =>
    `<m:oMath><m:r><w:${name}>Alpha</w:${name}></m:r></m:oMath>`;
  const reviewer = await open(
    await packageOf(revision("del", equation("delText"))),
  );
  reviewer.rejectAll();
  expect(await documentXml(await reviewer.toBuffer())).toContain(equation("t"));
});

describe("only the deleted part changes its spelling", () => {
  test("a control with a deleted and a kept part", async () => {
    const saved = await documentXml(
      await resaved(
        await packageOf(
          control(run("kept ") + revision("del", deleted(run("Alpha")))),
        ),
      ),
    );
    expect(misspelledText(saved)).toEqual([]);
    expect(saved).toMatch(/<w:t [^>]*>kept </u);
    expect(saved).toMatch(/<w:delText[^>]*>Alpha</u);
  });

  test("an insertion another author deletes", async () => {
    const reviewer = await open(
      await packageOf(revision("ins", link(control(run("Alpha"))))),
    );
    deleteTarget(reviewer);
    const saved = await reviewer.toBuffer();
    const xml = await documentXml(saved);
    expect(misspelledText(xml)).toEqual([]);
    expect(xml).toContain("<w:ins ");
    expect(xml).toMatch(/<w:delText[^>]*>Alpha</u);
  });

  test("a text box in deleted markup keeps its own text", async () => {
    const reviewer = await open(
      await packageOf(SHAPES["a text box in a control in a link"]),
    );
    deleteTarget(reviewer);
    const xml = await documentXml(await reviewer.toBuffer());
    expect(xml).toMatch(/<w:delText[^>]*>Alpha</u);
    expect(xml).toMatch(/<w:t[^>]*>inside</u);
  });
});

const FIXTURES = path.join(import.meta.dir, "__tests__/__fixtures__/corpus");

/** Fixtures that are locked or empty, so no paragraph of theirs is deleted. */
const UNDELETED_FIXTURES: ReadonlySet<string> = new Set([
  "inline-sdt-mixed-rpr.docx",
  "lock-content-locked.docx",
  "lock-sdt-content-locked.docx",
  "lock-sdt-locked.docx",
  "upstream-empty.docx",
]);

/** Every fixture with each of its paragraphs deleted as a tracked change. */
test.each(readdirSync(FIXTURES).filter((name) => name.endsWith(".docx")))(
  "a saved file holds no live text in a deletion: %s",
  async (name) => {
    const bytes = readFileSync(path.join(FIXTURES, name));
    const reviewer = await open(new Uint8Array(bytes).buffer);
    let applied = 0;
    for (const { id } of reviewer.getContent())
      applied += reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: [{ id: "delete", type: "deleteBlock", blockId: id }],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      ).applied.length;
    expect(applied === 0).toBe(UNDELETED_FIXTURES.has(name));
    const saved = await ZipArchive.read(await reviewer.toBuffer());
    for (const entry of saved.entries())
      if (/^word\/[^/]+\.xml$/u.test(entry.path))
        expect(misspelledText(await entry.text())).toEqual([]);
  },
);
