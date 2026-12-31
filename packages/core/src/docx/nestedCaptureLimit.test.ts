/**
 * Nested captured groups are bounded per package. A package over the bound is
 * refused before their content is read.
 */
import { panic } from "better-result";
import { describe, expect, spyOn, test } from "bun:test";

import { XmlResourceLimitError } from "@stll/docx-core/xml/limits";
import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { openCanonicalDocxSession } from "../canonical/canonicalRoomBase";
import { serializeCanonicalSave } from "./canonicalSave";
import { parseDocumentBody } from "./documentParser";
import { parseDocx, parseDocxWithPreviewBudget } from "./parser";
import { NESTED_CAPTURE_LIMIT_CHARACTERS } from "./previewBudget";
import { createEmptyDocx } from "./rezip";
import * as shapeCaptures from "./shapeAlternateContent";
import * as verbatimCapture from "./verbatimCapture";

const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NAMESPACES = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${OFFICE}"`;
const MESSAGE = "This document exceeds the limit for grouped drawings.";

type Chain = { xml: string; score: number };

let nextId = 0x10000000;
/** Every paragraph has its id, so an editor open adds nothing to the source. */
const paragraph = (content: string): string => {
  nextId += 1;
  return `<w:p w14:paraId="${nextId.toString(16).toUpperCase()}" w14:textId="77777777">${content}</w:p>`;
};
const run = (content: string): string => `<w:r>${content}</w:r>`;
const text = (value: string): string => run(`<w:t>${value}</w:t>`);

/**
 * `depth` groups, each in a table cell of the one around it, and the score
 * its nested groups are charged. The markup is spelled as folio writes it.
 */
const chain = (depth: number, value: string): Chain => {
  let content = paragraph(text(value));
  let score = 0;
  for (let around = depth - 1; around >= 0; around -= 1) {
    const pict = `<w:pict><v:group style="width:300pt;height:60pt"><v:rect style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:rect><v:oval style="width:20pt;height:20pt"/></v:group></w:pict>`;
    score += pict.length * around;
    if (around === 0) return { xml: paragraph(run(pict)), score };
    content = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${paragraph(run(pict))}</w:tc></w:tr></w:tbl>${paragraph(text("after"))}`;
  }
  return panic("A chain holds at least one group.");
};

const repeated = (count: number, build: () => Chain): Chain => {
  const chains = Array.from({ length: count }, build);
  return {
    xml: chains.map(({ xml }) => xml).join(""),
    score: chains.reduce((total, { score }) => total + score, 0),
  };
};

type Stories = { body?: string; header?: string; footnote?: string };

const packageOf = async ({
  body = "",
  header,
  footnote,
}: Stories): Promise<Uint8Array<ArrayBuffer>> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const relationships: string[] = [];
  const overrides: string[] = [];
  const add = (type: string, file: string, xml: string): void => {
    zip.set(`word/${file}.xml`, xml);
    relationships.push(
      `<Relationship Id="rId${file}" Type="${OFFICE}/${type}" Target="${file}.xml"/>`,
    );
    overrides.push(
      `<Override PartName="/word/${file}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`,
    );
  };
  if (header !== undefined)
    add("header", "header1", `<w:hdr ${NAMESPACES}>${header}</w:hdr>`);
  if (footnote !== undefined)
    add(
      "footnotes",
      "footnotes",
      `<w:footnotes ${NAMESPACES}><w:footnote w:id="1">${footnote}</w:footnote></w:footnotes>`,
    );
  const patch = async (path: string, close: string, xml: string) => {
    const source = await (zip.entry(path) ?? panic(`Missing ${path}`)).text();
    zip.set(path, source.replace(close, `${xml}${close}`));
  };
  await patch("[Content_Types].xml", "</Types>", overrides.join(""));
  await patch(
    "word/_rels/document.xml.rels",
    "</Relationships>",
    relationships.join(""),
  );
  const note =
    footnote === undefined
      ? ""
      : paragraph(run('<w:footnoteReference w:id="1"/>'));
  const section =
    header === undefined
      ? "<w:sectPr/>"
      : '<w:sectPr><w:headerReference w:type="default" r:id="rIdheader1"/></w:sectPr>';
  zip.set(
    "word/document.xml",
    `<w:document ${NAMESPACES}><w:body>${paragraph(text("Host"))}${body}${note}${section}</w:body></w:document>`,
  );
  return new Uint8Array(await zip.generate());
};

const limitErrorOf = (error: unknown): XmlResourceLimitError => {
  let cause = error;
  while (cause instanceof Error) {
    if (cause instanceof XmlResourceLimitError) return cause;
    cause = cause.cause;
  }
  return panic("Expected the resource limit refusal.", error);
};

const refusalOf = async (
  open: () => Promise<unknown>,
): Promise<XmlResourceLimitError> => {
  try {
    await open();
  } catch (error) {
    return limitErrorOf(error);
  }
  return panic("Expected the document to be refused.");
};

const open = (bytes: Uint8Array<ArrayBuffer>) =>
  parseDocx(bytes, { preloadFonts: false });
const openAtLimit = (bytes: Uint8Array<ArrayBuffer>, nestedCaptures: number) =>
  parseDocxWithPreviewBudget(
    bytes,
    { preloadFonts: false },
    { nestedCaptures },
  );

/** The package reads at exactly `score` and is refused one character below. */
const expectScore = async (
  bytes: Uint8Array<ArrayBuffer>,
  score: number,
): Promise<void> => {
  await openAtLimit(bytes, score);
  expect(await refusalOf(() => openAtLimit(bytes, score - 1))).toMatchObject({
    limit: "captured-drawings",
    observed: score,
    allowed: score - 1,
  });
};

/** Text for the innermost of eight groups that alone passes the limit. */
const LONG_TEXT = "x".repeat(Math.ceil(NESTED_CAPTURE_LIMIT_CHARACTERS / 28));

describe("nested captured groups", () => {
  test("groups that do not nest cost nothing", async () => {
    const groups = repeated(200, () => chain(1, "x".repeat(6000)));
    expect(groups.score).toBe(0);
    expect(groups.xml.length).toBeGreaterThan(NESTED_CAPTURE_LIMIT_CHARACTERS);
    const bytes = await packageOf({ body: groups.xml });
    await open(bytes);
    await openAtLimit(bytes, 0);
  });

  test("an ordinary box in a group and an alternate content box around one cost nothing", async () => {
    const box = paragraph(
      run(
        `<w:pict><v:rect style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${paragraph(text("Box"))}</w:txbxContent></v:textbox></v:rect></w:pict>`,
      ),
    );
    const inCell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${box}</w:tc></w:tr></w:tbl>`;
    const around = chain(1, "Text").xml.replace(
      "<w:txbxContent>",
      `<w:txbxContent>${inCell}`,
    );
    const alternate = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr/><wps:txbx><w:txbxContent><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${chain(1, "Inner").xml}</w:tc></w:tr></w:tbl>${paragraph(text("after"))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent>`;
    await openAtLimit(
      await packageOf({ body: `${around}${paragraph(run(alternate))}` }),
      0,
    );
  });

  test.each([2, 3])(
    "a depth %i document keeps its score through three saves",
    async (depth) => {
      const nested = chain(depth, "Tom &amp; Jo");
      let bytes = await packageOf({
        body: nested.xml,
        header: nested.xml.replaceAll('paraId="1', 'paraId="2'),
      });
      await expectScore(bytes, nested.score * 2);
      for (let round = 0; round < 3; round += 1) {
        const { session } = (
          await openCanonicalDocxSession(bytes.buffer)
        ).unwrap();
        const { buffer } = await serializeCanonicalSave({
          snapshot: session.captureSaveSnapshot(),
          options: { mode: "full" },
        });
        bytes = new Uint8Array(buffer.slice(0));
        await expectScore(bytes, nested.score * 2);
      }
    },
  );

  test("the limit is refused by every open and leaves the input alone", async () => {
    const bytes = await packageOf({ body: chain(8, LONG_TEXT).xml });
    const before = bytes.slice();
    const refusals = [
      await refusalOf(() => open(bytes)),
      await refusalOf(async () =>
        (await openCanonicalDocxSession(bytes.buffer)).unwrap(),
      ),
      await refusalOf(() => FolioDocxReviewer.fromBuffer(bytes.buffer)),
    ];
    for (const refusal of refusals) {
      expect(refusal).toMatchObject({
        message: MESSAGE,
        limit: "captured-drawings",
        allowed: NESTED_CAPTURE_LIMIT_CHARACTERS,
      });
      expect(refusal.observed).toBeGreaterThan(refusal.allowed);
    }
    expect(bytes).toEqual(before);
  });

  test("many small chains add up", async () => {
    const { score } = chain(8, "x");
    const count = Math.floor(NESTED_CAPTURE_LIMIT_CHARACTERS / score);
    const bodyOf = (chains: number) =>
      packageOf({ body: repeated(chains, () => chain(8, "x")).xml });
    await open(await bodyOf(count));
    const over = await bodyOf(count + 1);
    expect(await refusalOf(() => open(over))).toMatchObject({
      message: MESSAGE,
      limit: "captured-drawings",
    });
  });

  test("the body, headers and notes share one sum, and packages do not", async () => {
    const [body, header, footnote] = [1, 2, 3].map(() => chain(3, "Text"));
    if (!body || !header || !footnote) panic("Missing chain.");
    const bytes = await packageOf({
      body: body.xml,
      header: header.xml,
      footnote: footnote.xml,
    });
    const score = body.score + header.score + footnote.score;
    await expectScore(bytes, score);
    await expectScore(bytes, score);
  });

  test("the refusal precedes every capture and comparison text", async () => {
    const bytes = await packageOf({ body: chain(8, LONG_TEXT).xml });
    const compared = spyOn(shapeCaptures, "refingerprintShapeAlternateContent");
    const captured = spyOn(verbatimCapture, "captureVerbatimXml");
    try {
      await refusalOf(() => open(bytes));
      expect(compared).not.toHaveBeenCalled();
      expect(
        captured.mock.calls.filter(([element]) => element.name === "w:pict"),
      ).toEqual([]);
    } finally {
      compared.mockRestore();
      captured.mockRestore();
    }
  });

  test("a part read on its own, as a save reads one, is not refused", () => {
    const { xml, score } = chain(8, LONG_TEXT);
    expect(score).toBeGreaterThan(NESTED_CAPTURE_LIMIT_CHARACTERS);
    expect(
      parseDocumentBody(
        `<w:document ${NAMESPACES}><w:body>${xml}</w:body></w:document>`,
      ).content,
    ).toHaveLength(1);
  });
});
