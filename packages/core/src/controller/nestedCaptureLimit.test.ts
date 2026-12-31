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
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocumentBodyTree } from "../docx/documentParser";
import {
  getDocxSummary,
  getDocxVariables,
  parseDocx,
  parseDocxWithPreviewBudget,
} from "../docx/parser";
import {
  NESTED_CAPTURE_LIMIT,
  OUTERMOST_WEIGHT,
  standalonePreviewLedger,
} from "../docx/previewBudget";
import { createDocx, createEmptyDocx } from "../docx/rezip";
import * as shapeCaptures from "../docx/shapeAlternateContent";
import * as verbatimCapture from "../docx/verbatimCapture";
import { parseXml } from "../docx/xmlParser";

const OFFICE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NAMESPACES = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${OFFICE}"`;
const MESSAGE = "This document exceeds the limit for grouped drawings.";

/** What one element is charged, stated here rather than read. */
const ELEMENT_SCORE = 200;
/** The characters of a name or a namespace that are not counted. */
const UNCOUNTED = 128;
const LONG = "x".repeat(500);

/** What a group is charged, from markup spelled as the tests spell it. */
const charge = (pict: string, around: number): number => {
  const elements = pict.match(/<[a-z]/gu)?.length ?? 0;
  // An entity stands for one character.
  const characters = pict
    .replaceAll(/<[^>]*>/gu, "")
    .replaceAll(/&\w+;/gu, ".");
  let score = elements * ELEMENT_SCORE + characters.length;
  for (const [, name = "", value = ""] of pict.matchAll(
    / ([\w:]+)="([^"]*)"/gu,
  ))
    if (!/^(?:w14:|xmlns)/u.test(name)) score += Math.max(40, value.length);
  return Math.round(score * (around === 0 ? OUTERMOST_WEIGHT : around));
};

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
    score += charge(pict, around);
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

type Stories = Partial<
  Record<"body" | "header" | "footer" | "footnote" | "endnote", string>
>;

const packageOf = async ({
  body = "",
  header,
  footer,
  footnote,
  endnote,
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
  if (footer !== undefined)
    add("footer", "footer1", `<w:ftr ${NAMESPACES}>${footer}</w:ftr>`);
  for (const [kind, note] of [
    ["footnote", footnote],
    ["endnote", endnote],
  ] as const)
    if (note !== undefined)
      add(
        `${kind}s`,
        `${kind}s`,
        `<w:${kind}s ${NAMESPACES}><w:${kind} w:id="1">${note}</w:${kind}></w:${kind}s>`,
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
  const note = [
    footnote === undefined
      ? ""
      : paragraph(run('<w:footnoteReference w:id="1"/>')),
    endnote === undefined
      ? ""
      : paragraph(run('<w:endnoteReference w:id="1"/>')),
  ].join("");
  const section = `<w:sectPr>${header === undefined ? "" : '<w:headerReference w:type="default" r:id="rIdheader1"/>'}${footer === undefined ? "" : '<w:footerReference w:type="default" r:id="rIdfooter1"/>'}</w:sectPr>`;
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
const LONG_TEXT = "x".repeat(Math.ceil(NESTED_CAPTURE_LIMIT / 28));

describe("nested captured groups", () => {
  test("groups that do not nest are charged a twentieth", async () => {
    const groups = repeated(200, () => chain(1, "x".repeat(6000)));
    const bytes = await packageOf({ body: groups.xml });
    await open(bytes);
    await expectScore(bytes, groups.score);
  });

  test("an ordinary box in a group and an alternate content box around one add no nesting", async () => {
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
    const inner = chain(1, "Inner");
    const alternate = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr/><wps:txbx><w:txbxContent><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${inner.xml}</w:tc></w:tr></w:tbl>${paragraph(text("after"))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent>`;
    const pict = around.slice(
      around.indexOf("<w:pict>"),
      around.lastIndexOf("</w:pict>") + "</w:pict>".length,
    );
    await expectScore(
      await packageOf({ body: `${around}${paragraph(run(alternate))}` }),
      charge(pict, 0) + inner.score,
    );
  });

  test("a thousand ordinary groups open, and one far larger group does not", async () => {
    const ordinary = repeated(1000, () => chain(1, "An ordinary label"));
    expect(ordinary.score).toBe(97_000);
    const bytes = await packageOf({ body: ordinary.xml });
    await open(bytes);
    await expectScore(bytes, ordinary.score);
    const large = chain(1, "x").xml.replace(
      "<w:t>x</w:t>",
      "<w:br/>".repeat(250_000),
    );
    const over = await packageOf({ body: large });
    expect((await refusalOf(() => open(over))).limit).toBe("captured-drawings");
  });

  test("two thousand real plain groups fit", () => {
    // The highest score a plain group of a real document was measured at.
    const group = 17_000;
    expect(2000 * Math.round(group * OUTERMOST_WEIGHT)).toBeLessThan(
      NESTED_CAPTURE_LIMIT,
    );
  });

  test("many short attributes in a nested group are caught", async () => {
    const attributes = Array.from(
      { length: 5000 },
      (_, index) => ` a${index}="x"`,
    );
    const over = await packageOf({
      body: chain(8, "x").xml.replace("<w:t>", `<w:t${attributes.join("")}>`),
    });
    expect((await refusalOf(() => open(over))).limit).toBe("captured-drawings");
  });

  test.each([
    {
      name: "an empty cell",
      markup:
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc/></w:tr></w:tbl>",
      closing: ELEMENT_SCORE,
    },
    {
      name: "a cell that ends in another namespace's paragraph",
      markup:
        '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p xmlns:w="urn:example:w"/></w:tc></w:tr></w:tbl>',
      closing: ELEMENT_SCORE + 40,
    },
    {
      name: "deleted live text",
      markup:
        '<w:p><w:del w:id="1" w:author="A"><w:r><w:t>old</w:t></w:r></w:del></w:p>',
      closing: 0,
    },
  ])(
    "$name in a nested group opens at its score after a save",
    async ({ markup, closing }) => {
      const nested = chain(2, "Text");
      const at =
        nested.xml.lastIndexOf("<w:txbxContent>") + "<w:txbxContent>".length;
      let bytes = await packageOf({
        body: `${nested.xml.slice(0, at)}${markup}${nested.xml.slice(at)}`,
      });
      const outer = charge(
        `${nested.xml.slice(nested.xml.indexOf("<w:pict>"), at)}${markup}${nested.xml.slice(at, nested.xml.lastIndexOf("</w:pict>"))}</w:pict>`,
        0,
      );
      const innerStart = nested.xml.lastIndexOf("<w:pict>");
      const innerEnd = nested.xml.indexOf("</w:pict>");
      const inner = charge(
        `${nested.xml.slice(innerStart, at)}${markup}${nested.xml.slice(at, innerEnd)}</w:pict>`,
        1,
      );
      const score =
        outer + inner + Math.round(closing * OUTERMOST_WEIGHT) + closing;
      await expectScore(bytes, score);
      bytes = new Uint8Array(await createDocx(await openAtLimit(bytes, score)));
      await expectScore(bytes, score);
    },
  );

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
        allowed: NESTED_CAPTURE_LIMIT,
      });
      expect(refusal.observed).toBeGreaterThan(refusal.allowed);
    }
    expect(bytes).toEqual(before);
  });

  test("many small chains add up", async () => {
    const { score } = chain(8, "x");
    const count = Math.floor(NESTED_CAPTURE_LIMIT / score);
    const bodyOf = (chains: number) =>
      packageOf({ body: repeated(chains, () => chain(8, "x")).xml });
    await open(await bodyOf(count));
    const over = await bodyOf(count + 1);
    expect(await refusalOf(() => open(over))).toMatchObject({
      message: MESSAGE,
      limit: "captured-drawings",
    });
  });

  test("the body, headers, footers and notes share one sum, and packages do not", async () => {
    const stories = {
      body: chain(3, "Text"),
      header: chain(3, "Text"),
      footer: chain(3, "Text"),
      footnote: chain(3, "Text"),
      endnote: chain(3, "Text"),
    };
    const bytes = await packageOf({
      body: stories.body.xml,
      header: stories.header.xml,
      footer: stories.footer.xml,
      footnote: stories.footnote.xml,
      endnote: stories.endnote.xml,
    });
    const score = stories.body.score * Object.keys(stories).length;
    await expectScore(bytes, score);
    await expectScore(bytes, score);
  });

  test("paragraphs without ids give every route one answer, and saves that reopen", async () => {
    const packageWith = (paragraphs: number) =>
      packageOf({
        body: chain(8, "x").xml.replace(
          text("x"),
          `${text("x")}</w:p>${"<w:p/>".repeat(paragraphs)}<w:p>`,
        ),
      });
    const routes = [
      (bytes: Uint8Array<ArrayBuffer>) => open(bytes),
      async ({ buffer }: Uint8Array<ArrayBuffer>) =>
        (await openCanonicalDocxSession(buffer)).unwrap(),
      ({ buffer }: Uint8Array<ArrayBuffer>) =>
        FolioDocxReviewer.fromBuffer(buffer),
    ];
    const over = await packageWith(1000);
    const within = await packageWith(200);
    const saved = new Uint8Array(await createDocx(await open(within)));
    for (const route of routes) {
      expect((await refusalOf(() => route(over))).limit).toBe(
        "captured-drawings",
      );
      await route(within);
      await route(saved);
    }
  });

  test.each([
    { name: "an attribute value", attribute: `title="${LONG}"`, score: 500 },
    {
      name: "a namespace declared in the group",
      attribute: `xmlns:x="${LONG}"`,
      score: 40 + 500 - UNCOUNTED,
    },
    {
      name: "a namespace declared around the group",
      attribute: 'far:a="v"',
      score: 40 + 500 - UNCOUNTED + 40,
    },
    {
      name: "a space mode",
      attribute: `xml:space="${LONG}"`,
      score: 500 - UNCOUNTED,
    },
    {
      name: "a paragraph id",
      attribute: `w14:paraId="${LONG}"`,
      score: 500 - UNCOUNTED,
    },
    {
      name: "an attribute name",
      attribute: `${LONG}="v"`,
      score: 40 + 500 - UNCOUNTED,
    },
    {
      name: "a repeated id",
      attribute: 'w14:textId="1" same:textId="1"',
      score: 40,
    },
  ])("the length of $name counts", async ({ attribute, score }) => {
    const nested = chain(2, "Text");
    const inner = nested.xml.lastIndexOf(
      "<v:oval",
      nested.xml.indexOf("after"),
    );
    // Around the group, so that the group inherits what it uses.
    const body = `${nested.xml.slice(0, inner)}<v:oval ${attribute}${nested.xml.slice(inner + "<v:oval".length)}`;
    await expectScore(
      await packageOf({
        body: body.replace(
          "<w:p ",
          `<w:p xmlns:far="${LONG}" xmlns:same="http://schemas.microsoft.com/office/word/2010/wordml" `,
        ),
      }),
      nested.score + score + Math.round(score * OUTERMOST_WEIGHT),
    );
  });

  test("the length of an element name counts", async () => {
    const nested = chain(2, "Text");
    const at = nested.xml.lastIndexOf("<v:oval", nested.xml.indexOf("after"));
    const score = ELEMENT_SCORE + "v:".length + 500 - UNCOUNTED;
    await expectScore(
      await packageOf({
        body: `${nested.xml.slice(0, at)}<v:${LONG}/>${nested.xml.slice(at)}`,
      }),
      nested.score + score + Math.round(score * OUTERMOST_WEIGHT),
    );
  });

  test("a read of the variables or the summary keeps the limit", async () => {
    const { buffer } = await packageOf({ body: chain(8, LONG_TEXT).xml });
    for (const read of [getDocxVariables, getDocxSummary])
      expect(await refusalOf(() => read(buffer))).toMatchObject({
        message: MESSAGE,
        limit: "captured-drawings",
      });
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
    expect(score).toBeGreaterThan(NESTED_CAPTURE_LIMIT);
    expect(
      parseDocumentBodyTree({
        doc: parseXml(
          `<w:document ${NAMESPACES}><w:body>${xml}</w:body></w:document>`,
        ),
        styles: null,
        theme: null,
        numbering: null,
        rels: null,
        media: null,
        previews: standalonePreviewLedger(),
      }).content,
    ).toHaveLength(1);
  });
});
