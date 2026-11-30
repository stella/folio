/**
 * A paragraph the revision adds whole comes into the redline as the revised
 * paragraph's own runs: their run properties, hyphen elements, hidden text and
 * the run content clean text has no character for, and the mark's own run
 * properties. Hidden text and such run content in a retained paragraph are
 * added, removed and kept beside rewritten words as the revision has them.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "./ai-edits/headless";
import { generateRedlineDocx } from "./redline";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const PKG_REL_NS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const NUMBERING =
  '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>' +
  [0, 1, 2, 3]
    .map(
      (level) =>
        `<w:lvl w:ilvl="${String(level)}"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/>` +
        `<w:lvlText w:val="(%${String(level + 1)})"/>` +
        `<w:pPr><w:ind w:left="${String(720 * (level + 1))}" w:hanging="360"/></w:pPr></w:lvl>`,
    )
    .join("") +
  '</w:abstractNum><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>';

type Package = { body: string; footnote?: string; styles?: string };

const build = async ({
  body,
  footnote,
  styles = "",
}: Package): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="${CT}.styles+xml"/>` +
      `<Override PartName="/word/numbering.xml" ContentType="${CT}.numbering+xml"/>` +
      `<Override PartName="/word/footnotes.xml" ContentType="${CT}.footnotes+xml"/>` +
      "</Types>",
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_REL_NS}">` +
      `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_REL_NS}">` +
      `<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>` +
      `<Relationship Id="rId2" Type="${REL}/numbering" Target="numbering.xml"/>` +
      `<Relationship Id="rId3" Type="${REL}/footnotes" Target="footnotes.xml"/>` +
      "</Relationships>",
  );
  zip.set(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}">` +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:pPr><w:spacing w:after="240"/></w:pPr>' +
      '<w:rPr><w:lang w:val="cs-CZ"/></w:rPr></w:style>' +
      '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/>' +
      `<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>${styles}</w:styles>`,
  );
  zip.set(
    "word/numbering.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W_NS}">${NUMBERING}</w:numbering>`,
  );
  zip.set(
    "word/footnotes.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W_NS}">` +
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
      `<w:footnote w:id="1">${footnote ?? NOTE_FIRST}</w:footnote></w:footnotes>`,
  );
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${body}` +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>',
  );
  return (await zip.generate({ compression: "store" })).slice().buffer;
};

const LANG = '<w:rPr><w:lang w:val="en-GB"/></w:rPr>';
const run = (text: string, properties = LANG) =>
  `<w:r>${properties}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const hidden = (text: string) => run(text, "<w:rPr><w:vanish/></w:rPr>");
const paragraph = (content: string, properties = "") =>
  `<w:p>${properties === "" ? "" : `<w:pPr>${properties}</w:pPr>`}${content}</w:p>`;
const noteReference =
  '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
const NOTE_FIRST = paragraph(
  '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' +
    run(" The note stays."),
);

/** A numbered clause the revision adds, every run with its own properties. */
const ADDED_CLAUSE = paragraph(
  '<w:bookmarkStart w:id="7" w:name="_Ref7"/>' +
    `<w:r>${LANG}<w:lastRenderedPageBreak/><w:t>Each Obligor</w:t><w:noBreakHyphen/><w:t xml:space="preserve">Guarantor shall </w:t></w:r>` +
    run("deliver ", '<w:rPr><w:b/><w:lang w:val="en-GB"/></w:rPr>') +
    hidden("drafting note ") +
    `<w:proofErr w:type="spellStart"/>${run("Schedul")}<w:proofErr w:type="spellEnd"/>` +
    `<w:r>${LANG}<w:dayShort/></w:r>` +
    `<w:bookmarkEnd w:id="7"/>${run(".")}`,
  '<w:pStyle w:val="Clause"/><w:numPr><w:ilvl w:val="3"/><w:numId w:val="2"/></w:numPr>' +
    `<w:spacing w:after="120"/>${LANG}`,
);
const KEPT = paragraph(
  run("The kept clause stays."),
  '<w:pStyle w:val="Clause"/>',
);
const cell = (content: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (content: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/>' +
  `<w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(paragraph(run("Term")))}${cell(content)}</w:tr></w:tbl>`;

const partXml = async (buffer: ArrayBuffer, part: string): Promise<string> => {
  const entry = await (await ZipArchive.read(buffer)).entry(part);
  if (entry === undefined) throw new Error(`missing ${part}`);
  return entry.text();
};

/**
 * Each paragraph as what a reader sees and the package stores: text, hidden text,
 * hyphen and run elements, and the run properties around them.
 */
/** A run's start with its properties, a text, or a run element. */
const STREAM_ITEM =
  /<w:r(?=[\s>])[^>]*>(?:<w:rPr>((?:(?!<\/w:rPr>)[\s\S])*?)<\/w:rPr>)?|<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:(noBreakHyphen|softHyphen|dayShort)\b[^>]*\/>/gu;

const paragraphStream = (paragraphXml: string): string => {
  let shown = "";
  let current = "[]";
  for (const [item, properties, text, element] of paragraphXml
    .replaceAll(/<w:delText[^>]*>[^<]*<\/w:delText>/gu, "")
    .matchAll(STREAM_ITEM)) {
    if (!item.startsWith("<w:r")) {
      shown += text ?? `{${String(element)}}`;
      continue;
    }
    // Each run states its own properties, none included; runs alike in
    // properties read the same split or merged.
    const stated = `[${(properties ?? "").replaceAll(/<w:(?:ins|del)\b[^>]*\/>/gu, "")}]`;
    if (stated === current) continue;
    current = stated;
    shown += stated;
  }
  return shown.replace(/(?:\[[^\]]*\])+$/u, "");
};

const paragraphStreams = (xml: string): string[] =>
  [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)]
    .map(([match]) => paragraphStream(match))
    .filter((stream) => stream.replaceAll(/\[[^\]]*\]/gu, "") !== "");

const roundTrip = async (base: Package, revised: Package, part: string) => {
  const baseBuffer = await build(base);
  const revisedBuffer = await build(revised);
  const result = await generateRedlineDocx(baseBuffer, revisedBuffer, {
    timestamp: "2026-01-01T00:00:00Z",
  });
  const accepting = await FolioDocxReviewer.fromBuffer(result.buffer);
  accepting.acceptAll();
  const rejecting = await FolioDocxReviewer.fromBuffer(result.buffer);
  rejecting.rejectAll();
  return {
    result,
    redline: await partXml(result.buffer, part),
    accepted: paragraphStreams(await partXml(await accepting.toBuffer(), part)),
    rejected: paragraphStreams(await partXml(await rejecting.toBuffer(), part)),
    revised: paragraphStreams(await partXml(revisedBuffer, part)),
    base: paragraphStreams(await partXml(baseBuffer, part)),
  };
};

describe("a paragraph the revision adds whole", () => {
  test.each([
    ["in the body", (added: string) => KEPT + added + KEPT, true],
    // Last in its cell, it takes over the cell's mark, which stays.
    ["in a table cell", (added: string) => table(KEPT + added) + KEPT, false],
  ])("keeps its own runs %s", async (_label, wrap, marksInserted) => {
    const trip = await roundTrip(
      { body: wrap("") },
      { body: wrap(ADDED_CLAUSE) },
      "word/document.xml",
    );
    expect(trip.result.verification).toEqual({ status: "verified" });
    expect(trip.redline).not.toContain("‑");
    expect(trip.redline).toContain("<w:noBreakHyphen/>");
    expect(trip.redline).toContain("<w:dayShort/>");
    expect(trip.redline).toContain("drafting note");
    expect(trip.redline).not.toContain("folio:resolutionJoins");
    // An inserted mark keeps the language the list number is shown in.
    if (marksInserted)
      expect(trip.redline).toMatch(
        /<w:numId w:val="2"\/><\/w:numPr><w:spacing w:after="120"\/><w:rPr><w:ins\b[^>]*\/><w:lang w:val="en-GB"\/><\/w:rPr>/u,
      );
    expect(trip.accepted).toEqual(trip.revised);
    expect(trip.rejected).toEqual(trip.base);
  });

  test("keeps its own runs in a note", async () => {
    const trip = await roundTrip(
      { body: paragraph(run("Body") + noteReference) },
      {
        body: paragraph(run("Body") + noteReference),
        footnote: NOTE_FIRST + ADDED_CLAUSE,
      },
      "word/footnotes.xml",
    );
    expect(trip.result.verification).toEqual({ status: "verified" });
    expect(trip.redline).toContain("<w:noBreakHyphen/>");
    expect(trip.accepted).toEqual(trip.revised);
    expect(trip.rejected).toEqual(trip.base);
  });

  test("holding a note reference still gets its hidden text and run content", async () => {
    const added = paragraph(
      run("New words ") +
        hidden("drafting note ") +
        `<w:r>${LANG}<w:dayShort/></w:r>` +
        run("more") +
        noteReference +
        run("."),
    );
    const trip = await roundTrip(
      { body: KEPT },
      { body: KEPT + added },
      "word/document.xml",
    );
    expect(trip.result.verification).toEqual({ status: "verified" });
    expect(trip.accepted).toEqual(trip.revised);
    expect(trip.rejected).toEqual(trip.base);
  });

  test("refers to its character style by the id the import gives it", async () => {
    // Both packages define `Term`, differently: the revised one is imported
    // under a new id, which the added runs must name.
    const term = (properties: string) =>
      `<w:style w:type="character" w:styleId="Term"><w:name w:val="Term"/><w:rPr>${properties}</w:rPr></w:style>`;
    const termRun = (text: string) =>
      run(text, '<w:rPr><w:rStyle w:val="Term"/></w:rPr>');
    const kept = paragraph(termRun("Kept"));
    const trip = await roundTrip(
      { body: KEPT + kept, styles: term("<w:b/>") },
      {
        body: KEPT + paragraph(termRun("Defined ") + run("words.")) + kept,
        styles: term("<w:i/>"),
      },
      "word/document.xml",
    );
    expect(trip.result.verification).toEqual({ status: "verified" });
    const added =
      /<w:p\b(?:(?!<\/w:p>)[\s\S])*Defined (?:(?!<\/w:p>)[\s\S])*<\/w:p>/u.exec(
        trip.redline,
      )?.[0];
    const styleId = /<w:rStyle w:val="([^"]+)"\/>/u.exec(added ?? "")?.[1];
    expect(styleId).toBeDefined();
    expect(styleId).not.toBe("Term");
  });
});

describe("a retained paragraph", () => {
  const clause = (before: string, middle: string, after: string) =>
    paragraph(run(before) + middle + run(after), '<w:pStyle w:val="Clause"/>');
  test.each([
    [
      "words rewritten across hidden text",
      clause("Alpha beta ", hidden("secret "), "gamma delta."),
      clause("Alpha omega ", hidden("secret "), "sigma delta."),
    ],
    [
      "words rewritten right after hidden text",
      clause("Alpha beta ", hidden("secret "), "gamma delta."),
      clause("Alpha beta ", hidden("secret "), "kappa delta."),
    ],
    [
      "hidden text added",
      clause("Alpha beta ", "", "gamma."),
      clause("Alpha beta ", hidden("secret "), "gamma."),
    ],
    [
      "hidden text removed",
      clause("Alpha beta ", hidden("secret "), "gamma."),
      clause("Alpha beta ", "", "gamma."),
    ],
    [
      "hidden text changed",
      clause("Alpha beta ", hidden("secret "), "gamma."),
      clause("Alpha beta ", hidden("other "), "gamma."),
    ],
    [
      "words rewritten across a run element with no text",
      clause("Alpha beta ", `<w:r>${LANG}<w:dayShort/></w:r>`, "gamma delta."),
      clause("Alpha omega ", `<w:r>${LANG}<w:dayShort/></w:r>`, "sigma delta."),
    ],
  ])("resolves to each version: %s", async (_label, base, revised) => {
    const trip = await roundTrip(
      { body: KEPT + base },
      { body: KEPT + revised },
      "word/document.xml",
    );
    expect(trip.result.verification).toEqual({ status: "verified" });
    expect(trip.accepted).toEqual(trip.revised);
    expect(trip.rejected).toEqual(trip.base);
  });
});
