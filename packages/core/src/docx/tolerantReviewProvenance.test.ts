/**
 * Review provenance is advisory metadata in an ignorable namespace. A value
 * the reader cannot read (another version, an unknown field, a malformed
 * value) is dropped with a warning; the document opens and its revisions are
 * read, resolved and rejected as they are.
 */

import { describe, expect, test } from "bun:test";

import { escapeXmlAttribute } from "@stll/docx-core";
import { PARSE_WARNING_CODES } from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { parseDocx } from "./parser";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { createEmptyDocx } from "./rezip";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";

const attribute = (value: string) => escapeXmlAttribute(value);
const envelope = (value: unknown) => attribute(JSON.stringify(value));
const JOINS = { before: 0, after: 0, remove: 0 };

/** Provenance values an older or newer folio, or a damaged file, may carry. */
const UNREADABLE = {
  "a later version": envelope({ version: 3, value: JOINS }),
  "an unknown envelope field": envelope({
    version: 1,
    value: JOINS,
    extra: true,
  }),
  "an unknown value field": envelope({
    version: 1,
    value: { ...JOINS, extra: 1 },
  }),
  "a value of the wrong shape": envelope({ version: 1, value: "joins" }),
  "text that is not JSON": attribute("{not json"),
} as const;

/** A paragraph "ab" with "X" inserted between, the insertion carrying `markup`. */
const packageWith = async (insertionAttributes: string, runChange = "") => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:mc="${MC}" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}" mc:Ignorable="folio"><w:body><w:p><w:r><w:t>a</w:t></w:r><w:ins w:id="1" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"${insertionAttributes}><w:r>${runChange}<w:t>X</w:t></w:r></w:ins><w:r><w:t>b</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
  );
  return zip.generate({ compression: "store" });
};

const outcome = async (bytes: Uint8Array) => {
  const document = await parseDocx(bytes.slice().buffer, {
    preloadFonts: false,
  });
  const resolved = async (decision: "accept" | "reject") => {
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
    if (decision === "accept") reviewer.acceptAll();
    else reviewer.rejectAll();
    return reviewer.getContent().map(({ text }) => text);
  };
  return {
    dropped: (document.parseWarnings ?? []).filter(
      ({ code }) => code === PARSE_WARNING_CODES.reviewProvenanceDropped,
    ).length,
    accepted: await resolved("accept"),
    rejected: await resolved("reject"),
  };
};

/** An insertion whose joins wait for a change the story does not hold. */
const NAMING_NOBODY = `<w:p><w:r><w:t>a</w:t></w:r><w:ins w:id="1" w:author="Reviewer" folio:resolutionJoins="${envelope({ version: 2, value: { ...JOINS, deferredRemove: [{ depth: 0, blockers: [77] }] } })}"><w:r><w:t>X</w:t></w:r></w:ins></w:p>`;
const TEXT_BOX = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${NAMING_NOBODY}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`;

test("joins naming nobody are reported wherever they stand", async () => {
  for (const [part, root, body] of [
    [
      "word/document.xml",
      "document",
      `<w:body>${NAMING_NOBODY}<w:sectPr/></w:body>`,
    ],
    [
      "word/document.xml",
      "document",
      `<w:body>${TEXT_BOX}<w:sectPr/></w:body>`,
    ],
    ["word/header9.xml", "hdr", NAMING_NOBODY],
    ["word/footer9.xml", "ftr", NAMING_NOBODY],
  ] as const) {
    const zip = await ZipArchive.read(await createEmptyDocx());
    zip.set(
      part,
      `<w:${root} xmlns:w="${W}" xmlns:mc="${MC}" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}" mc:Ignorable="folio">${body}</w:${root}>`,
    );
    if (part !== "word/document.xml") {
      const kind = root === "hdr" ? "header" : "footer";
      const rels = "word/_rels/document.xml.rels";
      const types = "[Content_Types].xml";
      const edited = async (name: string, end: string, added: string) => {
        const xml = (await zip.entry(name)?.text()) ?? "";
        zip.set(name, xml.replace(end, `${added}${end}`));
      };
      await edited(
        rels,
        "</Relationships>",
        `<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${kind}9.xml"/>`,
      );
      await edited(
        types,
        "</Types>",
        `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`,
      );
      zip.set(
        "word/document.xml",
        `<w:document xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p/><w:sectPr><w:${kind}Reference w:type="default" r:id="rId99"/></w:sectPr></w:body></w:document>`,
      );
    }
    const document = await parseDocx(
      new Uint8Array(await zip.generate({ compression: "store" })).slice()
        .buffer,
      { preloadFonts: false },
    );
    expect(
      (document.parseWarnings ?? []).filter(
        ({ code }) => code === PARSE_WARNING_CODES.reviewProvenanceDropped,
      ).length,
    ).toBe(1);
  }
});

describe("unreadable review provenance", () => {
  for (const [kind, value] of Object.entries(UNREADABLE)) {
    test(`resolution joins with ${kind} are dropped and the revision kept`, async () => {
      expect(
        await outcome(await packageWith(` folio:resolutionJoins="${value}"`)),
      ).toEqual({ dropped: 1, accepted: ["aXb"], rejected: ["ab"] });
    });

    test(`a split piece with ${kind} is dropped and the revision kept`, async () => {
      expect(
        await outcome(
          await packageWith(` folio:splitResolutionJoins="${value}"`),
        ),
      ).toEqual({ dropped: 1, accepted: ["aXb"], rejected: ["ab"] });
    });

    test(`run property boundary joins with ${kind} are dropped and the change kept`, async () => {
      const runChange = `<w:rPr><w:b/><w:rPrChange w:id="2" w:author="Reviewer" w:date="2026-01-01T00:00:00Z" folio:boundaryJoins="${value}"><w:rPr/></w:rPrChange></w:rPr>`;
      expect(await outcome(await packageWith("", runChange))).toEqual({
        dropped: 1,
        accepted: ["aXb"],
        rejected: ["ab"],
      });
    });
  }

  test("readable provenance reports nothing", async () => {
    expect(
      await outcome(
        await packageWith(
          ` folio:resolutionJoins="${envelope({ version: 1, value: JOINS })}"`,
        ),
      ),
    ).toEqual({ dropped: 0, accepted: ["aXb"], rejected: ["ab"] });
  });
});
