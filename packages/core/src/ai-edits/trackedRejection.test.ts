/**
 * Rejecting another author's change as a tracked change: the change is
 * resolved and a new change by the rejecting author reverses it. Accepting
 * everything gives the rejected document; rejecting the new change gives the
 * document with the original change accepted.
 */
import { describe, expect, test } from "bun:test";

import { listDocxPackageIssues } from "@stll/docx-core";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  planCounterRevisions,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { textRun } from "../__tests__/operationBatchDocuments";
import { parseDocx } from "../docx/parser";
import { RELATIONSHIP_TYPES } from "../docx/relsParser";
import { createDocx } from "../docx/rezip";
import { unzipDocx } from "../docx/unzip";
import type { Document, Paragraph, ParagraphContent } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const OTHER = "Other Author";
const REVIEWER = "Reviewing Author";
const DATE = "2026-01-02T03:04:05Z";

type ParagraphInput = Omit<Paragraph, "type">;

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const PART = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const xmlRun = (text: string): string =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

const xmlInsertion = (id: number, text: string): string =>
  `<w:ins w:id="${String(id)}" w:author="${OTHER}" w:date="${DATE}">${xmlRun(text)}</w:ins>`;

/** A package from body XML, with a numbering part when one is given. */
const rawDocx = async (
  body: string,
  numbering?: string,
): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="${PART}.document.main+xml"/>` +
      (numbering === undefined
        ? ""
        : `<Override PartName="/word/numbering.xml" ContentType="${PART}.numbering+xml"/>`) +
      `</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/></Relationships>`,
  );
  if (numbering !== undefined) {
    zip.set(
      "word/_rels/document.xml.rels",
      `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rIdN" Type="${RELATIONSHIP_TYPES.numbering}" Target="numbering.xml"/></Relationships>`,
    );
    zip.set(
      "word/numbering.xml",
      `${XML_HEAD}<w:numbering xmlns:w="${W}">${numbering}</w:numbering>`,
    );
  }
  zip.set(
    "word/document.xml",
    `${XML_HEAD}<w:document xmlns:w="${W}"><w:body>${body}` +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
  );
  const bytes = await zip.generate({ compression: "store" });
  return bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  );
};

const docxOf = (
  paragraphs: readonly ParagraphInput[],
  {
    comments,
    ...extra
  }: Partial<Omit<Document["package"], "document">> & {
    comments?: Document["package"]["document"]["comments"];
  } = {},
): Promise<ArrayBuffer> =>
  createDocx({
    package: {
      document: {
        content: paragraphs.map((paragraph) => ({
          type: "paragraph" as const,
          ...paragraph,
        })),
        ...(comments === undefined ? {} : { comments }),
      },
      ...extra,
    },
  });

const open = (buffer: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(buffer, {
    author: REVIEWER,
    session: "canonical",
  });

const textOf = (content: readonly ParagraphContent[]): string =>
  content
    .map((item): string => {
      switch (item.type) {
        case "run":
          return item.content
            .map((part) => (part.type === "text" ? part.text : ""))
            .join("");
        case "insertion":
        case "deletion":
        case "moveFrom":
        case "moveTo":
          return textOf(item.content);
        case "hyperlink":
          return textOf(item.children);
        default:
          return "";
      }
    })
    .join("");

const paragraphTexts = (document: Document): string[] =>
  document.package.document.content.flatMap((block) =>
    block.type === "paragraph" ? [textOf(block.content)] : [],
  );

const boldOf = (document: Document): (boolean | undefined)[] =>
  document.package.document.content.flatMap((block) =>
    block.type === "paragraph"
      ? block.content.flatMap((item) =>
          item.type === "run" ? [item.formatting?.bold] : [],
        )
      : [],
  );

/** Reject every change of `author` on a reopened copy, untracked. */
const rejectBy = async (buffer: ArrayBuffer, author: string) => {
  const reviewer = await open(buffer);
  for (const { id } of reviewer.getChanges({ author }))
    reviewer.rejectChange(id);
  return reviewer;
};

/** The three readings a tracked rejection must keep. */
const expectReversal = async ({
  source,
  rejected,
}: {
  source: ArrayBuffer;
  rejected: ArrayBuffer;
}) => {
  const direct = await open(source);
  for (const { id } of direct.getChanges({ author: OTHER }))
    direct.rejectChange(id);
  const accepted = await open(source);
  for (const { id } of accepted.getChanges({ author: OTHER }))
    accepted.acceptChange(id);
  const reopened = await open(rejected);
  expect(reopened.getChanges({ author: OTHER })).toEqual([]);
  // Accepting everything gives what the direct rejection gives.
  expect(paragraphTexts(reopened.toResolvedDocument("accept"))).toEqual(
    paragraphTexts(direct.toResolvedDocument("accept")),
  );
  // Rejecting the reversal gives the original change accepted.
  const undone = await rejectBy(rejected, REVIEWER);
  expect(undone.getChanges()).toEqual([]);
  expect(paragraphTexts(undone.toResolvedDocument("accept"))).toEqual(
    paragraphTexts(accepted.toResolvedDocument("accept")),
  );
  return { reopened, direct, accepted, undone };
};

const trackedReject = async (source: ArrayBuffer, id?: number) => {
  const reviewer = await open(source);
  if (id === undefined) reviewer.rejectAll({ mode: "tracked", date: DATE });
  else
    expect(reviewer.rejectChange(id, { mode: "tracked", date: DATE })).toBe(
      true,
    );
  const saved = await reviewer.toBuffer();
  expect(await listDocxPackageIssues(saved)).toEqual([]);
  return saved;
};

describe("tracked rejection", () => {
  test("an insertion becomes the reviewer's deletion", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          textRun("Keep "),
          {
            type: "insertion",
            info: { id: 11, author: OTHER, date: DATE },
            content: [textRun("added ")],
          },
          textRun("end"),
        ],
      },
    ]);
    const rejected = await trackedReject(source, 11);
    const xml = (await unzipDocx(rejected)).documentXml ?? "";
    expect(xml).toMatch(
      /<w:del w:id="\d+" w:author="Reviewing Author" w:date="2026-01-02T03:04:05Z"><w:r><w:delText xml:space="preserve">added <\/w:delText><\/w:r><\/w:del>/u,
    );
    expect(xml).not.toContain("<w:ins ");
    const { reopened } = await expectReversal({ source, rejected });
    expect(
      reopened.getChanges().map(({ type, author }) => [type, author]),
    ).toEqual([["deletion", REVIEWER]]);
  });

  test("a deletion comes back as the reviewer's insertion", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          textRun("Keep "),
          {
            type: "deletion",
            info: { id: 12, author: OTHER, date: DATE },
            content: [textRun("removed ")],
          },
          textRun("end"),
        ],
      },
    ]);
    const rejected = await trackedReject(source, 12);
    const xml = (await unzipDocx(rejected)).documentXml ?? "";
    expect(xml).toMatch(
      /<w:ins w:id="\d+" w:author="Reviewing Author" w:date="2026-01-02T03:04:05Z"><w:r><w:t xml:space="preserve">removed <\/w:t><\/w:r><\/w:ins>/u,
    );
    await expectReversal({ source, rejected });
  });

  test("an inserted paragraph mark becomes a deleted one, and back", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [textRun("First")],
        pPrMark: { kind: "ins", info: { id: 21, author: OTHER, date: DATE } },
      },
      {
        paraId: "10000002",
        content: [textRun("Second")],
        pPrMark: { kind: "del", info: { id: 22, author: OTHER, date: DATE } },
      },
      { paraId: "10000003", content: [textRun("Third")] },
    ]);
    const rejected = await trackedReject(source);
    const xml = (await unzipDocx(rejected)).documentXml ?? "";
    expect(xml).toMatch(
      /<w:pPr><w:rPr><w:del w:id="\d+" w:author="Reviewing Author"[^>]*\/><\/w:rPr><\/w:pPr><w:r><w:t>First/u,
    );
    expect(xml).toMatch(
      /<w:pPr><w:rPr><w:ins w:id="\d+" w:author="Reviewing Author"[^>]*\/><\/w:rPr><\/w:pPr><w:r><w:t>Second/u,
    );
    const { reopened } = await expectReversal({ source, rejected });
    // The paragraphs stay split until the reversal is accepted.
    expect(paragraphTexts(reopened.toDocument())).toEqual([
      "First",
      "Second",
      "Third",
    ]);
  });

  test("a run formatting change records the old formatting as the reviewer's", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          {
            type: "run",
            formatting: { bold: true },
            propertyChanges: [
              {
                type: "runPropertyChange",
                info: { id: 31, author: OTHER, date: DATE },
                previousFormatting: {},
              },
            ],
            content: [{ type: "text", text: "Bolded" }],
          },
        ],
      },
    ]);
    const rejected = await trackedReject(source, 31);
    const xml = (await unzipDocx(rejected)).documentXml ?? "";
    expect(xml).toMatch(
      /<w:rPr><w:rPrChange w:id="\d+" w:author="Reviewing Author"[^>]*><w:rPr><w:b\/><\/w:rPr><\/w:rPrChange><\/w:rPr>/u,
    );
    const { reopened, undone } = await expectReversal({ source, rejected });
    expect(boldOf(reopened.toResolvedDocument("accept"))).toEqual([undefined]);
    expect(boldOf(undone.toResolvedDocument("accept"))).toEqual([true]);
  });

  test("a paragraph formatting change records the old properties as the reviewer's", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        formatting: { alignment: "center" },
        propertyChanges: [
          {
            type: "paragraphPropertyChange",
            info: { id: 41, author: OTHER, date: DATE },
            previousFormatting: { alignment: "left" },
          },
        ],
        content: [textRun("Centered")],
      },
    ]);
    const rejected = await trackedReject(source, 41);
    const alignment = (document: Document) =>
      document.package.document.content.flatMap((block) =>
        block.type === "paragraph" ? [block.formatting?.alignment] : [],
      );
    const reopened = await open(rejected);
    expect(reopened.getChanges().map(({ author }) => author)).toEqual([
      REVIEWER,
    ]);
    expect(alignment(reopened.toResolvedDocument("accept"))).toEqual(["left"]);
    const undone = await rejectBy(rejected, REVIEWER);
    expect(alignment(undone.toResolvedDocument("accept"))).toEqual(["center"]);
  });

  test("a footnote's change is reversed in its own story", async () => {
    const source = await docxOf(
      [
        {
          paraId: "10000001",
          content: [
            textRun("Body"),
            {
              type: "run",
              content: [{ type: "footnoteRef", id: 1 }],
            },
          ],
        },
      ],
      {
        footnotes: [
          {
            type: "footnote",
            id: 1,
            content: [
              {
                type: "paragraph",
                paraId: "20000001",
                content: [
                  textRun("Note "),
                  {
                    type: "insertion",
                    info: { id: 51, author: OTHER, date: DATE },
                    content: [textRun("added")],
                  },
                ],
              },
            ],
          },
        ],
      },
    );
    const rejected = await trackedReject(source);
    const footnotes = (await unzipDocx(rejected)).footnotesXml ?? "";
    expect(footnotes).toMatch(
      /<w:del w:id="\d+" w:author="Reviewing Author"[^>]*><w:r><w:delText>added<\/w:delText><\/w:r><\/w:del>/u,
    );
    expect(footnotes).not.toContain(OTHER);
  });

  test("a comment anchored on the change stays anchored", async () => {
    const source = await docxOf(
      [
        {
          paraId: "10000001",
          content: [
            {
              type: "insertion",
              info: { id: 61, author: OTHER, date: DATE },
              content: [
                { type: "commentRangeStart", id: 0 },
                textRun("noted"),
                { type: "commentRangeEnd", id: 0 },
              ],
            },
          ],
        },
      ],
      {
        comments: [
          {
            id: 0,
            author: OTHER,
            content: [{ type: "paragraph", content: [textRun("A remark")] }],
          },
        ],
      },
    );
    const reviewer = await open(source);
    const before = reviewer
      .getComments()
      .map(({ anchoredText }) => anchoredText);
    expect(before).toEqual(["noted"]);
    expect(reviewer.rejectChange(61, { mode: "tracked" })).toBe(true);
    const reopened = await open(await reviewer.toBuffer());
    expect(
      reopened.getComments().map(({ anchoredText }) => anchoredText),
    ).toEqual(before);
  });

  test("a change by the reviewer's own author is rejected outright", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          textRun("Keep"),
          {
            type: "insertion",
            info: { id: 71, author: REVIEWER, date: DATE },
            content: [textRun(" own")],
          },
        ],
      },
    ]);
    const rejected = await trackedReject(source, 71);
    const reopened = await open(rejected);
    expect(reopened.getChanges()).toEqual([]);
    expect(paragraphTexts(reopened.toDocument())).toEqual(["Keep"]);
  });

  test("a deletion inside another author's insertion is refused", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          {
            type: "insertion",
            info: { id: 81, author: OTHER, date: DATE },
            content: [
              textRun("in "),
              {
                type: "deletion",
                info: { id: 82, author: "Third Author", date: DATE },
                content: [textRun("out")],
              },
            ],
          },
        ],
      },
    ]);
    const reviewer = await open(source);
    expect(() => reviewer.rejectChange(81, { mode: "tracked" })).toThrow(
      /holds another tracked change/u,
    );
    expect(() => reviewer.rejectAll({ mode: "tracked" })).toThrow(
      /tracked change/u,
    );
    expect(reviewer.getChanges()).toHaveLength(2);
  });

  test("a move is reversed at both ends and its range markers go", async () => {
    const marker = { author: OTHER, date: DATE, name: "move1" };
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          textRun("Start "),
          { type: "moveFromRangeStart", id: 1, ...marker },
          {
            type: "moveFrom",
            info: { id: 111, author: OTHER, date: DATE },
            content: [textRun("moved")],
          },
          { type: "moveFromRangeEnd", id: 1 },
        ],
      },
      {
        paraId: "10000002",
        content: [
          textRun("End "),
          { type: "moveToRangeStart", id: 2, ...marker },
          {
            type: "moveTo",
            info: { id: 112, author: OTHER, date: DATE },
            content: [textRun("moved")],
          },
          { type: "moveToRangeEnd", id: 2 },
        ],
      },
    ]);
    const rejected = await trackedReject(source);
    const xml = (await unzipDocx(rejected)).documentXml ?? "";
    expect(xml).not.toMatch(/<w:move(From|To)/u);
    expect(xml).toMatch(
      /<w:ins w:id="\d+" w:author="Reviewing Author"[^>]*><w:r><w:t>moved<\/w:t><\/w:r><\/w:ins>/u,
    );
    expect(xml).toMatch(
      /<w:del w:id="\d+" w:author="Reviewing Author"[^>]*><w:r><w:delText>moved<\/w:delText><\/w:r><\/w:del>/u,
    );
    await expectReversal({ source, rejected });
  });

  test("a paragraph mark's formatting change is reversed", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        formatting: { runProperties: { bold: true } },
        markPropertyChange: {
          type: "paragraphMarkPropertyChange",
          info: { id: 121, author: OTHER, date: DATE },
          previousFormatting: {},
        },
        content: [textRun("Marked")],
      },
    ]);
    const rejected = await trackedReject(source, 121);
    const reopened = await open(rejected);
    expect(reopened.getChanges().map(({ author }) => author)).toEqual([
      REVIEWER,
    ]);
    const markBold = (document: Document) =>
      document.package.document.content.flatMap((block) =>
        block.type === "paragraph"
          ? [block.formatting?.runProperties?.bold ?? false]
          : [],
      );
    expect(markBold(reopened.toResolvedDocument("accept"))).toEqual([false]);
    const undone = await rejectBy(rejected, REVIEWER);
    expect(markBold(undone.toResolvedDocument("accept"))).toEqual([true]);
  });

  test("a table row insertion is refused, leaving the document as it was", async () => {
    const source = await createDocx({
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  structuralChange: {
                    type: "tableRowInsertion",
                    info: { id: 131, author: OTHER, date: DATE },
                  },
                  cells: [
                    {
                      type: "tableCell",
                      content: [
                        {
                          type: "paragraph",
                          paraId: "10000001",
                          content: [
                            {
                              type: "insertion",
                              info: { id: 132, author: OTHER, date: DATE },
                              content: [textRun("Cell")],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
            { type: "paragraph", paraId: "10000002", content: [] },
          ],
        },
      },
    });
    const reviewer = await open(source);
    const before = reviewer.getChanges();
    expect(() => reviewer.rejectAll({ mode: "tracked" })).toThrow(
      /no tracked reversal/u,
    );
    expect(reviewer.getChanges()).toEqual(before);
  });

  test("a reversal takes no id a comment or a move range holds", async () => {
    const marker = { author: OTHER, date: DATE, name: "move2" };
    const source = await docxOf(
      [
        {
          paraId: "10000001",
          content: [
            { type: "commentRangeStart", id: 1 },
            textRun("Noted "),
            { type: "commentRangeEnd", id: 1 },
            {
              type: "insertion",
              info: { id: 11, author: OTHER, date: DATE },
              content: [textRun("added")],
            },
          ],
        },
        {
          paraId: "10000002",
          content: [
            { type: "moveFromRangeStart", id: 2, ...marker },
            {
              type: "moveFrom",
              info: { id: 12, author: OTHER, date: DATE },
              content: [textRun("away")],
            },
            { type: "moveFromRangeEnd", id: 2 },
          ],
        },
        {
          paraId: "10000003",
          content: [
            { type: "moveToRangeStart", id: 3, ...marker },
            {
              type: "moveTo",
              info: { id: 13, author: OTHER, date: DATE },
              content: [textRun("away")],
            },
            { type: "moveToRangeEnd", id: 3 },
          ],
        },
      ],
      {
        comments: [
          {
            id: 1,
            author: OTHER,
            content: [{ type: "paragraph", content: [textRun("A remark")] }],
          },
        ],
      },
    );
    const reviewer = await open(source);
    expect(reviewer.rejectChange(11, { mode: "tracked" })).toBe(true);
    const created = reviewer
      .getChanges({ author: REVIEWER })
      .map(({ id }) => id);
    expect(created).toHaveLength(1);
    expect([1, 2, 3, 11, 12, 13]).not.toContain(created[0]);
  });

  test("a move with an end not being rejected is refused", async () => {
    const marker = { author: OTHER, date: DATE, name: "move1" };
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          { type: "moveFromRangeStart", id: 1, ...marker },
          {
            type: "moveFrom",
            info: { id: 111, author: OTHER, date: DATE },
            content: [textRun("moved")],
          },
          { type: "moveFromRangeEnd", id: 1 },
          textRun(" kept "),
          {
            type: "moveToRangeStart",
            id: 3,
            author: OTHER,
            date: DATE,
            name: "move9",
          },
          {
            type: "moveTo",
            info: { id: 121, author: OTHER, date: "2026-01-03T00:00:00Z" },
            content: [textRun("other")],
          },
          { type: "moveToRangeEnd", id: 3 },
        ],
      },
      {
        paraId: "10000002",
        content: [
          textRun("End "),
          { type: "moveToRangeStart", id: 2, ...marker },
          {
            type: "moveTo",
            info: { id: 112, author: OTHER, date: DATE },
            content: [textRun("moved")],
          },
          { type: "moveToRangeEnd", id: 2 },
          {
            type: "moveFromRangeStart",
            id: 4,
            author: OTHER,
            date: DATE,
            name: "move9",
          },
          {
            type: "moveFrom",
            info: { id: 122, author: OTHER, date: "2026-01-03T00:00:00Z" },
            content: [textRun("other")],
          },
          { type: "moveFromRangeEnd", id: 4 },
        ],
      },
    ]);
    // Rejecting one move leaves the other move in the paragraph whole.
    const single = await open(source);
    expect(single.rejectChanges([121, 122], { mode: "tracked" })).toBe(true);
    const saved = await single.toBuffer();
    expect(await listDocxPackageIssues(saved)).toEqual([]);
    const xml = (await unzipDocx(saved)).documentXml ?? "";
    expect(xml).toMatch(/<w:moveFromRangeStart w:id="1"/u);
    expect(xml).toMatch(/<w:moveToRangeStart w:id="2"/u);
    expect(xml).not.toMatch(/<w:move(To|From)RangeStart w:id="[34]"/u);
    // One end of a move alone is refused, changing nothing.
    const partial = await open(source);
    const before = partial.getChanges();
    expect(() => partial.rejectChange(111, { mode: "tracked" })).toThrow(
      /reject both ends together/u,
    );
    expect(partial.getChanges()).toEqual(before);
    // Both ends named together are reversed in one step.
    const both = await open(source);
    expect(both.rejectChanges([111, 112], { mode: "tracked" })).toBe(true);
    const bothSaved = await both.toBuffer();
    expect(await listDocxPackageIssues(bothSaved)).toEqual([]);
    const bothXml = (await unzipDocx(bothSaved)).documentXml ?? "";
    expect(bothXml).not.toMatch(/<w:move(From|To)RangeStart w:id="[12]"/u);
    expect(bothXml).toMatch(/<w:moveToRangeStart w:id="3"/u);
    expect(both.getChanges({ author: OTHER }).map(({ text }) => text)).toEqual([
      "other",
      "other",
    ]);
  });

  test("a move no range pairs is refused", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          textRun("Keep "),
          {
            type: "moveFrom",
            info: { id: 131, author: OTHER, date: DATE },
            content: [textRun("loose")],
          },
        ],
      },
    ]);
    const reviewer = await open(source);
    const before = reviewer.getChanges();
    expect(before.map(({ id }) => id)).toContain(131);
    expect(() => reviewer.rejectChange(131, { mode: "tracked" })).toThrow(
      /no move range naming its other end/u,
    );
    expect(reviewer.getChanges()).toEqual(before);
  });

  test("the planner refuses a proposal", async () => {
    const document = await parseDocx(
      await docxOf([
        {
          paraId: "10000001",
          content: [
            {
              type: "insertion",
              info: { id: 133, author: OTHER, date: DATE },
              content: [textRun("proposed")],
            },
          ],
        },
      ]),
    );
    // The model a suggestion leaves: the insertion names its proposal.
    const [paragraph] = document.package.document.content;
    const [inserted] = paragraph?.type === "paragraph" ? paragraph.content : [];
    if (inserted?.type !== "insertion") throw new Error("no insertion");
    inserted.info.suggestionId = "proposal-1";
    const plan = planCounterRevisions({
      document,
      targets: [{ story: OP_STORIES.MAIN, revisionIds: new Set([133]) }],
      stamp: { author: REVIEWER, date: DATE },
    });
    expect(plan.isErr() && plan.error.message).toMatch(/pending suggestion/u);
  });

  test("targets naming one story twice plan as one", async () => {
    const document = await parseDocx(
      await docxOf([
        {
          paraId: "10000001",
          content: [
            {
              type: "insertion",
              info: { id: 135, author: OTHER, date: DATE },
              content: [textRun("one ")],
            },
            textRun("plain "),
            {
              type: "insertion",
              info: { id: 136, author: OTHER, date: "2026-01-03T00:00:00Z" },
              content: [textRun("two")],
            },
          ],
        },
      ]),
    );
    const plan = planCounterRevisions({
      document,
      targets: [
        { story: OP_STORIES.MAIN, revisionIds: new Set([135]) },
        { story: OP_STORIES.MAIN, revisionIds: new Set([136]) },
      ],
      stamp: { author: REVIEWER, date: DATE },
    });
    expect(plan.isOk()).toBe(true);
    expect(
      plan.isOk() &&
        plan.value.ops.filter(
          ({ type }) => type === DOCUMENT_OP_TYPES.REPLACE_INLINE,
        ),
    ).toHaveLength(1);
  });

  const movedMarks = (markDate: string) => {
    const marker = { author: OTHER, date: DATE, name: "move4" };
    const mark = (kind: "moveFrom" | "moveTo", id: number) => ({
      kind,
      info: { id, author: OTHER, date: markDate },
    });
    return docxOf([
      {
        paraId: "10000001",
        pPrMark: mark("moveFrom", 202),
        content: [
          { type: "moveFromRangeStart", id: 4, ...marker },
          {
            type: "moveFrom",
            info: { id: 201, author: OTHER, date: DATE },
            content: [textRun("Moved")],
          },
          { type: "moveFromRangeEnd", id: 4 },
        ],
      },
      { paraId: "10000002", content: [textRun("Stay")] },
      {
        paraId: "10000003",
        pPrMark: mark("moveTo", 204),
        content: [
          { type: "moveToRangeStart", id: 5, ...marker },
          {
            type: "moveTo",
            info: { id: 203, author: OTHER, date: DATE },
            content: [textRun("Moved")],
          },
          { type: "moveToRangeEnd", id: 5 },
        ],
      },
      { paraId: "10000004", content: [textRun("End")] },
    ]);
  };

  test("a moved paragraph is reversed with its marks and ranges", async () => {
    const source = await movedMarks(DATE);
    const reviewer = await open(source);
    const direct = await open(source);
    expect(direct.rejectAll().resolved).toBeGreaterThan(0);
    expect(reviewer.rejectAll({ mode: "tracked" }).skipped).toEqual([]);
    const saved = await reviewer.toBuffer();
    expect(await listDocxPackageIssues(saved)).toEqual([]);
    const xml = (await unzipDocx(saved)).documentXml ?? "";
    expect(xml).not.toMatch(/<w:move(From|To)/u);
    expect(
      paragraphTexts((await open(saved)).toResolvedDocument("accept")),
    ).toEqual(paragraphTexts(direct.toResolvedDocument("accept")));
  });

  test("a range whose paragraph mark is not being rejected is refused", async () => {
    const source = await movedMarks("2026-01-03T00:00:00Z");
    const reviewer = await open(source);
    const ids = reviewer.getChanges().map(({ id }) => id);
    expect(ids).toContain(202);
    const before = reviewer.getChanges();
    expect(() =>
      reviewer.rejectChanges([201, 203], { mode: "tracked" }),
    ).toThrow(/reject both ends together/u);
    expect(reviewer.getChanges()).toEqual(before);
  });

  test("rejecting everything reverses others' changes and removes the reviewer's own", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          textRun("Keep "),
          {
            type: "insertion",
            info: { id: 141, author: OTHER, date: DATE },
            content: [textRun("theirs ")],
          },
          {
            type: "insertion",
            info: { id: 142, author: REVIEWER, date: DATE },
            content: [textRun("mine")],
          },
        ],
      },
    ]);
    const reviewer = await open(source);
    expect(reviewer.rejectAll({ mode: "tracked", date: DATE })).toEqual({
      resolved: 2,
      skipped: [],
    });
    const reopened = await open(await reviewer.toBuffer());
    expect(
      reopened
        .getChanges()
        .map(({ type, author, text }) => [type, author, text]),
    ).toEqual([["deletion", REVIEWER, "theirs "]]);
    expect(paragraphTexts(reopened.toResolvedDocument("accept"))).toEqual([
      "Keep ",
    ]);
  });

  test("any id of a change a comment splits names it whole", async () => {
    const source = await docxOf(
      [
        {
          paraId: "10000001",
          content: [
            {
              type: "insertion",
              info: { id: 151, author: OTHER, date: DATE },
              content: [textRun("split ")],
            },
            { type: "commentRangeStart", id: 0 },
            {
              type: "insertion",
              info: { id: 152, author: OTHER, date: DATE },
              content: [textRun("change")],
            },
            { type: "commentRangeEnd", id: 0 },
          ],
        },
      ],
      {
        comments: [
          {
            id: 0,
            author: OTHER,
            content: [{ type: "paragraph", content: [textRun("Why?")] }],
          },
        ],
      },
    );
    const reviewer = await open(source);
    const [listed] = reviewer.getChanges();
    const member = listed?.id === 151 ? 152 : 151;
    expect(reviewer.rejectChange(member, { mode: "tracked" })).toBe(true);
    expect(reviewer.getChanges({ author: OTHER })).toEqual([]);
    expect(paragraphTexts(reviewer.toResolvedDocument("accept"))).toEqual([""]);
  });

  test("a content control's lock holds a change as a direct rejection does", async () => {
    const source = await rawDocx(
      `<w:p>${xmlRun("Free ")}${xmlInsertion(9, "addition")}</w:p>` +
        `<w:p><w:sdt><w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr>` +
        `<w:sdtContent>${xmlRun("Locked ")}${xmlInsertion(5, "guarded")}</w:sdtContent></w:sdt></w:p>`,
    );
    const single = await open(source);
    expect(single.rejectChange(5, { mode: "tracked" })).toBe(false);
    expect(single.getChanges({ author: OTHER })).toHaveLength(2);
    const all = await open(source);
    const resolution = all.rejectAll({ mode: "tracked" });
    expect(resolution.resolved).toBe(1);
    expect(resolution.skipped.map(({ id, reason }) => [id, reason])).toEqual([
      [5, "contentControlLock"],
    ]);
    expect(all.getChanges({ author: OTHER }).map(({ id }) => id)).toEqual([5]);
  });

  test("the reviewer's own section change is rejected with the rest", async () => {
    const source = await createDocx({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "10000001",
              content: [
                textRun("Keep "),
                {
                  type: "insertion",
                  info: { id: 161, author: OTHER, date: DATE },
                  content: [textRun("theirs")],
                },
              ],
            },
          ],
          finalSectionProperties: {
            pageWidth: 11906,
            propertyChanges: [
              {
                type: "sectionPropertyChange",
                info: { id: 162, author: REVIEWER, date: DATE },
                previousProperties: { pageWidth: 12240 },
              },
            ],
          },
        },
      },
    });
    const reviewer = await open(source);
    expect(reviewer.getChanges().map(({ id }) => id)).toContain(162);
    expect(reviewer.rejectAll({ mode: "tracked" }).resolved).toBe(2);
    expect(reviewer.getChanges().map(({ author }) => author)).toEqual([
      REVIEWER,
    ]);
  });

  test("a formatting change inside another change is refused", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          {
            type: "insertion",
            info: { id: 171, author: OTHER, date: DATE },
            content: [
              {
                type: "run",
                content: [{ type: "text", text: "bold" }],
                formatting: { bold: true },
                propertyChanges: [
                  {
                    type: "runPropertyChange",
                    info: {
                      id: 172,
                      author: OTHER,
                      date: "2026-01-03T00:00:00Z",
                    },
                    previousFormatting: {},
                  },
                ],
              },
            ],
          },
        ],
      },
    ]);
    for (const id of [171, 172]) {
      const reviewer = await open(source);
      const before = reviewer.getChanges();
      expect(() => reviewer.rejectChange(id, { mode: "tracked" })).toThrow(
        /inside another tracked change|holds another tracked change/u,
      );
      expect(reviewer.getChanges()).toEqual(before);
    }
  });

  test("a list paragraph's inherited indentation stays unstated", async () => {
    const numbering =
      '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
      '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
      '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
    const source = await rawDocx(
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>` +
        `<w:rPr><w:ins w:id="181" w:author="${OTHER}" w:date="${DATE}"/></w:rPr></w:pPr>` +
        `${xmlRun("First item")}</w:p>` +
        `<w:p>${xmlRun("Second item")}</w:p>`,
      numbering,
    );
    const reviewer = await open(source);
    expect(reviewer.rejectChange(181, { mode: "tracked" })).toBe(true);
    const saved = await reviewer.toBuffer();
    expect(await listDocxPackageIssues(saved)).toEqual([]);
    const xml = (await unzipDocx(saved)).documentXml ?? "";
    expect(xml).toMatch(/<w:del w:id="\d+" w:author="Reviewing Author"/u);
    expect(xml).not.toMatch(/<w:ind\b/u);
  });

  test("a suggestion inside the reviewer's own inserted row stays staged", async () => {
    const source = await createDocx({
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  structuralChange: {
                    type: "tableRowInsertion",
                    info: { id: 191, author: REVIEWER, date: DATE },
                  },
                  cells: [
                    {
                      type: "tableCell",
                      content: [
                        {
                          type: "paragraph",
                          paraId: "10000001",
                          content: [textRun("Cell")],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
            {
              type: "paragraph",
              paraId: "10000002",
              content: [
                textRun("After "),
                {
                  type: "insertion",
                  info: { id: 192, author: OTHER, date: DATE },
                  content: [textRun("theirs")],
                },
              ],
            },
          ],
        },
      },
    });
    const reviewer = await open(source);
    const suggested = reviewer.applyOperations(
      [
        {
          id: "proposal",
          type: "replaceInBlock",
          blockId: "10000001",
          find: "Cell",
          replace: "Cell text",
        },
      ],
      { undefinedReferences: "refuse", mode: "suggested" },
    );
    expect(suggested.skipped).toEqual([]);
    const before = reviewer.getChanges();
    expect(() => reviewer.rejectAll({ mode: "tracked" })).toThrow(
      /pending suggestion inside a change being rejected/u,
    );
    expect(reviewer.getChanges()).toEqual(before);
  });

  test("re-authoring reaches a footnote's change", async () => {
    const source = await docxOf(
      [
        {
          paraId: "10000001",
          content: [
            textRun("Body"),
            { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
          ],
        },
      ],
      {
        footnotes: [
          {
            type: "footnote",
            id: 1,
            content: [
              {
                type: "paragraph",
                paraId: "20000001",
                content: [
                  {
                    type: "insertion",
                    info: { id: 193, author: OTHER, date: DATE },
                    content: [textRun("Noted")],
                  },
                ],
              },
            ],
          },
        ],
      },
    );
    const reviewer = await open(source);
    expect(
      reviewer.reauthorChanges([193], { author: "Third Author", date: DATE }),
    ).toBe(true);
    const xml = (await unzipDocx(await reviewer.toBuffer())).footnotesXml ?? "";
    expect(xml).toMatch(/<w:ins w:id="193" w:author="Third Author"/u);
  });

  test("a direct rejection is unchanged", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          textRun("Keep "),
          {
            type: "insertion",
            info: { id: 91, author: OTHER, date: DATE },
            content: [textRun("added")],
          },
        ],
      },
    ]);
    const reviewer = await open(source);
    expect(reviewer.rejectChange(91)).toBe(true);
    expect(reviewer.getChanges()).toEqual([]);
    expect(paragraphTexts(reviewer.toDocument())).toEqual(["Keep "]);
  });
});

describe("reauthorChanges", () => {
  test("attributes chosen changes to one author, keeping their ids", async () => {
    const source = await docxOf([
      {
        paraId: "10000001",
        content: [
          {
            type: "insertion",
            info: { id: 101, author: "Colleague One", date: DATE },
            content: [textRun("one ")],
          },
          {
            type: "deletion",
            info: { id: 102, author: "Colleague Two", date: DATE },
            content: [textRun("two ")],
          },
          {
            type: "insertion",
            info: { id: 103, author: OTHER, date: DATE },
            content: [textRun("three")],
          },
        ],
      },
    ]);
    const reviewer = await open(source);
    expect(
      reviewer.reauthorChanges([101, 102], {
        author: REVIEWER,
        date: "2026-02-03T00:00:00Z",
      }),
    ).toBe(true);
    expect(reviewer.reauthorChanges([999], { author: REVIEWER })).toBe(false);
    const reopened = await open(await reviewer.toBuffer());
    expect(
      reopened
        .getChanges()
        .map(({ id, author, date }) => ({ id, author, date })),
    ).toEqual([
      { id: 101, author: REVIEWER, date: "2026-02-03T00:00:00Z" },
      { id: 102, author: REVIEWER, date: "2026-02-03T00:00:00Z" },
      { id: 103, author: OTHER, date: DATE },
    ]);
  });
});
