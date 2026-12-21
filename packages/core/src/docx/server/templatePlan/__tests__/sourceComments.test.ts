import { beforeAll, describe, expect, test } from "bun:test";

import {
  buildTemplate,
  NS,
  p,
  r,
  readPart,
  replacePart,
  XML,
} from "./fixtures";
import { applyFor, buildSourceWith, unwrap } from "./planning";

const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
const W16CID = "http://schemas.microsoft.com/office/word/2016/wordml/cid";
const REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const OFFICE_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const comment = (id: number, paraId: string, text: string): string =>
  `<w:comment w:id="${id}" w:author="Reviewer" w:initials="R"><w:p w14:paraId="${paraId}"><w:pPr><w:pStyle w:val="CommentText"/></w:pPr><w:r><w:annotationRef/></w:r>${r(text)}</w:p></w:comment>`;

/** A source with three comments: one on a word of a numbered clause, one
 *  that is a point in the second clause, and one on an empty line the plan
 *  may omit; plus the parts that extend comments. */
const sourceWithComments = async (): Promise<Uint8Array> =>
  await buildSourceWith({
    body: [
      p(
        `${r("1.1 The Provider shall deliver the ")}<w:commentRangeStart w:id="0"/>${r("services")}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>${r(" on time.")}`,
      ),
      p(
        `${r("1.2 Payment is due monthly.")}<w:r><w:commentReference w:id="1"/></w:r>`,
      ),
      // An empty line a plan may omit, holding only a comment.
      p(`<w:r><w:commentReference w:id="2"/></w:r>`),
    ].join(""),
    parts: {
      "word/_rels/document.xml.rels": `${XML}<Relationships xmlns="${REL}"><Relationship Id="rId40" Type="${OFFICE_REL}/comments" Target="comments.xml"/><Relationship Id="rId41" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/><Relationship Id="rId42" Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml"/></Relationships>`,
      "word/comments.xml": `${XML}<w:comments ${NS} xmlns:w14="${W14}">${comment(0, "0A000001", "Which services?")}${comment(1, "0A000002", "Monthly or quarterly?")}${comment(2, "0A000003", "Delete before signing.")}</w:comments>`,
      "word/commentsExtended.xml": `${XML}<w15:commentsEx xmlns:w15="${W15}"><w15:commentEx w15:paraId="0A000001" w15:done="0"/><w15:commentEx w15:paraId="0A000002" w15:done="1"/><w15:commentEx w15:paraId="0A000003" w15:done="0"/></w15:commentsEx>`,
      "word/commentsIds.xml": `${XML}<w16cid:commentsIds xmlns:w16cid="${W16CID}"><w16cid:commentId w16cid:paraId="0A000001" w16cid:durableId="11111111"/><w16cid:commentId w16cid:paraId="0A000002" w16cid:durableId="22222222"/><w16cid:commentId w16cid:paraId="0A000003" w16cid:durableId="33333333"/></w16cid:commentsIds>`,
    },
  });

let template: Uint8Array;

beforeAll(async () => {
  template = await buildTemplate();
});

describe("the source's comments", () => {
  test("are left out unless the plan keeps them", async () => {
    const applied = unwrap(
      await applyFor({ source: await sourceWithComments(), template }),
    );
    expect(applied.report).not.toHaveProperty("sourceComments");
    expect(applied.report.dropped.comments).toBe(3);
    const document = (await readPart(applied.docx, "word/document.xml")) ?? "";
    expect(document).not.toContain("comment");
  });

  test("travel with their ranges and extensions; one in an omitted block is counted", async () => {
    const source = await sourceWithComments();
    const applied = unwrap(
      await applyFor({
        source,
        template,
        items: (blocks) =>
          blocks.slice(0, 2).map(({ id, hash }) => ({
            kind: "source" as const,
            blockId: id,
            hash,
          })),
        extra: {
          comments: "keep",
          omit: [{ blockId: "p2", reason: "empty" }],
        },
      }),
    ).report;
    expect(applied.sourceComments).toEqual({ kept: 2, leftOut: 1 });
    expect(applied.dropped.comments).toBe(1);
  });

  test("anchor on the same text in the output", async () => {
    const source = await sourceWithComments();
    const applied = unwrap(
      await applyFor({ source, template, extra: { comments: "keep" } }),
    );
    expect(applied.report.sourceComments).toEqual({ kept: 3, leftOut: 0 });
    const document = (await readPart(applied.docx, "word/document.xml")) ?? "";
    // One id names a comment's range, its reference and its entry.
    const anchored =
      /<w:commentRangeStart w:id="(\d+)"\/><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t xml:space="preserve">services<\/w:t><\/w:r><w:commentRangeEnd w:id="\1"\/><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:commentReference w:id="\1"\/><\/w:r>/u.exec(
        document,
      )?.[1];
    expect(anchored).toBeDefined();
    const references = [
      ...document.matchAll(/<w:commentReference w:id="(\d+)"\/>/gu),
    ].map(([, id]) => id);
    expect(new Set(references).size).toBe(3);
    const comments = (await readPart(applied.docx, "word/comments.xml")) ?? "";
    expect(comments).toMatch(
      new RegExp(
        `<w:comment [^>]*w:id="${anchored}"[^>]*>.*?Which services\\?`,
        "u",
      ),
    );
    expect(comments).toContain('w14:paraId="0A000002"');
    const extended =
      (await readPart(applied.docx, "word/commentsExtended.xml")) ?? "";
    expect(extended).toContain('w15:done="1"');
    const relationships =
      (await readPart(applied.docx, "word/_rels/document.xml.rels")) ?? "";
    expect(relationships).toContain("comments.xml");
    expect(relationships).toContain("commentsIds.xml");
    const types = (await readPart(applied.docx, "[Content_Types].xml")) ?? "";
    expect(types).toContain("wordprocessingml.comments+xml");
    expect(types).toContain("wordprocessingml.commentsExtended+xml");
  });

  test("take ids no annotation or change record of the template's other parts holds", async () => {
    // Comments, bookmarks and the records of property changes share one id
    // space, across every part: here a header's bookmarks and a style's
    // recorded formatting.
    const header = `${XML}<w:hdr ${NS}>${p(`<w:bookmarkStart w:id="0" w:name="letterhead"/>${r("House letterhead")}<w:bookmarkEnd w:id="0"/><w:bookmarkStart w:id="1" w:name="office"/><w:bookmarkEnd w:id="1"/>`)}</w:hdr>`;
    const styles = (await readPart(template, "word/styles.xml")) ?? "";
    const styleChange =
      '<w:rPrChange w:id="2" w:author="Reviewer" w:date="2024-01-01T00:00:00Z"><w:rPr/></w:rPrChange>';
    const changedStyles = styles.replace(
      "<w:b/><w:caps/>",
      `<w:b/><w:caps/>${styleChange}`,
    );
    expect(changedStyles).toContain(styleChange);
    const applied = unwrap(
      await applyFor({
        source: await sourceWithComments(),
        template: await replacePart(
          await replacePart(template, "word/header1.xml", header),
          "word/styles.xml",
          changedStyles,
        ),
        extra: { comments: "keep" },
      }),
    );
    expect(await readPart(applied.docx, "word/styles.xml")).toContain(
      'w:rPrChange w:id="2"',
    );
    const idsIn = (xml: string | null, element: string): string[] =>
      [...(xml ?? "").matchAll(new RegExp(`<w:${element} w:id="(\\d+)"`, "gu"))]
        .map(([, id]) => id)
        .filter((id) => id !== undefined);
    const outputHeader = await readPart(applied.docx, "word/header1.xml");
    expect(idsIn(outputHeader, "bookmarkStart")).toEqual(["0", "1"]);
    const comments = idsIn(
      await readPart(applied.docx, "word/document.xml"),
      "commentReference",
    );
    expect(comments).toHaveLength(3);
    for (const held of ["0", "1", "2"]) expect(comments).not.toContain(held);
  });
});
