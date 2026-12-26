/**
 * Reply-thread round-trip tests.
 *
 * A threaded comment (a parent + replies, linked in commentsExtended.xml) must
 * survive a save→re-parse: the reply keeps its `parentId` / `done`, and its
 * `document.xml` anchor (commentRange markers + reference) is present after both
 * the selective and the full-repack save paths. Also covers the create-reply
 * API producing a reply that round-trips as a proper reply.
 */

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import { MAX_REVISION_ID } from "@stll/docx-core/model";
import { packageParagraphIds } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { itemAt } from "../../../../test/itemAt";
import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { deepFreeze } from "../__tests__/deepFreeze";
import type {
  BlockContent,
  Comment,
  Document,
  Paragraph,
} from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { parseComments } from "./commentParser";
import { applyReplyThreadMarkers } from "./commentReplyMarkers";
import {
  assignParagraphPropertySource,
  getParagraphPropertySource,
} from "./paragraphPropertySource";
import { parseDocx } from "./parser";
import { RELATIONSHIP_TYPES } from "./relsParser";
import { replyToComment } from "./replyToComment";
import { repackDocx, validateDocx } from "./rezip";
import { attemptSelectiveSave } from "./selectiveSave";
import {
  planCommentParts,
  serializeComments,
  serializeCommentsExtended,
} from "./serializer/commentSerializer";

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const BODY_PARA_ID = "30000001";
const PARENT_PARA_ID = "2AAA0001";
const REPLY1_PARA_ID = "2AAA0002";
const REPLY2_PARA_ID = "2AAA0003";

const PARENT_ID = 1;
const REPLY1_ID = 2;
const REPLY2_ID = 3;

type FixtureOptions = {
  /** Emit the replies' own commentRange markers in document.xml (Word's shape).
   *  When false, only the parent is anchored so save must synthesize them. */
  includeReplyMarkers: boolean;
  /** Mark the parent thread resolved (`w15:done="1"`). */
  parentDone: boolean;
  /** Omit the optional `w15:done` attribute entirely (defaults to "0"/false). */
  omitDone?: boolean;
};

const anchorParagraph = (includeReplyMarkers: boolean): string => {
  const starts = includeReplyMarkers
    ? `<w:commentRangeStart w:id="${PARENT_ID}"/><w:commentRangeStart w:id="${REPLY1_ID}"/><w:commentRangeStart w:id="${REPLY2_ID}"/>`
    : `<w:commentRangeStart w:id="${PARENT_ID}"/>`;
  const ref = (id: number): string =>
    `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;
  const ends = includeReplyMarkers
    ? `<w:commentRangeEnd w:id="${PARENT_ID}"/>${ref(PARENT_ID)}<w:commentRangeEnd w:id="${REPLY1_ID}"/>${ref(REPLY1_ID)}<w:commentRangeEnd w:id="${REPLY2_ID}"/>${ref(REPLY2_ID)}`
    : `<w:commentRangeEnd w:id="${PARENT_ID}"/>${ref(PARENT_ID)}`;
  return `<w:p w14:paraId="${BODY_PARA_ID}">${starts}<w:r><w:t xml:space="preserve">anchored text</w:t></w:r>${ends}</w:p>`;
};

const documentXmlFor = (includeReplyMarkers: boolean): string =>
  `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${anchorParagraph(includeReplyMarkers)}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
  </w:body>
</w:document>`;

const comment = (
  id: number,
  paraId: string,
  author: string,
  text: string,
): string =>
  `<w:comment w:id="${id}" w:author="${author}" w:initials="${author[0]}" w:date="2026-05-15T00:00:00Z"><w:p w14:paraId="${paraId}"><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:comment>`;

const commentsXml = `${XML_DECLARATION}
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${comment(PARENT_ID, PARENT_PARA_ID, "Alice", "parent question")}${comment(REPLY1_ID, REPLY1_PARA_ID, "Bob", "first reply")}${comment(REPLY2_ID, REPLY2_PARA_ID, "Cara", "second reply")}</w:comments>`;

const commentsExtendedXmlFor = (
  parentDone: boolean,
  omitDone = false,
): string => {
  const done = (value: "0" | "1"): string =>
    omitDone ? "" : ` w15:done="${value}"`;
  return `${XML_DECLARATION}
<w15:commentsEx xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="${PARENT_PARA_ID}"${done(parentDone ? "1" : "0")}/><w15:commentEx w15:paraId="${REPLY1_PARA_ID}" w15:paraIdParent="${PARENT_PARA_ID}"${done("0")}/><w15:commentEx w15:paraId="${REPLY2_PARA_ID}" w15:paraIdParent="${PARENT_PARA_ID}"${done("0")}/></w15:commentsEx>`;
};

const stylesXml = `${XML_DECLARATION}
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;

const corePropertiesXml = `${XML_DECLARATION}
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:modified xsi:type="dcterms:W3CDTF">2024-01-01T00:00:00.000Z</dcterms:modified></cp:coreProperties>`;

const contentTypesXml = `${XML_DECLARATION}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
  <Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`;

const packageRelsXml = `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`;

const documentRelsXml = `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.styles}" Target="styles.xml"/>
  <Relationship Id="rId2" Type="${RELATIONSHIP_TYPES.comments}" Target="comments.xml"/>
  <Relationship Id="rId3" Type="${RELATIONSHIP_TYPES.commentsExtended}" Target="commentsExtended.xml"/>
</Relationships>`;

const buildThreadedDocx = (options: FixtureOptions): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set("[Content_Types].xml", contentTypesXml);
  zip.set("_rels/.rels", packageRelsXml);
  zip.set("word/_rels/document.xml.rels", documentRelsXml);
  zip.set("word/document.xml", documentXmlFor(options.includeReplyMarkers));
  zip.set("word/styles.xml", stylesXml);
  zip.set("word/comments.xml", commentsXml);
  zip.set(
    "word/commentsExtended.xml",
    commentsExtendedXmlFor(options.parentDone, options.omitDone),
  );
  zip.set("docProps/core.xml", corePropertiesXml);
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

// A single-comment (non-threaded) document, for the create-reply-via-API case.
const singleCommentDocumentXml = `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p w14:paraId="${BODY_PARA_ID}"><w:commentRangeStart w:id="${PARENT_ID}"/><w:r><w:t xml:space="preserve">anchored text</w:t></w:r><w:commentRangeEnd w:id="${PARENT_ID}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${PARENT_ID}"/></w:r></w:p>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>`;

const singleCommentXml = `${XML_DECLARATION}
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${comment(PARENT_ID, PARENT_PARA_ID, "Alice", "parent question")}</w:comments>`;

const singleCommentContentTypes = contentTypesXml.replace(
  /\s*<Override PartName="\/word\/commentsExtended.xml"[^>]*\/>/u,
  "",
);

const singleCommentDocumentRels = `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.styles}" Target="styles.xml"/>
  <Relationship Id="rId2" Type="${RELATIONSHIP_TYPES.comments}" Target="comments.xml"/>
</Relationships>`;

const buildSingleCommentDocx = (): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set("[Content_Types].xml", singleCommentContentTypes);
  zip.set("_rels/.rels", packageRelsXml);
  zip.set("word/_rels/document.xml.rels", singleCommentDocumentRels);
  zip.set("word/document.xml", singleCommentDocumentXml);
  zip.set("word/styles.xml", stylesXml);
  zip.set("word/comments.xml", singleCommentXml);
  zip.set("docProps/core.xml", corePropertiesXml);
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

// ============================================================================
// MODEL PROJECTIONS
// ============================================================================

type MarkerIds = {
  rangeStart: Set<number>;
  rangeEnd: Set<number>;
  reference: Set<number>;
};

const eachParagraph = (
  blocks: readonly BlockContent[],
  visit: (p: Paragraph) => void,
): void => {
  for (const block of blocks) {
    if (block.type === "paragraph") {
      visit(block);
    } else if (block.type === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          eachParagraph(cell.content, visit);
        }
      }
    } else {
      eachParagraph(block.content, visit);
    }
  }
};

const collectMarkerIds = (doc: Document): MarkerIds => {
  const ids: MarkerIds = {
    rangeStart: new Set(),
    rangeEnd: new Set(),
    reference: new Set(),
  };
  eachParagraph(doc.package.document.content, (paragraph) => {
    for (const item of paragraph.content) {
      if (item.type === "commentRangeStart") {
        ids.rangeStart.add(item.id);
      } else if (item.type === "commentRangeEnd") {
        ids.rangeEnd.add(item.id);
      } else if (item.type === "commentReference") {
        ids.reference.add(item.id);
      }
    }
  });
  return ids;
};

const commentById = (doc: Document, id: number): Comment | undefined =>
  (doc.package.document.comments ?? []).find((c) => c.id === id);

const parse = (buffer: ArrayBuffer): Promise<Document> =>
  parseDocx(buffer, { preloadFonts: false });

const assertRepliesThreaded = (doc: Document): void => {
  expect(commentById(doc, REPLY1_ID)?.parentId).toBe(PARENT_ID);
  expect(commentById(doc, REPLY2_ID)?.parentId).toBe(PARENT_ID);
  // A reply is fully anchored: it has a range AND a reference of its own.
  const markers = collectMarkerIds(doc);
  for (const replyId of [REPLY1_ID, REPLY2_ID]) {
    expect(markers.rangeStart.has(replyId)).toBe(true);
    expect(markers.rangeEnd.has(replyId)).toBe(true);
    expect(markers.reference.has(replyId)).toBe(true);
  }
};

/** Rewrite the first text run in the first body paragraph; returns whether it hit. */
const editFirstBodyText = (doc: Document, newText: string): boolean => {
  for (const block of doc.package.document.content) {
    if (block.type !== "paragraph") {
      continue;
    }
    for (const item of block.content) {
      if (item.type !== "run") {
        continue;
      }
      for (const runItem of item.content) {
        if (runItem.type === "text") {
          runItem.text = newText;
          return true;
        }
      }
    }
  }
  return false;
};

// ============================================================================
// TESTS
// ============================================================================

describe("comment reply threads — parse", () => {
  test("parses parentId and done from commentsExtended.xml", async () => {
    const doc = await parse(
      await buildThreadedDocx({ includeReplyMarkers: true, parentDone: true }),
    );

    expect(commentById(doc, PARENT_ID)?.parentId).toBeUndefined();
    expect(commentById(doc, PARENT_ID)?.done).toBe(true);
    expect(commentById(doc, REPLY1_ID)?.parentId).toBe(PARENT_ID);
    expect(commentById(doc, REPLY1_ID)?.done).toBe(false);
    expect(commentById(doc, REPLY2_ID)?.parentId).toBe(PARENT_ID);
  });
});

describe("comment reply threads — round-trip", () => {
  test("a reply preserves earlier comment paragraph identities through a rewrite", async () => {
    const zip = await ZipArchive.read(
      await buildThreadedDocx({ includeReplyMarkers: true, parentDone: true }),
    );
    zip.set(
      "word/comments.xml",
      commentsXml
        .replace("/2010/wordml", "/2008/9/12/wordml")
        .replace("<w:p ", '<w:p w14:textId="11223344" '),
    );
    const buffer = (await zip.generate()).buffer;
    const doc = await parse(buffer);
    const reply =
      replyToComment(doc, PARENT_ID, {
        author: "Reviewer",
        text: "A new reply",
      }) ?? panic("Missing reply");
    const saved = await repackDocx({ ...doc, originalBuffer: buffer });
    const reopened = await parse(saved);
    expect(commentById(reopened, reply.id)?.parentId).toBe(PARENT_ID);
    assertRepliesThreaded(reopened);
    for (const source of [doc, reopened]) {
      const parent = commentById(source, PARENT_ID);
      const first = parent?.content?.at(0);
      expect(first?.paraId).toBe(PARENT_PARA_ID);
      expect(first?.textId).toBe("11223344");
      expect(
        first?.preservedAttributes?.filter(
          (a) => a.name === "paraId" || a.name === "textId",
        ) ?? [],
      ).toEqual([]);
      expect(commentById(source, REPLY1_ID)?.content?.at(0)?.paraId).toBe(
        REPLY1_PARA_ID,
      );
    }
  });

  test("full repack keeps replies threaded and anchored", async () => {
    const buffer = await buildThreadedDocx({
      includeReplyMarkers: true,
      parentDone: true,
    });
    const doc = await parse(buffer);

    const saved = await repackDocx({ ...doc, originalBuffer: buffer });
    const reparsed = await parse(saved);

    assertRepliesThreaded(reparsed);
    expect(commentById(reparsed, PARENT_ID)?.done).toBe(true);
  });

  test("selective save keeps replies threaded (commentsExtended byte-exact)", async () => {
    const buffer = await buildThreadedDocx({
      includeReplyMarkers: true,
      parentDone: false,
    });
    const doc = await parse(buffer);

    const saved = await attemptSelectiveSave(doc, buffer, {
      changedParaIds: new Set(),
      structuralChange: false,
      hasUntrackedChanges: false,
    });
    expect(saved).not.toBeNull();
    if (!saved) {
      return;
    }

    const originalExtended = await readPart(
      buffer,
      "word/commentsExtended.xml",
    );
    const savedExtended = await readPart(saved, "word/commentsExtended.xml");
    expect(savedExtended).toBe(originalExtended);

    assertRepliesThreaded(await parse(saved));
  });

  test("a done-less commentsExtended.xml stays byte-exact after an unrelated edit", async () => {
    // The source omits the optional `w15:done` (defaults to "0"); an unrelated
    // body edit must not rewrite commentsExtended.xml just because the serializer
    // would write `w15:done="0"` explicitly.
    const buffer = await buildThreadedDocx({
      includeReplyMarkers: true,
      parentDone: false,
      omitDone: true,
    });
    const doc = await parse(buffer);
    expect(editFirstBodyText(doc, "anchored text (edited)")).toBe(true);

    const saved = await attemptSelectiveSave(doc, buffer, {
      changedParaIds: new Set([BODY_PARA_ID]),
      structuralChange: false,
      hasUntrackedChanges: false,
    });
    expect(saved).not.toBeNull();
    if (!saved) {
      return;
    }

    // The edit landed, but commentsExtended.xml is untouched (byte-exact).
    expect(await readPart(saved, "word/document.xml")).toContain(
      "anchored text (edited)",
    );
    expect(await readPart(saved, "word/commentsExtended.xml")).toBe(
      await readPart(buffer, "word/commentsExtended.xml"),
    );
    assertRepliesThreaded(await parse(saved));
  });

  test("full repack synthesizes reply markers when only the parent is anchored", async () => {
    const buffer = await buildThreadedDocx({
      includeReplyMarkers: false,
      parentDone: false,
    });
    const doc = await parse(buffer);

    // The parsed model has the replies threaded but WITHOUT their own markers.
    const beforeMarkers = collectMarkerIds(doc);
    expect(beforeMarkers.rangeStart.has(REPLY1_ID)).toBe(false);
    expect(commentById(doc, REPLY1_ID)?.parentId).toBe(PARENT_ID);

    const saved = await repackDocx({ ...doc, originalBuffer: buffer });
    assertRepliesThreaded(await parse(saved));
  });

  test("selective save bails when a reply lacks its own anchor", async () => {
    const buffer = await buildThreadedDocx({
      includeReplyMarkers: false,
      parentDone: false,
    });
    const doc = await parse(buffer);
    const saved = await attemptSelectiveSave(doc, buffer, {
      changedParaIds: new Set(),
      structuralChange: false,
      hasUntrackedChanges: false,
    });
    // The reply's anchor must be synthesized on the parent's paragraph, which
    // the selective path cannot do — it hands off to the full repack.
    expect(saved).toBeNull();
  });
});

describe("comment reply threads — create-reply API", () => {
  test("paragraph IDs include the newly threaded root after a standalone reply", () => {
    const doc = createEmptyDocument();
    const root = textParagraph("Root");
    assignParagraphPropertySource(root, "<w:pPr><w:keepNext/></w:pPr>");
    doc.package.document.comments = [
      { id: PARENT_ID, author: "Alice", content: [root] },
    ];
    const previous = deepFreeze(doc.package);
    const before = packageParagraphIds(previous);
    const reply =
      replyToComment(doc, PARENT_ID, { author: "Reviewer", text: "First" }) ??
      panic("Expected a reply");
    const copied = itemAt(commentById(doc, PARENT_ID)?.content ?? [], -1);
    expect(getParagraphPropertySource(root)).toBeDefined();
    expect(getParagraphPropertySource(copied)).toBe(
      getParagraphPropertySource(root),
    );
    const rootId = copied.paraId ?? panic("Expected a root ID");
    const replyId =
      reply.content.at(-1)?.paraId ?? panic("Expected a reply ID");
    const first = deepFreeze(doc.package);
    expect(packageParagraphIds(first)).toEqual([...before, rootId, replyId]);
    const second =
      replyToComment(doc, reply.id, { author: "Reviewer", text: "Second" }) ??
      panic("Expected a second reply");
    expect(second.parentId).toBe(PARENT_ID);
    expect(packageParagraphIds(doc.package)).toEqual([
      ...before,
      rootId,
      replyId,
      second.content.at(-1)?.paraId ?? panic("Expected a second reply ID"),
    ]);
    expect(packageParagraphIds(first)).toEqual([...before, rootId, replyId]);
    expect(packageParagraphIds(previous)).toEqual(before);
    expect(root.paraId).toBeUndefined();
  });

  test("standalone replies to the maximum loaded ID remain bounded", () => {
    const document = createEmptyDocument();
    document.package.document.comments = [
      {
        id: MAX_REVISION_ID,
        author: "Reviewer",
        content: [textParagraph("Root")],
      },
    ];
    const first =
      replyToComment(document, MAX_REVISION_ID, {
        author: "Reviewer",
        text: "First",
      }) ?? panic("Expected a reply");
    const second =
      replyToComment(document, MAX_REVISION_ID, {
        author: "Reviewer",
        text: "Second",
      }) ?? panic("Expected a reply");
    for (const id of [first.id, second.id]) {
      expect(Number.isInteger(id)).toBe(true);
      expect(id).toBeGreaterThanOrEqual(0);
      expect(id).toBeLessThan(MAX_REVISION_ID);
    }
    expect(first.id).not.toBe(second.id);
    expect(first.parentId).toBe(MAX_REVISION_ID);
    expect(second.parentId).toBe(MAX_REVISION_ID);
  });

  test(
    "reply batches against loaded snapshots reserve the whole comment ID range",
    async () => {
      // Previous reply fixtures only used IDs 1–3 and checked threading, so max+1
      // overflow and repeated creation against an unchanged snapshot were invisible.
      await fc.assert(
        fc.property(
          fc.uniqueArray(
            fc.oneof(
              fc.integer({ min: 1, max: MAX_REVISION_ID }),
              fc.constant(MAX_REVISION_ID),
            ),
            { minLength: 1, maxLength: 8 },
          ),
          (ids) => {
            const document = createEmptyDocument();
            document.package.document.comments = ids.map((id) => ({
              id,
              author: "Reviewer",
              content: [textParagraph("Root")],
            }));
            const parentId = itemAt(ids, 0);
            const issued = new Set(ids);
            for (let batch = 0; batch < 4; batch += 1) {
              const reply =
                replyToComment(document, parentId, {
                  author: "Reviewer",
                  text: "Reply",
                }) ?? panic("Expected a reply");
              expect(Number.isInteger(reply.id)).toBe(true);
              expect(reply.id).toBeGreaterThanOrEqual(0);
              expect(reply.id).toBeLessThanOrEqual(MAX_REVISION_ID);
              expect(issued.has(reply.id)).toBe(false);
              issued.add(reply.id);
            }
          },
        ),
        propertyConfig({ numRuns: 30 }),
      );
    },
    propertyTestTimeout(30_000),
  );
  test("replyToComment produces a reply that round-trips as a proper reply", async () => {
    const buffer = await buildSingleCommentDocx();
    const doc = await parse(buffer);

    const reply = replyToComment(doc, PARENT_ID, {
      author: "Reviewer",
      text: "a fresh reply",
    });
    expect(reply).not.toBeNull();
    if (!reply) {
      return;
    }
    expect(reply.parentId).toBe(PARENT_ID);

    // A created reply has no anchor yet, so save goes through the full repack.
    const saved = await repackDocx({ ...doc, originalBuffer: buffer });
    const reparsed = await parse(saved);

    const created = commentById(reparsed, reply.id);
    expect(created?.parentId).toBe(PARENT_ID);
    const markers = collectMarkerIds(reparsed);
    expect(markers.rangeStart.has(reply.id)).toBe(true);
    expect(markers.reference.has(reply.id)).toBe(true);
  });

  test("replyToComment returns null for an unknown or paragraph-less parent", () => {
    const parentless: Document = {
      package: {
        document: {
          content: [],
          comments: [{ id: PARENT_ID, author: "Alice", content: [] }],
        },
      },
    };
    // Unknown parent id, and a parent with no paragraphs to anchor the thread.
    expect(
      replyToComment(parentless, 9999, { author: "R", text: "x" }),
    ).toBeNull();
    expect(
      replyToComment(parentless, PARENT_ID, { author: "R", text: "x" }),
    ).toBeNull();
  });

  test("serializeCommentsExtended is null for a document with no threads or resolved state", () => {
    const plain: Comment[] = [
      {
        id: 1,
        author: "Alice",
        content: [{ type: "paragraph", formatting: {}, content: [] }],
      },
    ];
    expect(serializeCommentsExtended(planCommentParts(plain))).toBeNull();
  });
});

describe("comment reply threads — package lifecycle + deterministic ids", () => {
  test("removing a thread drops commentsExtended.xml + its content-type + rel", async () => {
    // No reply markers in the body, so removing the reply comments leaves no
    // dangling references (only the parent's anchor, which survives).
    const buffer = await buildThreadedDocx({
      includeReplyMarkers: false,
      parentDone: true,
    });
    expect(await validateDocx(buffer)).toEqual({
      valid: true,
      errors: [],
      warnings: [],
    });
    const doc = await parse(buffer);

    // Simulate the whole thread being removed from the model: keep only the
    // parent, and clear its resolved state so nothing needs a commentEx entry.
    const parent = commentById(doc, PARENT_ID);
    expect(parent).toBeDefined();
    if (!parent) {
      return;
    }
    delete parent.done;
    doc.package.document.comments = [parent];

    const saved = await repackDocx({ ...doc, originalBuffer: buffer });
    const zip = await ZipArchive.read(saved);
    expect(zip.entry("word/commentsExtended.xml")).toBeUndefined();

    const contentTypes = await readPart(saved, "[Content_Types].xml");
    expect(contentTypes.toLowerCase()).not.toContain("commentsextended.xml");
    const rels = await readPart(saved, "word/_rels/document.xml.rels");
    expect(rels.toLowerCase()).not.toContain("commentsextended.xml");

    // The package must still be a valid DOCX after the removal.
    const validation = await validateDocx(saved);
    expect(validation.errors).toEqual([]);
    expect(validation.valid).toBe(true);
  });

  test("selective save bails to full repack when a thread must be removed", async () => {
    const buffer = await buildThreadedDocx({
      includeReplyMarkers: false,
      parentDone: true,
    });
    const doc = await parse(buffer);
    const parent = commentById(doc, PARENT_ID);
    if (!parent) {
      return;
    }
    delete parent.done;
    doc.package.document.comments = [parent];

    const saved = await attemptSelectiveSave(doc, buffer, {
      changedParaIds: new Set(),
      structuralChange: false,
      hasUntrackedChanges: false,
    });
    expect(saved).toBeNull();
  });

  test("synthesis does not crash on a malformed paragraph with no content", () => {
    const doc: Document = {
      package: {
        document: {
          content: [{ type: "paragraph", formatting: {} } as Paragraph],
          comments: [
            {
              id: 1,
              author: "A",
              content: [{ type: "paragraph", formatting: {}, content: [] }],
            },
            {
              id: 2,
              author: "B",
              parentId: 1,
              content: [{ type: "paragraph", formatting: {}, content: [] }],
            },
          ],
        },
      },
    };
    expect(() => applyReplyThreadMarkers(doc)).not.toThrow();
  });

  test("paraId-less threaded comments get deterministic ids and thread correctly", () => {
    // A model with threading but NO comment paraIds (e.g. built programmatically).
    const makeComments = (): Comment[] => [
      { id: 1, author: "Alice", content: [textParagraph("parent")] },
      { id: 2, author: "Bob", parentId: 1, content: [textParagraph("reply")] },
    ];

    const comments = deepFreeze(makeComments());
    const plan = planCommentParts(comments);
    const parentParaId = plan.byId.get(1)?.content.at(-1)?.paraId;
    const replyParaId = plan.byId.get(2)?.content.at(-1)?.paraId;
    expect(parentParaId).toBeTruthy();
    expect(replyParaId).toBeTruthy();
    expect(replyParaId).not.toBe(parentParaId);

    // Deterministic: a second run mints the same ids.
    const again = planCommentParts(comments);
    expect(again.threadParaIdById).toEqual(plan.threadParaIdById);
    expect(comments).toEqual(makeComments());

    // The serialized commentsExtended references those real ids and threads.
    const extendedXml = serializeCommentsExtended(plan);
    expect(extendedXml).not.toBeNull();
    const parsed = parseComments(
      serializeComments(plan, { preserved: undefined }),
      null,
      null,
      new Map(),
      new Map(),
      null,
      extendedXml,
    ).comments;
    expect(parsed.find((c) => c.id === 2)?.parentId).toBe(1);
  });
});

const textParagraph = (text: string): Paragraph => ({
  type: "paragraph",
  formatting: {},
  content: [{ type: "run", formatting: {}, content: [{ type: "text", text }] }],
});

async function readPart(buffer: ArrayBuffer, path: string): Promise<string> {
  const zip = await ZipArchive.read(buffer);
  const file = zip.entry(path);
  if (!file) {
    throw new Error(`No ${path} in package`);
  }
  return file.text();
}
