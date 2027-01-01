import assert from "node:assert/strict";
import { test } from "node:test";

import { ZipArchive } from "@stll/docx-core/zip";
import {
  createDocx,
  createFolioAITextRangeHandle,
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
} from "@stll/folio-core/server";

import { repeatedDisplays } from "./consumer-scenarios/support/bound-text";
import {
  mergedTableDocument,
  openReviewer,
  plainDocument,
} from "./consumer-scenarios/support/documents.ts";
import { renderFixtureSpec } from "./consumer-scenarios/support/fixture-render";
import { coreBatch } from "./consumer-scenarios/support/operations.ts";
import {
  capture,
  compareWithModel,
  expectOperation,
  modelOf,
  resolvedState,
  rowsOf,
  withLiveMintedIds,
  withoutMintedIds,
} from "./consumer-scenarios/support/oracle.ts";
import * as xml from "./consumer-scenarios/support/structure-fixtures.ts";
import {
  rawStoryCommentRangePresence,
  readStories,
  writeStories,
} from "./consumer-scenarios/support/structure-package";
import {
  applyTableOperation,
  compareTableGeometry,
  modelFromRows,
} from "./consumer-scenarios/support/table-oracle";
import {
  assertSavedOutcome,
  checkedSdkErrors,
  compareSdk,
  rejectedStructureProblems,
  runSteps,
} from "./corpus-edit-fuzz-worker.ts";

test("saved-only comment loss fails the edit outcome check", async () => {
  const original = await plainDocument();
  const reviewer = await openReviewer(original);
  const block = reviewer
    .getContent()
    .find(({ text }) => text.includes("Supplier"));
  assert.ok(block);
  const startOffset = block.text.indexOf("Supplier");
  const operation = {
    type: "commentOnRange",
    range: createFolioAITextRangeHandle({
      blockId: block.id,
      text: block.text,
      startOffset,
      endOffset: startOffset + "Supplier".length,
    }),
    comment: { text: "Review the supplier clause." },
  };
  const pre = await capture(reviewer, "direct");
  const receipt = reviewer.applyDocumentOperations(
    coreBatch([operation], "direct") as never,
    {
      undefinedReferences: "refuse",
    },
  );
  assert.equal(receipt.applied.length, 1);

  const saved = new Uint8Array(await reviewer.toBuffer());
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(saved),
      pre,
      operation,
      applied: true,
      context: "intact save",
    }),
    [],
  );

  // A faulty serializer could drop comments while preserving block text and kind.
  const corrupted = await openReviewer(original);
  assert.deepEqual(
    corrupted.getContent().map(({ text, kind }) => ({ text, kind })),
    reviewer.getContent().map(({ text, kind }) => ({ text, kind })),
  );
  await assert.rejects(
    assertSavedOutcome({
      reopened: corrupted,
      pre,
      operation,
      applied: true,
      context: "corrupted save",
    }),
    /comment/u,
  );

  // A document right after the first save whose reopen + second save drops the
  // comment must still fail assertSavedOutcome.
  const reopenedIntact = await openReviewer(saved);
  const badSecondSave = Object.assign(
    Object.create(Object.getPrototypeOf(reopenedIntact)),
    reopenedIntact,
    { toBuffer: async () => original },
  ) as typeof reopenedIntact;
  await assert.rejects(
    assertSavedOutcome({
      reopened: badSecondSave,
      pre,
      operation: { ...operation, id: "op-1" },
      applied: true,
      context: "corrupted second save",
    }),
    /comment/u,
  );
});

test("commentOnRange on an unnamed paragraph after a pending-deleted break follows the join", async () => {
  const zip = await ZipArchive.read(
    await createDocx({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              pPrMark: {
                kind: "del",
                info: {
                  id: 1,
                  author: "Author",
                  date: "2026-01-01T00:00:00Z",
                },
              },
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "You can type." }],
                },
              ],
            },
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "To make your document." }],
                },
              ],
            },
          ],
        },
      },
    }),
  );
  const docXml = await zip.entry("word/document.xml")?.text();
  assert.ok(docXml !== undefined);
  zip.set(
    "word/document.xml",
    docXml.replace(/\s(?:w14:paraId|w14:textId)="[^"]*"/gu, ""),
  );
  const unnamed = new Uint8Array(await zip.generate({ compression: "store" }));
  const reviewer = await openReviewer(unnamed);
  const second = reviewer
    .getContent()
    .find(({ text }) => text === "To make your document.");
  assert.ok(second);
  const operation = {
    id: "comment-joined",
    type: "commentOnRange",
    range: createFolioAITextRangeHandle({
      blockId: second.id,
      text: second.text,
      startOffset: 13,
      endOffset: 21,
    }),
    comment: { text: "Check wording." },
  };
  const pre = await capture(reviewer, "tracked-changes");
  const receipt = reviewer.applyDocumentOperations(
    coreBatch([operation], "tracked-changes") as never,
    { undefinedReferences: "refuse" },
  );
  assert.equal(receipt.applied.length, 1);

  // Green: actual comment anchors "document" at live [13..21].
  const saved = new Uint8Array(await reviewer.toBuffer());
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(saved),
      pre,
      operation,
      applied: true,
      context: "joined comment range",
    }),
    [],
  );

  // Red: a comment anchored to the wrong slice ("To make ") must fail.
  const wrongReviewer = await openReviewer(unnamed);
  wrongReviewer.applyDocumentOperations(
    coreBatch(
      [
        {
          type: "commentOnRange",
          range: createFolioAITextRangeHandle({
            blockId: second.id,
            text: second.text,
            startOffset: 0,
            endOffset: 8,
          }),
          comment: { text: "Check wording." },
        },
      ],
      "tracked-changes",
    ) as never,
    { undefinedReferences: "refuse" },
  );
  const wrongSaved = new Uint8Array(await wrongReviewer.toBuffer());
  await assert.rejects(
    assertSavedOutcome({
      reopened: await openReviewer(wrongSaved),
      pre,
      operation,
      applied: true,
      context: "wrong slice in joined paragraph",
    }),
    /comment/u,
  );
});

test("deleteTableRow renumbers surviving note references by note id while keeping literal markers", async () => {
  const doc = await xml.wordPackage({
    body: `<w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>head</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t> and</w:t></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>literal [^3] and </w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t> again </w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t> next</w:t></w:r><w:r><w:endnoteReference w:id="2"/></w:r></w:p></w:tc></w:tr>
    </w:tbl>`,
    footnotes:
      `<w:footnote w:id="1"><w:p><w:r><w:t>f1</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="2"><w:p><w:r><w:t>f2</w:t></w:r></w:p></w:footnote>`,
    parts: [
      {
        name: "word/endnotes.xml",
        data: xml.storyPartXml(
          "w:endnotes",
          '<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>' +
            '<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>' +
            '<w:endnote w:id="1"><w:p><w:r><w:t>e1</w:t></w:r></w:p></w:endnote>' +
            '<w:endnote w:id="2"><w:p><w:r><w:t>e2</w:t></w:r></w:p></w:endnote>',
        ),
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
      },
    ],
    relationships: [
      {
        id: "rIdEndnotes",
        type: xml.relationshipType("endnotes"),
        target: "endnotes.xml",
      },
    ],
  });
  const rows = rowsOf(await openReviewer(doc));
  const [row0, row1, ...rest] = rows;
  assert.ok(row0 && row1);
  const model = modelOf(rows);
  expectOperation(model, { type: "deleteTableRow", blockId: row0.id });
  // Green: real note references renumber by (noteType, noteId) — duplicate
  // references to footnote 2 both become [^1], while literal "[^3]" stays untouched.
  assert.deepEqual(
    compareWithModel(model, [
      { ...row1, text: "literal [^3] and [^1] again [^1] next[^e1]" },
      ...rest,
    ]),
    [],
  );
  // Red: lost note marker fails.
  assert.equal(
    compareWithModel(model, [
      { ...row1, text: "literal [^3] and  again [^1] next[^e1]" },
      ...rest,
    ]).length,
    1,
  );
  // Red: stale un-renumbered marker fails.
  assert.equal(
    compareWithModel(model, [
      { ...row1, text: "literal [^3] and [^2] again [^2] next[^e2]" },
      ...rest,
    ]).length,
    1,
  );
  // Red: incrementing a repeated reference to the same note fails.
  assert.equal(
    compareWithModel(model, [
      { ...row1, text: "literal [^3] and [^1] again [^2] next[^e1]" },
      ...rest,
    ]).length,
    1,
  );
  // Red: renumbering a literal typed "[^3]" fails.
  assert.equal(
    compareWithModel(model, [
      { ...row1, text: "literal [^1] and [^2] again [^2] next[^e1]" },
      ...rest,
    ]).length,
    1,
  );
});

test("deleteTableRow removes nested tables hosted in the deleted row (leading, doubly nested) while keeping previous-row trailing nested tables", async () => {
  // Outer row 0 ends with a trailing nested table (must survive when row 1 is deleted).
  // Outer row 1 starts with a leading nested table BEFORE its own paragraph, and
  // that nested table itself holds a doubly nested table (both must be removed).
  const doc = await xml.wordPackage({
    body: `<w:tbl>
      <w:tr><w:tc>
        <w:p><w:r><w:t>outer-0</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>prev-trailing-nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
      </w:tc></w:tr>
      <w:tr><w:tc>
        <w:tbl><w:tr><w:tc>
          <w:p><w:r><w:t>leading-nested</w:t></w:r></w:p>
          <w:tbl><w:tr><w:tc><w:p><w:r><w:t>doubly-nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        </w:tc></w:tr></w:tbl>
        <w:p><w:r><w:t>outer-1</w:t></w:r></w:p>
      </w:tc></w:tr>
    </w:tbl>`,
  });
  const reviewer = await openReviewer(doc);
  const pre = await capture(reviewer, "direct");
  const outer1 = pre.rows.find((row) => row.text === "outer-1");
  assert.ok(outer1);
  const operation = {
    id: "op-1",
    type: "deleteTableRow",
    blockId: outer1.id,
  };
  const receipt = reviewer.applyDocumentOperations(
    coreBatch([operation], "direct") as never,
    { undefinedReferences: "refuse" },
  );
  assert.equal(receipt.applied.length, 1);
  const saved = new Uint8Array(await reviewer.toBuffer());
  // Green: outer-0 and its trailing nested table survive; outer-1, leading-nested,
  // and doubly-nested are removed.
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(saved),
      pre,
      operation,
      applied: true,
      context: "delete row with leading and doubly nested tables",
    }),
    [],
  );
  // Red: dropping the previous row's trailing nested table must fail.
  const droppedPrevNested = await xml.wordPackage({
    body: `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>outer-0</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
  });
  await assert.rejects(
    assertSavedOutcome({
      reopened: await openReviewer(droppedPrevNested),
      pre,
      operation,
      applied: true,
      context: "dropped previous row trailing nested table",
    }),
    /prev-trailing-nested/u,
  );
});

test("inserting into a covered vertical-merge continuation keeps separate cells on accept and rejects a collapsed span", () => {
  const cell = (id: string, rowIndex: number, rowSpan: number, text = "") => ({
    id,
    kind: "paragraph" as const,
    text,
    table: {
      outerTableIndex: 0,
      tableIndex: 0,
      rowIndex,
      cellIndex: 0,
      gridColumnIndex: 0,
      columnSpan: 1,
      rowSpan,
      paragraphIndex: 0,
    },
  });
  const col1 = (id: string, rowIndex: number) => ({
    id,
    kind: "paragraph" as const,
    text: `r${rowIndex}`,
    table: {
      outerTableIndex: 0,
      tableIndex: 0,
      rowIndex,
      cellIndex: 1,
      gridColumnIndex: 1,
      columnSpan: 1,
      rowSpan: 1,
      paragraphIndex: 0,
    },
  });
  const acceptedBefore = [
    cell("C0", 0, 3, "top"),
    col1("B0", 0),
    col1("B1", 1),
    col1("B2", 2),
  ];
  const liveBefore = [
    cell("C0", 0, 1, "top"),
    col1("B0", 0),
    cell("C1", 1, 1, ""),
    col1("B1", 1),
    cell("C2", 2, 1, ""),
    col1("B2", 2),
  ];
  const tables = { ...modelFromRows(acceptedBefore), liveRows: liveBefore };
  applyTableOperation(tables, {
    type: "insertAfterBlock",
    blockId: "C1",
    text: "occupied",
  });

  // Green: three separate rowSpan=1 cells keep the occupied continuation visible.
  const separateAfter = [
    cell("C0", 0, 1, "top"),
    col1("B0", 0),
    cell("C1", 1, 1, "occupied"),
    col1("B1", 1),
    cell("C2", 2, 1, ""),
    col1("B2", 2),
  ];
  assert.deepEqual(compareTableGeometry(tables, separateAfter), []);

  // Red: keeping the collapsed rowSpan=3 span fails.
  assert.equal(compareTableGeometry(tables, acceptedBefore).length, 1);
});

test("a refused edit is checked after save and reopen", async () => {
  const reviewer = await openReviewer(await plainDocument());
  const pre = await capture(reviewer, "direct");
  const operation = { type: "deleteBlock", blockId: "missing-block" };
  const receipt = reviewer.applyDocumentOperations(
    coreBatch([operation], "direct") as never,
    {
      undefinedReferences: "refuse",
    },
  );
  assert.equal(receipt.applied.length, 0);

  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(new Uint8Array(await reviewer.toBuffer())),
      pre,
      operation,
      applied: false,
      context: "refused edit",
    }),
    [],
  );
});

test("saved-only revision loss fails the reject check", async () => {
  const original = await plainDocument();
  const tracked = await openReviewer(original);
  const block = tracked
    .getContent()
    .find(({ text }) => text.includes("Supplier"));
  assert.ok(block);
  const operation = {
    type: "replaceInBlock",
    blockId: block.id,
    find: "Supplier",
    replace: "Provider",
  };
  const pre = await capture(tracked, "tracked-changes");
  const trackedReceipt = tracked.applyDocumentOperations(
    coreBatch([operation], "tracked-changes") as never,
    { undefinedReferences: "refuse" },
  );
  assert.equal(trackedReceipt.applied.length, 1);
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(new Uint8Array(await tracked.toBuffer())),
      pre,
      operation,
      applied: true,
      context: "intact revisions",
    }),
    [],
  );

  // The accepted text survives, but a faulty serializer has flattened the revision.
  const flattened = await openReviewer(original);
  const directReceipt = flattened.applyDocumentOperations(
    coreBatch([operation], "direct") as never,
    { undefinedReferences: "refuse" },
  );
  assert.equal(directReceipt.applied.length, 1);
  await assert.rejects(
    assertSavedOutcome({
      reopened: await openReviewer(new Uint8Array(await flattened.toBuffer())),
      pre,
      operation,
      applied: true,
      context: "flattened revisions",
    }),
    /rejecting every change/u,
  );
});

const ROW = (id: string, text: string) => ({ id, text, kind: "paragraph" });
const idsOf = (rows: readonly { id: string }[]) => rows.map(({ id }) => id);

test("an accepted row takes the live id of the row with its text", () => {
  assert.deepEqual(
    idsOf(
      withLiveMintedIds(
        [ROW("A", "one"), ROW("X", "edited"), ROW("Y", "three")],
        [ROW("A", "one"), ROW("B", "old edited"), ROW("C", "three")],
      ),
    ),
    ["A", "B", "C"],
  );
});

test("a live row the accepted view drops keeps no accepted row", () => {
  assert.deepEqual(
    idsOf(
      withLiveMintedIds(
        [ROW("A", "one"), ROW("X", "three")],
        [ROW("A", "one"), ROW("B", "gone"), ROW("C", "three")],
      ),
    ),
    ["A", "C"],
  );
});

test("authored ids are left as they are", () => {
  assert.deepEqual(
    idsOf(
      withLiveMintedIds(
        [ROW("A", "one"), ROW("C", "three")],
        [ROW("A", "one"), ROW("B", "gone"), ROW("C", "three")],
      ),
    ),
    ["A", "C"],
  );
});

const AT = (paragraph: number) =>
  `Schema Sch_X at /w:document[1]/w:body[1]/w:p[${String(paragraph)}]/w:pPr[1]: The element has unexpected child element 'b'.`;

test("an error the source had is not new because an edit moved it", () => {
  assert.deepEqual(compareSdk([AT(846)], [AT(845)]), []);
});

test("an error the source had more of than the save is not new", () => {
  assert.deepEqual(compareSdk([AT(1), AT(2)], [AT(1)]), []);
});

test("one error more than the source had is new", () => {
  assert.deepEqual(compareSdk([AT(1)], [AT(1), AT(2)]), [AT(2)]);
});

test("another error is new", () => {
  const other = "Semantic Sem_Y at /w:numbering[1]: unexpected child 'num'.";
  assert.deepEqual(compareSdk([AT(1)], [AT(1), other]), [other]);
});

const LIVE = (...blocks: Record<string, unknown>[]) =>
  JSON.stringify({ blocks, comments: 0 });

test("a minted block id is not a change once saved", () => {
  const before = LIVE({ id: "A", idStability: "positional", text: "x" });
  const saved = LIVE({ id: "B", text: "x" });
  assert.equal(
    withoutMintedIds(saved, before),
    withoutMintedIds(before, before),
  );
});

test("a text change under a minted id is a change", () => {
  const before = LIVE({ id: "A", idStability: "positional", text: "x" });
  const saved = LIVE({ id: "A", text: "y" });
  assert.notEqual(
    withoutMintedIds(saved, before),
    withoutMintedIds(before, before),
  );
});

test("an authored id that changes is a change", () => {
  const before = LIVE({ id: "A", text: "x" });
  const saved = LIVE({ id: "B", text: "x" });
  assert.notEqual(
    withoutMintedIds(saved, before),
    withoutMintedIds(before, before),
  );
});

test("an oracle gap is recorded and the steps after it are still checked", async () => {
  const original = await mergedTableDocument();
  const reviewer = await openReviewer(original);
  const cells = reviewer
    .getContent()
    .filter((block) => block.table !== undefined);
  const first = cells.at(0);
  const last = cells.at(-1);
  assert.ok(first && last && first.id !== last.id);
  // A row in a merged table is one the oracle does not model.
  const steps = [first, last].map(({ id }) => ({
    mode: "direct" as const,
    operation: { type: "deleteTableRow" as const, blockId: id },
  }));
  const found = await runSteps(original, steps, null);
  assert.deepEqual(
    found.map(({ class: kind, operations }) => [kind, operations.length]),
    [
      ["oracle-gap", 1],
      ["oracle-gap", 2],
    ],
  );
});

test("tracked corpus steps compare document rejections from saved and original bytes", async () => {
  const original = await plainDocument();
  const reviewer = await openReviewer(original);
  const block = reviewer
    .getContent()
    .find(({ text }) => text.includes("Supplier"));
  assert.ok(block);
  const operation = {
    type: "replaceInBlock",
    blockId: block.id,
    find: "Supplier",
    replace: "Provider",
  } as const;
  const receipt = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "worker-tracked-probe", ...operation }],
    },
    { undefinedReferences: "refuse" },
  );
  assert.equal(receipt.applied.length, 1);
  assert.equal(receipt.skipped.length, 0);
  assert.deepEqual(
    await runSteps(
      original,
      [
        {
          mode: "tracked-changes",
          operation,
        },
      ],
      null,
    ),
    [],
  );
});

test("a rejection that keeps the text but flattens the table fails the raw structure check", async () => {
  const twoRows = (extra: string) =>
    xml.textParagraph("Before") +
    xml.table([
      xml.row({
        cells: [
          xml.cell({ paragraphs: [xml.textParagraph("a")] }),
          xml.cell({ paragraphs: [xml.textParagraph("b")] }),
        ],
      }),
      xml.row({
        cells: [
          xml.cell({ paragraphs: [xml.textParagraph("c")] }),
          xml.cell({ paragraphs: [xml.textParagraph("d")] }),
        ],
      }),
      extra,
    ]) +
    xml.textParagraph("After");
  const original = await xml.wordPackage({ body: twoRows("") });
  const saved = await xml.wordPackage({
    body: twoRows(
      xml.row({
        tracked: "inserted",
        cells: [
          xml.cell({
            paragraphs: [xml.paragraph({ content: xml.insertedRun("e") })],
          }),
          xml.cell({
            paragraphs: [xml.paragraph({ content: xml.insertedRun("f") })],
          }),
        ],
      }),
    ),
  });
  assert.equal(await rejectedStructureProblems(original, saved, original), "");
  const flattened = await xml.wordPackage({
    body: ["Before", "a", "b", "c", "d", "After"]
      .map((text) => xml.textParagraph(text))
      .join(""),
  });
  assert.match(
    await rejectedStructureProblems(original, saved, flattened),
    /^rejected: main: blocks pTp ≠ p/u,
  );
});

test("a tracked row insertion on a merged table rejects to the original structure", async () => {
  const original = await mergedTableDocument();
  const rows = rowsOf(await openReviewer(original));
  const anchor = rows.find(({ table }) => table?.rowIndex === 0);
  assert.ok(anchor?.table);
  const cells = rows.filter(
    ({ table }) =>
      table?.tableIndex === anchor.table?.tableIndex && table?.rowIndex === 0,
  ).length;
  assert.deepEqual(
    await runSteps(
      original,
      [
        {
          mode: "tracked-changes",
          operation: {
            type: "insertTableRow",
            blockId: anchor.id,
            position: "after",
            cellTexts: Array.from(
              { length: cells },
              (_, index) => `Row cell ${index}`,
            ),
          },
        },
      ],
      null,
    ),
    [],
  );
});

const inlinePackage = (content: string, target = "https://example.org/a") =>
  xml.wordPackage({
    body: "<w:p>" + content + "</w:p>",
    namespaces:
      'xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex"',
    relationships: ["link", "alias"].map((id) => ({
      id,
      type: xml.relationshipType("hyperlink"),
      target,
      external: true,
    })),
  });

const compareInline = async (
  before: string,
  after: string,
  target?: string,
) => {
  const saved = await inlinePackage(after, target);
  return rejectedStructureProblems(await inlinePackage(before), saved, saved);
};

test("only literal XML line ends compare as spaces in edited text", async () => {
  const text = (s: string) =>
    '<w:r><w:t xml:space="preserve">a' + s + "b</w:t></w:r>";
  for (const end of ["\r", "\r\n", "\n"]) {
    assert.equal(await compareInline(text(end), text(" ")), "");
    assert.equal(await compareInline(text(" "), text(end)), "");
  }
  for (const changed of [
    "",
    "  ",
    "&#13;",
    "&#10;",
    "</w:t><w:br/><w:t>",
    "</w:t><w:cr/><w:t>",
  ])
    assert.notEqual(
      await compareInline(text("\r"), text(changed)),
      "",
      changed,
    );
});

test("adjacent hyperlink fragments retain destination, attributes and extent", async () => {
  const link = (s: string, id = "link", attrs = "") =>
    '<w:hyperlink r:id="' +
    id +
    '" ' +
    attrs +
    ">" +
    xml.run(s) +
    "</w:hyperlink>";
  const fragments = link("a") + link("b", "alias");
  assert.equal(await compareInline(link("ab"), fragments), "");
  assert.equal(
    await compareInline(
      link("ab", "link", 'w:history="true"'),
      link("ab", "link", 'w:history="1"'),
    ),
    "",
  );
  assert.notEqual(
    await compareInline(
      link("ab", "link", 'w:history="true"'),
      link("ab", "link", 'w:history="0"'),
    ),
    "",
  );
  assert.notEqual(
    await compareInline(link("ab"), fragments, "https://example.org/b"),
    "",
  );
  for (const attrs of ['w:anchor="other"', 'w:tooltip="other"'])
    assert.notEqual(
      await compareInline(link("ab"), link("a") + link("b", "alias", attrs)),
      "",
    );
  assert.notEqual(
    await compareInline(link("axb"), link("a") + xml.run("x") + link("b")),
    "",
  );
});

test("simple and complex fields preserve instructions and non-numbering results", async () => {
  const simple = (code: string, result: string) =>
    '<w:fldSimple w:instr="' + code + '">' + xml.run(result) + "</w:fldSimple>";
  const complex = (code: string, result: string) =>
    '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>' +
    code +
    '</w:instrText><w:fldChar w:fldCharType="separate"/></w:r>' +
    xml.run(result) +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const merge = simple("MERGEFIELD name", "value");
  assert.equal(
    await compareInline(merge, complex("MERGEFIELD name", "value")),
    "",
  );
  assert.notEqual(
    await compareInline(merge, complex("MERGEFIELD other", "value")),
    "",
  );
  assert.notEqual(
    await compareInline(merge, complex("MERGEFIELD name", "")),
    "",
  );
  const num = simple("LISTNUM L", "1");
  assert.equal(await compareInline(num, complex("LISTNUM L", "2")), "");
  assert.notEqual(await compareInline(num, complex("LISTNUM M", "1")), "");
  assert.notEqual(
    await compareInline(num + xml.run("a"), complex("LISTNUM L", "2")),
    "",
  );
});

test("only bare pict is empty and both symbol forms retain character and font", async () => {
  const run = (s: string) => "<w:r>" + s + "</w:r>";
  assert.equal(await compareInline(run("<w:pict/>"), ""), "");
  for (const pict of ['<w:pict w:id="1"/>', "<w:pict><w:control/></w:pict>"])
    assert.notEqual(await compareInline(run(pict), ""), "");
  const sym = (ns: string, font = "Wingdings", char = "F021") =>
    run("<" + ns + ':sym w:font="' + font + '" w:char="' + char + '"/>');
  assert.equal(await compareInline(sym("w"), sym("w16se")), "");
  for (const other of [
    "",
    sym("w16se", "Symbol"),
    sym("w16se", "Wingdings", "F022"),
  ])
    assert.notEqual(await compareInline(sym("w"), other), "");
});

test("deleting a pending merge owner preserves its content and shortens its span", async () => {
  const sample = (labels: string[], content: string[], span: number) =>
    xml.wordPackage({
      body: xml.table(
        labels.map((label, i) => {
          const merge =
            i < span
              ? '<w:cellMerge w:id="' +
                i +
                '" w:author="A" w:date="2020-01-01T00:00:00Z" w:vMerge="' +
                (i ? "cont" : "rest") +
                '"/>'
              : "";
          return xml.row({
            cells: [
              xml
                .cell({
                  paragraphs: (i ? [""] : content).map((t) =>
                    xml.textParagraph(t),
                  ),
                })
                .replace("</w:tcPr>", merge + "</w:tcPr>"),
              xml.cell({ paragraphs: [xml.textParagraph(label)] }),
            ],
          });
        }),
      ),
    });
  const words = ["A", "B", "C"];
  const reviewer = await openReviewer(
    await sample(["one", "two", "three", "four"], words, 3),
  );
  const pre = await capture(reviewer, "direct");
  const anchor = pre.rows.find((row) => row.text === "one");
  assert.ok(anchor);
  const operation = { id: "op-1", type: "deleteTableRow", blockId: anchor.id };
  const receipt = reviewer.applyDocumentOperations(
    coreBatch([operation], "direct") as never,
    { undefinedReferences: "refuse" },
  );
  assert.equal(receipt.applied.length, 1);
  const check = async (bytes: Uint8Array) =>
    assertSavedOutcome({
      pre,
      operation,
      applied: true,
      context: "promotion",
      reopened: await openReviewer(bytes),
    });
  assert.deepEqual(await check(new Uint8Array(await reviewer.toBuffer())), []);
  const labels = ["two", "three", "four"];
  await assert.rejects(check(await sample(labels, ["A", "C"], 2)), /text/u);
  await assert.rejects(check(await sample(labels, words, 3)), /geometry/u);
});

const strictDocument = async (bytes: Uint8Array) => {
  const { document, paths } = await readStories(bytes);
  return writeStories(bytes, paths, {
    document: document.replaceAll(
      xml.W_NS,
      "http://purl.oclc.org/ooxml/wordprocessingml/main",
    ),
  });
};
test("SDK width exception requires a valid Strict percentage at the reported run", async () => {
  for (const value of ["33%", "abc%", "601%"]) {
    const error =
      "Schema Sch_AttributeValueDataTypeDetailed at /w:document[1]/w:body[1]/w:p[1]/w:r[1]/w:rPr[1]/w:w[1]: The attribute '" +
      xml.W_NS +
      ":val' has invalid value '" +
      value +
      "'. The string '" +
      value +
      "' is not a valid 'http://www.w3.org/2001/XMLSchema:integer' value.";
    const doc = await inlinePackage(
      '<w:r><w:rPr><w:w w:val="' + value + '"/></w:rPr><w:t>x</w:t></w:r>',
    );
    assert.deepEqual(await checkedSdkErrors(doc, [error]), [error]);
    const wrong = error.replace("w:p[1]", "w:p[2]");
    assert.deepEqual(
      await checkedSdkErrors(await strictDocument(doc), [error, wrong]),
      value === "33%" ? [wrong] : [error, wrong],
    );
  }
});

test("only smartTag directly in a deleted run group is exempt", async () => {
  const error =
    "Schema Sch_InvalidElementContentExpectingComplex at /w:document[1]/w:body[1]/w:p[1]/w:del[1]: The element has invalid child element '" +
    xml.W_NS +
    ":smartTag'.";
  const others = [
    error.replace("smartTag", "customXml"),
    error.replace("/w:del[1]", ""),
  ];
  assert.deepEqual(
    await checkedSdkErrors(
      await inlinePackage("<w:del><w:smartTag/></w:del>"),
      [error, ...others],
    ),
    others,
  );
  assert.deepEqual(
    await checkedSdkErrors(await inlinePackage("<w:del><w:r/></w:del>"), [
      error,
    ]),
    [error],
  );
});

test("edited and untouched runs keep the profile's width syntax", async () => {
  for (const strict of [false, true]) {
    const width = strict ? "33%" : "33";
    const original = await xml.wordPackage({
      body: ["alpha", "beta"]
        .map(
          (word) =>
            "<w:p>" + xml.run(word, '<w:w w:val="' + width + '"/>') + "</w:p>",
        )
        .join(""),
    });
    const reviewer = await openReviewer(
      strict ? await strictDocument(original) : original,
    );
    const block = rowsOf(reviewer).find((row) => row.text === "alpha");
    assert.ok(block);
    const operation = {
      type: "replaceInBlock",
      blockId: block.id,
      find: "alpha",
      replace: "gamma",
    };
    assert.equal(
      reviewer.applyDocumentOperations(
        coreBatch([operation], "direct") as never,
        { undefinedReferences: "refuse" },
      ).applied.length,
      1,
    );
    const { document } = await readStories(
      new Uint8Array(await reviewer.toBuffer()),
    );
    const widths = [...document.matchAll(/<w:w w:val="([^"]+)"/gu)].map(
      (match) => match[1],
    );
    assert.deepEqual(widths, strict ? ["33%", "33%"] : ["33", "33"]);
  }
});

test("an insertion precedes a standalone box but follows the anchor's own box", async () => {
  const sample = async (
    at: "own" | "next",
    insert: "before" | "after" | "none",
  ) => {
    const anchor = {
      k: "p" as const,
      id: 1,
      content: [{ t: "text" as const, text: "anchor" }],
    };
    const box = { t: "textBox" as const, id: 3, text: "boxed" };
    const added = {
      k: "p" as const,
      id: 4,
      content: [{ t: "text" as const, text: "added" }],
    };
    const blocks =
      at === "own"
        ? [{ ...anchor, content: [...anchor.content, box] }, added]
        : [
            anchor,
            ...(insert === "before" ? [added] : []),
            { k: "p" as const, id: 2, content: [box] },
            ...(insert === "after" ? [added] : []),
          ];
    const { bytes } = await renderFixtureSpec({
      version: 1,
      sections: [
        {
          size: "A4",
          blocks: insert === "none" ? blocks.filter((b) => b.id !== 4) : blocks,
        },
      ],
      headers: [],
      footers: [],
      comments: [],
      media: 0,
    });
    return openReviewer(bytes);
  };
  for (const place of ["own", "next"] as const) {
    const pre = await capture(await sample(place, "none"), "direct");
    const anchor = pre.rows.find((row) => row.text === "anchor");
    assert.ok(anchor);
    const operation = {
      id: "op-1",
      type: "insertAfterBlock",
      blockId: anchor.id,
      text: "added",
    };
    const check = async (at: "own" | "next", insert: "before" | "after") =>
      assertSavedOutcome({
        pre,
        operation,
        applied: true,
        context: "box order",
        reopened: await sample(at, insert),
      });
    assert.deepEqual(
      await check(place, place === "own" ? "after" : "before"),
      [],
    );
    await assert.rejects(
      check("next", place === "own" ? "before" : "after"),
      /text/u,
    );
  }
});

const boundParagraph = (id: string, index: number, text: string) =>
  '<w:p w14:paraId="' +
  id +
  '"><w:sdt><w:sdtPr><w:text/><w:dataBinding w:storeItemID="A" w:xpath="/root/value[' +
  index +
  ']"/></w:sdtPr><w:sdtContent>' +
  xml.run(text) +
  "</w:sdtContent></w:sdt></w:p>";

test("only the same stored XML value may refresh a stale display on rejection", async () => {
  const sample = (display: string, value = "stored", index = 2) =>
    xml.wordPackage({
      body: boundParagraph("00000001", index, display),
      parts: [
        {
          name: "customXml/item1.xml",
          data: "<root><value>other</value><value>" + value + "</value></root>",
        },
        {
          name: "customXml/_rels/item1.xml.rels",
          data:
            '<Relationships><Relationship Type="' +
            xml.relationshipType("customXmlProps") +
            '" Target="itemProps1.xml"/></Relationships>',
        },
        {
          name: "customXml/itemProps1.xml",
          data: '<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="A"/>',
        },
      ],
    });
  const original = await sample("old");
  const good = await sample("stored");
  assert.equal(await rejectedStructureProblems(original, good, good), "");
  for (const bad of [
    await sample("store"),
    await sample("stored", "changed"),
    await sample("stored", "stored", 1),
  ]) {
    assert.notEqual(await rejectedStructureProblems(original, bad, good), "");
    assert.notEqual(await rejectedStructureProblems(original, good, bad), "");
  }
});

test("only a repeat of the target binding receives the same replacement", () => {
  const body =
    boundParagraph("00000001", 1, "old") +
    boundParagraph("00000002", 2, "old") +
    boundParagraph("00000003", 1, "old");
  const updates = repeatedDisplays(xml.documentXml(body), {
    type: "replaceInBlock",
    blockId: "00000001",
    find: "old",
    replace: "new",
  });
  assert.deepEqual(
    [...updates],
    [["00000003", { before: "old", after: "new" }]],
  );
});

test("cached resolvedState accepts a strongly compressed binary part", async () => {
  const zip = await ZipArchive.read(await plainDocument());
  zip.set("word/media/image1.bin", new Uint8Array(5 * 1024 * 1024));
  zip.set("word/media/padding.bin", new Uint8Array(32 * 1024), {
    compression: "store",
  });
  const bytes = await zip.generate();
  const cache = new Map();
  const state = await resolvedState({
    bytes,
    resolution: "accept",
    scope: { type: "document", story: { type: "main" } },
    cache,
  });
  assert.ok(state.rows.length > 0);
  assert.equal(cache.size, 1);
});

test("replaceInBlock beside a footnote reference fails assertSavedOutcome when the footnote is lost", async () => {
  const original = await xml.wordPackage({
    body: `<w:p><w:r><w:t>alpha </w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`,
    footnotes: `<w:footnote w:id="1"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote>`,
  });
  const reviewer = await openReviewer(original);
  const block = rowsOf(reviewer)[0];
  assert.ok(block);
  const operation = {
    id: "op-1",
    type: "replaceInBlock",
    blockId: block.id,
    find: "alpha",
    replace: "beta",
  };
  const pre = await capture(reviewer, "direct");
  const droppedNote = await xml.wordPackage({
    body: `<w:p><w:r><w:t>beta </w:t></w:r></w:p>`,
  });
  await assert.rejects(
    assertSavedOutcome({
      reopened: await openReviewer(droppedNote),
      pre,
      operation,
      applied: true,
      context: "replaceInBlock dropped adjacent footnote",
    }),
    /\[\^1\]/u,
  );
});

test("rawStoryCommentRangePresence refuses malformed XML parts", async () => {
  const zip = await ZipArchive.read(await plainDocument());
  zip.set("word/document.xml", "<w:document><w:body><w:p></w:document>");
  await assert.rejects(
    rawStoryCommentRangePresence(await zip.generate(), { type: "main" }),
    /failed to parse XML part/u,
  );
});

test("deleteTableRow re-merges empty vMerge continuations once the occupied continuation row is deleted, and stays split when another occupied continuation remains", async () => {
  // Case 1: 3-row vertical merge with 1 occupied continuation in row 1 (RP036 pattern).
  // Deleting row 1 leaves row 0 (restart) + row 2 (empty continue) -> merges to rowSpan 2.
  const oneOccupied = await xml.wordPackage({
    body: `<w:tbl>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>top</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>r0c1</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>occupied-1</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>r1c1</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>r2c1</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>`,
  });
  const rev1 = await openReviewer(oneOccupied);
  const pre1 = await capture(rev1, "tracked-changes");
  const r1c1 = pre1.rows.find((row) => row.text === "r1c1");
  assert.ok(r1c1);
  const del1 = { id: "op-1", type: "deleteTableRow", blockId: r1c1.id };
  assert.equal(
    rev1.applyDocumentOperations(
      coreBatch([del1], "tracked-changes") as never,
      { undefinedReferences: "refuse" },
    ).applied.length,
    1,
  );
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(new Uint8Array(await rev1.toBuffer())),
      pre: pre1,
      operation: del1,
      applied: true,
      context: "re-merge after deleting sole occupied continuation row",
    }),
    [],
  );

  // Case 2: 4-row vertical merge with TWO occupied continuations (rows 1 and 2).
  // Deleting row 1 leaves row 2 occupied -> col 0 must stay split (rowSpan 1).
  const twoOccupied = await xml.wordPackage({
    body: `<w:tbl>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>top</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>r0c1</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>occupied-1</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>r1c1</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>occupied-2</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>r2c1</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>r3c1</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>`,
  });
  const rev2 = await openReviewer(twoOccupied);
  const pre2 = await capture(rev2, "tracked-changes");
  const r1c1Two = pre2.rows.find((row) => row.text === "r1c1");
  assert.ok(r1c1Two);
  const del2 = { id: "op-2", type: "deleteTableRow", blockId: r1c1Two.id };
  assert.equal(
    rev2.applyDocumentOperations(
      coreBatch([del2], "tracked-changes") as never,
      { undefinedReferences: "refuse" },
    ).applied.length,
    1,
  );
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(new Uint8Array(await rev2.toBuffer())),
      pre: pre2,
      operation: del2,
      applied: true,
      context: "stay split when a second occupied continuation row remains",
    }),
    [],
  );

  // Case 3: Tracked w:cellMerge (rest / cont) split by an occupied continuation
  // cell re-merges once the occupied continuation row is deleted.
  const trackedMerge = await xml.wordPackage({
    body: `<w:tbl>
      <w:tr>
        <w:tc><w:tcPr><w:cellMerge w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z" w:vMerge="rest"/></w:tcPr><w:p><w:r><w:t>top</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>r0c1</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:cellMerge w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z" w:vMerge="cont"/></w:tcPr><w:p><w:r><w:t>occupied-1</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>r1c1</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:cellMerge w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z" w:vMerge="cont"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>r2c1</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>`,
  });
  const rev3 = await openReviewer(trackedMerge);
  const pre3 = await capture(rev3, "tracked-changes");
  const r1c1Three = pre3.rows.find((row) => row.text === "r1c1");
  assert.ok(r1c1Three);
  const del3 = { id: "op-3", type: "deleteTableRow", blockId: r1c1Three.id };
  assert.equal(
    rev3.applyDocumentOperations(
      coreBatch([del3], "tracked-changes") as never,
      { undefinedReferences: "refuse" },
    ).applied.length,
    1,
  );
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(new Uint8Array(await rev3.toBuffer())),
      pre: pre3,
      operation: del3,
      applied: true,
      context: "tracked cellMerge re-merges after deleting occupied row",
    }),
    [],
  );
});

test("insertAfterBlock beside a pending join places after destination, splits non-empty source into inserted paragraph, and places after empty-destination join", async () => {
  // 1. insertAfterBlock on pending-join destination lands after the joined paragraph.
  const twoParas = await xml.wordPackage({
    body: `<w:p><w:r><w:t>alpha</w:t></w:r></w:p><w:p><w:r><w:t>beta</w:t></w:r></w:p>`,
  });
  const revDest = await openReviewer(twoParas);
  const [p0, p1] = rowsOf(revDest);
  assert.ok(p0 && p1);
  assert.equal(
    revDest.applyDocumentOperations(
      coreBatch(
        [
          {
            id: "m1",
            type: "mergeBlockWithNext",
            blockId: p0.id,
            separator: " ",
          },
        ],
        "tracked-changes",
      ) as never,
      { undefinedReferences: "refuse" },
    ).applied.length,
    1,
  );
  const preDest = await capture(revDest, "tracked-changes");
  const insDest = {
    id: "i1",
    type: "insertAfterBlock",
    blockId: p1.id,
    text: "gamma",
  };
  assert.equal(
    revDest.applyDocumentOperations(
      coreBatch([insDest], "tracked-changes") as never,
      { undefinedReferences: "refuse" },
    ).applied.length,
    1,
  );
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(new Uint8Array(await revDest.toBuffer())),
      pre: preDest,
      operation: insDest,
      applied: true,
      context: "insertAfterBlock on pending-join destination",
    }),
    [],
  );

  // 2. insertAfterBlock on pending-join source with non-empty destination runs
  // the source prefix into the inserted paragraph before the destination.
  const revSrc = await openReviewer(twoParas);
  const [s0, s1] = rowsOf(revSrc);
  assert.ok(s0 && s1);
  assert.equal(
    revSrc.applyDocumentOperations(
      coreBatch(
        [
          {
            id: "m2",
            type: "mergeBlockWithNext",
            blockId: s0.id,
            separator: " ",
          },
        ],
        "tracked-changes",
      ) as never,
      { undefinedReferences: "refuse" },
    ).applied.length,
    1,
  );
  const preSrc = await capture(revSrc, "tracked-changes");
  const insSrc = {
    id: "i2",
    type: "insertAfterBlock",
    blockId: s0.id,
    text: "gamma",
  };
  assert.equal(
    revSrc.applyDocumentOperations(
      coreBatch([insSrc], "tracked-changes") as never,
      { undefinedReferences: "refuse" },
    ).applied.length,
    1,
  );
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(new Uint8Array(await revSrc.toBuffer())),
      pre: preSrc,
      operation: insSrc,
      applied: true,
      context: "insertAfterBlock on pending-join source",
    }),
    [],
  );
  // Red: keeping the join unsplit when inserting after the source fails.
  const unsplit = await xml.wordPackage({
    body: `<w:p><w:r><w:t>alpha beta</w:t></w:r></w:p><w:p><w:r><w:t>gamma</w:t></w:r></w:p>`,
  });
  const { rejected: _rejected, ...preSrcDirect } = preSrc;
  await assert.rejects(
    assertSavedOutcome({
      reopened: await openReviewer(unsplit),
      pre: { ...preSrcDirect, mode: "direct" },
      operation: insSrc,
      applied: true,
      context: "unsplit join on source insert",
    }),
    /block texts differ/u,
  );

  // 3. insertAfterBlock on pending-join source with empty destination lands after survivor.
  const emptyDest = await xml.wordPackage({
    body: `<w:p><w:r><w:t>alpha</w:t></w:r></w:p><w:p/>`,
  });
  const revEmpty = await openReviewer(emptyDest);
  const [e0] = rowsOf(revEmpty);
  assert.ok(e0);
  assert.equal(
    revEmpty.applyDocumentOperations(
      coreBatch(
        [
          {
            id: "m3",
            type: "mergeBlockWithNext",
            blockId: e0.id,
            separator: "",
          },
        ],
        "tracked-changes",
      ) as never,
      { undefinedReferences: "refuse" },
    ).applied.length,
    1,
  );
  const preEmpty = await capture(revEmpty, "tracked-changes");
  const insEmpty = {
    id: "i3",
    type: "insertAfterBlock",
    blockId: e0.id,
    text: "gamma",
  };
  assert.equal(
    revEmpty.applyDocumentOperations(
      coreBatch([insEmpty], "tracked-changes") as never,
      { undefinedReferences: "refuse" },
    ).applied.length,
    1,
  );
  assert.deepEqual(
    await assertSavedOutcome({
      reopened: await openReviewer(new Uint8Array(await revEmpty.toBuffer())),
      pre: preEmpty,
      operation: insEmpty,
      applied: true,
      context: "insertAfterBlock on pending-join source with empty destination",
    }),
    [],
  );
});
