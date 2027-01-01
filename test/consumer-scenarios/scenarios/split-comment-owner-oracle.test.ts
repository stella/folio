import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

import { ZipArchive } from "@stll/docx-core/zip";
import { createDocx, parseDocx } from "@stll/folio-core/server";

import { openReviewer, toArrayBuffer } from "../support/documents.ts";
import { parseFlowFile } from "../support/flow-file.ts";
import { runFlowFile, vacuousSteps } from "../support/fuzz.ts";
import {
  assertSavedCommentRangesMatch,
  capture,
  compareComments,
  expectOperation,
  modelOf,
  pointCommentIdsOf,
} from "../support/oracle.ts";

const cases = [
  {
    file: "issue-1842-comment-on-split-note-tail.json",
    story: { type: "footnote", noteId: 1 },
    applied: [2, 1, 1],
    replaced: "the",
  },
  {
    file: "issue-1842-comment-on-split-replacement-tail.json",
    story: { type: "main" },
    applied: [1, 1, 1, 1],
    replaced: "Schedule",
  },
] as const;

const readFlow = (file: string) =>
  parseFlowFile(
    JSON.parse(
      readFileSync(new URL(`../flows/${file}`, import.meta.url), "utf8"),
    ),
  );

const appliedCounts = (run: Awaited<ReturnType<typeof runFlowFile>>) =>
  run.effects.map((effect) => {
    assert.equal(effect.type, "batch");
    if (effect.type !== "batch")
      assert.fail("Every saved step must apply a batch");
    return effect.applied;
  });

for (const { file, story, applied, replaced } of cases)
  test(`${file} keeps the replaced words' thread rejectable through the split and the tail deletion`, async () => {
    const flow = readFlow(file);
    let commentId: number | undefined;
    const observed = new Set<number>();
    const run = await runFlowFile(flow, {
      checks: [
        {
          name: "replaced comment ownership",
          check: async ({ flow: current, index }) => {
            if (index < flow.steps.length - 2) return;
            observed.add(index);
            const snapshot = await capture(
              current.reviewer,
              "tracked-changes",
              { story },
            );
            // The comment went with the words the replacement deleted: no
            // accepted owner holds it, and its live thread stays rejectable.
            assert.deepEqual(snapshot.comments, []);
            assert.equal(snapshot.liveComments.length, 1);
            const live = snapshot.liveComments.at(0);
            assert.ok(live);
            assert.equal(live.anchor, replaced);
            commentId ??= live.id;
            assert.equal(live.id, commentId);
          },
        },
      ],
    });
    assert.deepEqual(vacuousSteps(run), []);
    assert.deepEqual(appliedCounts(run), applied);
    assert.deepEqual(
      [...observed],
      [flow.steps.length - 2, flow.steps.length - 1],
    );
  });

test("a differing live locator cannot excuse unrelated accepted comment loss", () => {
  const source = {
    id: "412DDC7F",
    text: "retained prefix",
    kind: "paragraph",
  } as const;
  const tail = { id: "483CD5EB", text: "updated", kind: "paragraph" } as const;
  const model = modelOf([source, tail]);
  expectOperation(model, { type: "deleteBlock", blockId: tail.id });
  const comment = {
    id: 1,
    text: "Keep the prefix",
    anchor: source.text,
    blockId: source.id,
  };
  const live = { ...comment, anchor: tail.text, blockId: tail.id };
  assert.equal(
    compareComments(model, [comment], [], [source], [live], "tracked-changes")
      .length,
    1,
  );
  assert.deepEqual(
    compareComments(
      model,
      [comment],
      [comment],
      [source],
      [live],
      "tracked-changes",
    ),
    [],
  );
});

test("only insertions inside the live range extend the accepted comment", () => {
  const first = { id: "412DDC7F", text: "A", kind: "paragraph" } as const;
  const blank = { ...first, id: "3CEFFC83", text: "" };
  const last = { ...blank, id: "31617F9A" };
  const comment = { id: 1, text: "Check", anchor: "A", blockId: first.id };
  const live = {
    ...comment,
    anchor: "AB",
    range: { start: 0, endBlockId: last.id },
  };
  for (const [blockId, expected] of [
    [blank.id, "AX"],
    [last.id, "A"],
  ] as const) {
    const rows = [first, blank, last];
    const model = modelOf(rows, rows, {
      type: "marked",
      ids: new Set(),
      emptyIds: new Set(),
      deletedContentIds: new Set([last.id]),
    });
    model.mode = "tracked-changes";
    expectOperation(model, { type: "insertAfterBlock", blockId, text: "X" });
    const compare = (anchor: string) =>
      compareComments(
        model,
        [comment],
        [{ ...comment, anchor }],
        rows,
        [live],
        "tracked-changes",
      );
    assert.deepEqual(compare(expected), []);
    assert.equal(compare(expected === "A" ? "AX" : "A").length, 1);
  }
});

test("the marked letter distinguishes repeated quotes in a pending join", () => {
  const source = {
    id: "412DDC7F",
    text: "the tail",
    kind: "paragraph",
  } as const;
  const last = { ...source, id: "31617F9A", text: "." };
  const joined = { ...last, text: source.text + last.text };
  const model = modelOf([joined], [source, last], {
    type: "marked",
    ids: new Set([source.id]),
    emptyIds: new Set(),
  });
  model.mode = "tracked-changes";
  expectOperation(model, {
    type: "replaceInBlock",
    blockId: source.id,
    find: "tail",
    replace: "the Customer",
  });
  expectOperation(model, {
    type: "insertTable",
    blockId: last.id,
    rows: [["A"]],
  });
  const comment = { id: 1, text: "Check", anchor: "t", blockId: joined.id };
  for (const start of [0, 4]) {
    const live = {
      ...comment,
      anchor: "today",
      blockId: source.id,
      range: { start, endBlockId: source.id },
    };
    const compare = (kept: boolean) =>
      compareComments(
        model,
        [comment],
        kept ? [comment] : [],
        [joined],
        [live],
        "tracked-changes",
      );
    assert.deepEqual(compare(start === 0), []);
    assert.equal(compare(start !== 0).length, 1);
  }
});

test("assertSavedCommentRangesMatch fails when live range differs from saved commentRangeStart/End", async () => {
  const flow = readFlow("issue-5127-2a33f95b2ef5aa10.json");
  let checked = false;
  await runFlowFile(flow, {
    checks: [
      {
        name: "saved comment range mismatch fails",
        check: async ({ flow: current, index }) => {
          if (index !== 0) return;
          const bytes = new Uint8Array(await current.reviewer.toBuffer());
          const snapshot = await capture(current.reviewer, "tracked-changes", {
            story: { type: "main" },
          });
          const withRange = snapshot.liveComments.find(
            (comment) => comment.range !== undefined,
          );
          assert.ok(withRange?.range);
          checked = true;
          // Exact live range passes.
          await assertSavedCommentRangesMatch(bytes, { type: "main" }, [
            withRange,
          ]);
          // Wrong start offset fails.
          await assert.rejects(
            assertSavedCommentRangesMatch(bytes, { type: "main" }, [
              {
                ...withRange,
                range: {
                  ...withRange.range,
                  start: withRange.range.start + 1,
                },
              },
            ]),
            /start offset.*differs from saved commentRangeStart/u,
          );
          // Wrong end paragraph fails.
          await assert.rejects(
            assertSavedCommentRangesMatch(bytes, { type: "main" }, [
              {
                ...withRange,
                range: {
                  ...withRange.range,
                  endBlockId: `${withRange.range.endBlockId}-wrong`,
                },
              },
            ]),
            /end paragraph.*differs from saved commentRangeEnd/u,
          );
          // Missing both commentRangeStart and commentRangeEnd fails.
          await assert.rejects(
            assertSavedCommentRangesMatch(bytes, { type: "main" }, [
              {
                ...withRange,
                id: 999_999,
              },
            ]),
            /missing commentRangeStart or commentRangeEnd/u,
          );
        },
      },
    ],
  });
  assert.equal(checked, true);
});

test("compareComments rejects a comment moved to an unrelated paragraph with matching extended quote", () => {
  const row = (id: string, text: string) => ({
    id,
    kind: "paragraph" as const,
    text,
  });
  const rowA = row("A", "A");
  const rowBlank = row("BLANK", "");
  const rowB = row("B", "");
  const rowAX = row("AX", "AX");
  const model = modelOf(
    [rowA, rowBlank, rowB, rowAX],
    [rowA, rowBlank, rowB, rowAX],
    {
      type: "marked",
      ids: new Set(["B"]),
      emptyIds: new Set(["B"]),
      deletedContentIds: new Set(["B"]),
    },
  );
  model.mode = "tracked-changes";
  expectOperation(model, {
    type: "insertAfterBlock",
    blockId: "BLANK",
    text: "X",
  });
  const before = {
    id: 1,
    text: "Note",
    blockId: "A",
    anchor: "A",
  };
  const live = {
    ...before,
    anchor: "AB",
    range: { start: 0, endBlockId: "B" },
  };
  const afterRows = [rowA, row("X", "X"), rowAX];
  // Anchored to surviving A with extended quote "AX": passes.
  assert.deepEqual(
    compareComments(
      model,
      [before],
      [{ id: 1, text: "Note", blockId: "A", anchor: "AX" }],
      afterRows,
      [live],
      "tracked-changes",
    ),
    [],
  );
  // Same ID, body, and quote "AX" anchored to unrelated AX paragraph: must fail.
  const wrongOwner = compareComments(
    model,
    [before],
    [{ id: 1, text: "Note", blockId: "AX", anchor: "AX" }],
    afterRows,
    [live],
    "tracked-changes",
  );
  assert.equal(wrongOwner.length, 1);
});

test("assertSavedCommentRangesMatch checks paragraphs without authored paraIds and rejects a one-letter shift", async () => {
  const buildUnnamed = async (prefix: string, marked: string) => {
    const zip = await ZipArchive.read(
      await createDocx({
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                content: [
                  { type: "run", content: [{ type: "text", text: prefix }] },
                  { type: "commentRangeStart", id: 0 },
                  { type: "run", content: [{ type: "text", text: marked }] },
                  { type: "commentRangeEnd", id: 0 },
                  { type: "commentReference", id: 0 },
                  { type: "run", content: [{ type: "text", text: " gamma" }] },
                ],
              },
            ],
            comments: [
              {
                id: 0,
                author: "Reviewer",
                content: [
                  {
                    type: "paragraph",
                    content: [
                      {
                        type: "run",
                        content: [{ type: "text", text: "Check" }],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        },
      }),
    );
    const xml = await zip.entry("word/document.xml")?.text();
    assert.ok(xml !== undefined);
    zip.set(
      "word/document.xml",
      xml.replace(/\s(?:w14:paraId|w14:textId)="[^"]*"/gu, ""),
    );
    return new Uint8Array(await zip.generate({ compression: "store" }));
  };

  const bytes = await buildUnnamed("Alpha ", "beta");
  const rawParsed = await parseDocx(toArrayBuffer(bytes), {
    preloadFonts: false,
  });
  const firstBlock = rawParsed.package.document.content[0];
  assert.equal(
    firstBlock?.type === "paragraph" ? firstBlock.paraId : "missing",
    undefined,
  );

  const reviewer = await openReviewer(bytes);
  const snapshot = await capture(reviewer, "tracked-changes", {
    story: { type: "main" },
  });
  const live = snapshot.liveComments.find((comment) => comment.id === 0);
  assert.ok(live?.range);
  assert.equal(live.range.start, 6);

  // Saved bytes without authored w14:paraId pass when the range matches.
  await assertSavedCommentRangesMatch(bytes, { type: "main" }, [live]);

  // Shifting the expected start offset by one letter against the unnamed paragraph fails with the exact saved offset (6).
  await assert.rejects(
    assertSavedCommentRangesMatch(bytes, { type: "main" }, [
      { ...live, range: { ...live.range, start: live.range.start + 1 } },
    ]),
    /start offset \(7\) differs from saved commentRangeStart \(6\)/u,
  );

  // Moving the saved commentRangeStart by one letter in the unnamed file also fails.
  const shifted = await buildUnnamed("Alpha b", "eta");
  await assert.rejects(
    assertSavedCommentRangesMatch(shifted, { type: "main" }, [live]),
    /start offset \(6\) differs from saved commentRangeStart/u,
  );

  // Removing both range markers from a range comment while keeping commentReference must fail.
  const droppedMarkers = await (async () => {
    const zip = await ZipArchive.read(bytes);
    const xml = await zip.entry("word/document.xml")?.text();
    assert.ok(xml !== undefined);
    zip.set(
      "word/document.xml",
      xml.replace(/<w:commentRange(?:Start|End)\b[^>]*\/>/gu, ""),
    );
    return new Uint8Array(await zip.generate({ compression: "store" }));
  })();
  await assert.rejects(
    assertSavedCommentRangesMatch(droppedMarkers, { type: "main" }, [live]),
    /missing commentRangeStart or commentRangeEnd/u,
  );
});

test("assertSavedCommentRangesMatch rejects a table-row commentRangeEnd moved to another cell", async () => {
  const buildTableRowMarker = async (endAfterCell: 1 | 2) => {
    const zip = await ZipArchive.read(
      await createDocx({
        package: {
          document: {
            content: [
              {
                type: "table",
                rows: [
                  {
                    type: "tableRow",
                    cells: [
                      {
                        type: "tableCell",
                        content: [
                          {
                            type: "paragraph",
                            content: [
                              { type: "commentRangeStart", id: 0 },
                              {
                                type: "run",
                                content: [{ type: "text", text: "One" }],
                              },
                              { type: "commentRangeEnd", id: 0 },
                            ],
                          },
                        ],
                      },
                      {
                        type: "tableCell",
                        content: [
                          {
                            type: "paragraph",
                            content: [
                              {
                                type: "run",
                                content: [{ type: "text", text: "Two" }],
                              },
                            ],
                          },
                        ],
                      },
                      {
                        type: "tableCell",
                        content: [
                          {
                            type: "paragraph",
                            content: [
                              {
                                type: "run",
                                content: [{ type: "text", text: "Three" }],
                              },
                              { type: "commentReference", id: 0 },
                            ],
                          },
                        ],
                      },
                    ],
                  },
                ],
              },
            ],
            comments: [
              {
                id: 0,
                author: "Reviewer",
                content: [
                  {
                    type: "paragraph",
                    content: [
                      {
                        type: "run",
                        content: [{ type: "text", text: "Row span" }],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        },
      }),
    );
    const xml = await zip.entry("word/document.xml")?.text();
    assert.ok(xml !== undefined);
    // Move <w:commentRangeEnd w:id="0"/> out of cell 1 to directly inside <w:tr> after the chosen </w:tc>.
    const withoutEnd = xml.replace(/<w:commentRangeEnd\b[^>]*\/>/gu, "");
    let seen = 0;
    const withRowEnd = withoutEnd.replace(/<\/w:tc>/gu, (match) => {
      seen += 1;
      return seen === endAfterCell
        ? `${match}<w:commentRangeEnd w:id="0"/>`
        : match;
    });
    assert.equal(seen, 3);
    zip.set("word/document.xml", withRowEnd);
    return new Uint8Array(await zip.generate({ compression: "store" }));
  };

  const validBytes = await buildTableRowMarker(1);
  const reviewer = await openReviewer(validBytes);
  const snapshot = await capture(reviewer, "tracked-changes", {
    story: { type: "main" },
  });
  const live = snapshot.liveComments.find((comment) => comment.id === 0);
  assert.ok(live?.range);

  // Exact row-level commentRangeEnd after cell 1 passes.
  await assertSavedCommentRangesMatch(validBytes, { type: "main" }, [live]);

  // Moving the row-level commentRangeEnd to after cell 2 changes the end paragraph and must fail.
  const movedBytes = await buildTableRowMarker(2);
  await assert.rejects(
    assertSavedCommentRangesMatch(movedBytes, { type: "main" }, [live]),
    /end paragraph.*differs from saved commentRangeEnd/u,
  );

  // A foreign-namespace commentRangeEnd between cells must be ignored.
  const foreignMarkerOnly = await (async () => {
    const zip = await ZipArchive.read(validBytes);
    const xml = await zip.entry("word/document.xml")?.text();
    assert.ok(xml !== undefined);
    zip.set(
      "word/document.xml",
      xml.replace(
        /<w:commentRangeEnd\b[^>]*\/>/u,
        '<x:commentRangeEnd xmlns:x="urn:example:foreign" x:id="0" w:id="0"/>',
      ),
    );
    return new Uint8Array(await zip.generate({ compression: "store" }));
  })();
  await assert.rejects(
    assertSavedCommentRangesMatch(foreignMarkerOnly, { type: "main" }, [live]),
    /missing commentRangeStart or commentRangeEnd/u,
  );
});

test("assertSavedCommentRangesMatch and pointCommentIdsOf reject an unpaired commentRangeStart before parseDocx repair", async () => {
  const zip = await ZipArchive.read(
    await createDocx({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "Alpha " }] },
                { type: "commentRangeStart", id: 0 },
                { type: "run", content: [{ type: "text", text: "beta" }] },
                { type: "commentRangeEnd", id: 0 },
                { type: "commentReference", id: 0 },
              ],
            },
          ],
          comments: [
            {
              id: 0,
              author: "Reviewer",
              content: [
                {
                  type: "paragraph",
                  content: [
                    { type: "run", content: [{ type: "text", text: "Point" }] },
                  ],
                },
              ],
            },
          ],
        },
      },
    }),
  );
  const xml = await zip.entry("word/document.xml")?.text();
  assert.ok(xml !== undefined);
  // Bare point comment (no start/end markers) is recognized by pointCommentIdsOf.
  zip.set(
    "word/document.xml",
    xml.replace(/<w:commentRange(?:Start|End)\b[^>]*\/>/gu, ""),
  );
  const pointBytes = new Uint8Array(
    await zip.generate({ compression: "store" }),
  );
  const pointIds = await pointCommentIdsOf(pointBytes);
  assert.equal(pointIds.has(0), true);

  const reviewer = await openReviewer(pointBytes);
  const snapshot = await capture(reviewer, "tracked-changes", {
    story: { type: "main" },
    pointCommentIds: pointIds,
  });
  const live = snapshot.liveComments.find((comment) => comment.id === 0);
  assert.ok(live?.range);

  // Saved bytes with a stray unpaired commentRangeStart plus commentReference
  // must NOT be treated as a point comment even though parseDocx repairs it away.
  zip.set(
    "word/document.xml",
    xml.replace(/<w:commentRangeEnd\b[^>]*\/>/gu, ""),
  );
  const unpairedBytes = new Uint8Array(
    await zip.generate({ compression: "store" }),
  );
  assert.equal((await pointCommentIdsOf(unpairedBytes)).has(0), false);
  await assert.rejects(
    assertSavedCommentRangesMatch(
      unpairedBytes,
      { type: "main" },
      [live],
      pointIds,
    ),
    /missing commentRangeStart or commentRangeEnd/u,
  );
});
