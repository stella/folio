/**
 * Focused invariants for tracked deletion/replacement of inline content
 * controls (`w:sdt`), locked-control boundary preservation when emptying a
 * parent control, table row/column insertions beside locked controls, and
 * revising the same author's own pending tracked insertion.
 */
import { describe, expect, test } from "bun:test";

import {
  applyDocumentOps,
  compileEditorIntent,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
} from "@stll/docx-core/ops";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { setContentControlContent } from "../content-controls/mutateContentControls";
import { createDocx } from "../docx/rezip";
import { unzipDocx } from "../docx/unzip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { Document, ParagraphContent } from "../types/document";

const collectText = (value: unknown): string => {
  if (Array.isArray(value)) return value.map(collectText).join("");
  if (typeof value !== "object" || value === null) return "";
  if (Reflect.get(value, "type") === "text")
    return String(Reflect.get(value, "text"));
  return Object.values(value).map(collectText).join("");
};

const collectRevisionIds = (
  value: unknown,
  ids = new Set<number>(),
): number[] => {
  if (Array.isArray(value)) {
    for (const item of value) collectRevisionIds(item, ids);
  } else if (typeof value === "object" && value !== null) {
    const info: unknown = Reflect.get(value, "info");
    if (typeof info === "object" && info !== null) {
      const id: unknown = Reflect.get(info, "id");
      if (typeof id === "number") ids.add(id);
    }
    for (const child of Object.values(value)) collectRevisionIds(child, ids);
  }
  return [...ids];
};

describe("tracked deletion of whole inline content controls", () => {
  test("tracked paragraph deletion wraps whole inline w:sdt inside w:del so accept removes both and reject restores both", async () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                { type: "run", content: [{ type: "text", text: "Lead." }] },
              ],
            },
            {
              type: "paragraph",
              paraId: "00000002",
              content: [
                {
                  type: "inlineSdt",
                  properties: {
                    sdtType: "richText",
                    id: 7,
                    tag: "clause",
                  },
                  content: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "Whole inline control" }],
                    },
                  ],
                },
              ],
            },
            {
              type: "paragraph",
              paraId: "00000003",
              content: [
                { type: "run", content: [{ type: "text", text: "Tail." }] },
              ],
            },
          ],
        },
      },
    };

    const reviewer = await FolioDocxReviewer.fromBuffer(await createDocx(doc), {
      author: "Reviewer",
      session: "canonical",
    });
    const target = reviewer.snapshot().blocks.at(1);
    if (target === undefined) throw new Error("Missing target paragraph");

    const result = reviewer.applyOperations(
      [{ id: "del", type: "deleteBlock", blockId: target.id }],
      {
        snapshot: reviewer.snapshot(),
        mode: "tracked-changes",
        undefinedReferences: "refuse",
      },
    );
    expect(result.skipped).toEqual([]);

    const deletedParagraph = reviewer
      .toDocument()
      .package.document.content.at(1);
    expect(deletedParagraph?.type).toBe("paragraph");
    if (deletedParagraph?.type !== "paragraph") return;
    expect(deletedParagraph.pPrMark?.kind).toBe("del");
    const [wrapper] = deletedParagraph.content;
    expect(wrapper?.type).toBe("deletion");
    if (wrapper?.type === "deletion") {
      expect(wrapper.content.at(0)?.type).toBe("inlineSdt");
    }

    const saved = await reviewer.toBuffer();
    const xml = (await unzipDocx(saved)).documentXml ?? "";
    expect(xml).toMatch(
      /<w:del [^>]*><w:sdt><w:sdtPr>[\s\S]*?<\/w:sdt><\/w:del>/u,
    );

    const accepted = await FolioDocxReviewer.fromBuffer(saved, {
      author: "Reviewer",
      session: "canonical",
    });
    accepted.acceptAll();
    expect(accepted.getContent().map(({ text }) => text)).toEqual([
      "Lead.",
      "Tail.",
    ]);
    expect(
      accepted
        .toDocument()
        .package.document.content.some(
          (block) =>
            block.type === "paragraph" &&
            block.content.some((n) => n.type === "inlineSdt"),
        ),
    ).toBe(false);

    const rejected = await FolioDocxReviewer.fromBuffer(saved, {
      author: "Reviewer",
      session: "canonical",
    });
    rejected.rejectAll();
    expect(rejected.getContent().map(({ text }) => text)).toEqual([
      "Lead.",
      "Whole inline control",
      "Tail.",
    ]);
    const restored = rejected.toDocument().package.document.content.at(1);
    expect(
      restored?.type === "paragraph" &&
        restored.content.at(0)?.type === "inlineSdt",
    ).toBe(true);
  });
});

describe("tracked paragraph break replacing a whole inline prompt control", () => {
  test("allows a tracked paragraph break over a whole inline w:showingPlcHdr control even with a trailing boundary", () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                { type: "bookmarkStart", id: 3, name: "span" },
                { type: "run", content: [{ type: "text", text: "Intro: " }] },
                {
                  type: "inlineSdt",
                  properties: {
                    sdtType: "richText",
                    id: 9,
                    tag: "prompt",
                    showingPlaceholder: true,
                  },
                  content: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "Enter text" }],
                    },
                    { type: "bookmarkEnd", id: 3 },
                  ],
                },
                { type: "run", content: [{ type: "text", text: " end." }] },
              ],
            },
          ],
        },
      },
    };

    const intent = {
      type: "splitParagraph" as const,
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 7 },
      to: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 17 },
      newBlockId: "00000002",
    };
    const compiled = compileEditorIntent(doc, {
      intent,
      mode: {
        type: "suggesting",
        revision: { id: 10, author: "Editor", date: "2026-01-01T00:00:00Z" },
        newIds: {
          revision: Array.from({ length: 40 }, (_, i) => 11 + i),
          control: [100, 101],
        },
      },
    });
    expect(compiled.isOk()).toBe(true);
    if (compiled.isErr()) return;

    const applied = applyDocumentOps(doc, compiled.value.ops);
    expect(applied.isOk()).toBe(true);
    if (applied.isErr()) return;
    const edited = applied.value.document;
    expect(edited.package.document.content).toHaveLength(2);

    const revIds = collectRevisionIds(edited.package.document.content);
    const accepted = applyDocumentOps(edited, [
      {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: revIds,
        decision: REVISION_DECISIONS.ACCEPT,
      },
    ]);
    expect(accepted.isOk()).toBe(true);
    if (accepted.isOk()) {
      expect(
        accepted.value.document.package.document.content.map((b) =>
          collectText(b),
        ),
      ).toEqual(["Intro: ", " end."]);
    }

    const rejected = applyDocumentOps(edited, [
      {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: revIds,
        decision: REVISION_DECISIONS.REJECT,
      },
    ]);
    expect(rejected.isOk()).toBe(true);
    if (rejected.isOk()) {
      expect(
        rejected.value.document.package.document.content.map((b) =>
          collectText(b),
        ),
      ).toEqual(["Intro: Enter text end."]);
    }
  });
});

describe("emptying a parent content control preserves nested locked controls and crossing boundaries", () => {
  test("emptying a parent blockSdt keeps nested locked SDTs and crossing bookmark/comment ends intact", () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                { type: "bookmarkStart", id: 1, name: "crossBm" },
                { type: "commentRangeStart", id: 4 },
                { type: "run", content: [{ type: "text", text: "Outside" }] },
              ],
            },
            {
              type: "blockSdt",
              properties: { sdtType: "richText", id: 10, tag: "parent" },
              content: [
                {
                  type: "paragraph",
                  paraId: "00000002",
                  content: [
                    { type: "bookmarkStart", id: 2, name: "localBm" },
                    {
                      type: "run",
                      content: [{ type: "text", text: "Removable text" }],
                    },
                    { type: "bookmarkEnd", id: 2 },
                    {
                      type: "inlineSdt",
                      properties: {
                        sdtType: "richText",
                        id: 12,
                        tag: "nestedInline",
                        lock: "sdtContentLocked",
                      },
                      content: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "Locked inline" }],
                        },
                      ],
                    },
                    { type: "bookmarkEnd", id: 1 },
                    { type: "commentRangeEnd", id: 4 },
                    { type: "commentReference", id: 4 },
                  ],
                },
                {
                  type: "blockSdt",
                  properties: {
                    sdtType: "richText",
                    id: 11,
                    tag: "nestedBlock",
                    lock: "sdtLocked",
                  },
                  content: [
                    {
                      type: "paragraph",
                      paraId: "00000003",
                      content: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "Locked block" }],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const emptied = setContentControlContent(doc, { tag: "parent" }, "");
    const parent = emptied.package.document.content.at(1);
    expect(parent?.type).toBe("blockSdt");
    if (parent?.type !== "blockSdt") return;

    const firstParagraph = parent.content.find((b) => b.type === "paragraph");
    expect(firstParagraph?.type).toBe("paragraph");
    if (firstParagraph?.type === "paragraph") {
      expect(
        firstParagraph.content.some(
          (n) => n.type === "inlineSdt" && n.properties.tag === "nestedInline",
        ),
      ).toBe(true);
      expect(
        firstParagraph.content.some(
          (n) => n.type === "bookmarkEnd" && n.id === 1,
        ),
      ).toBe(true);
      expect(
        firstParagraph.content.some(
          (n) => n.type === "commentRangeEnd" && n.id === 4,
        ),
      ).toBe(true);
      expect(
        firstParagraph.content.some(
          (n) => n.type === "commentReference" && n.id === 4,
        ),
      ).toBe(true);
      // Local bookmark wholly inside the emptied parent is removed.
      expect(
        firstParagraph.content.some(
          (n) =>
            (n.type === "bookmarkStart" || n.type === "bookmarkEnd") &&
            n.id === 2,
        ),
      ).toBe(false);
    }

    const nestedBlock = parent.content.find(
      (b) => b.type === "blockSdt" && b.properties.tag === "nestedBlock",
    );
    expect(nestedBlock).toBeDefined();
    expect(collectText(nestedBlock)).toBe("Locked block");
  });

  test("emptying a parent blockSdt preserves bookmark partner across retained locked subtree, revision wrapper, original order, and avoids duplicating controls already in replacement", () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: "blockSdt",
              properties: { sdtType: "richText", id: 20, tag: "parent" },
              content: [
                {
                  type: "paragraph",
                  paraId: "00000010",
                  content: [
                    { type: "bookmarkStart", id: 9, name: "intoLocked" },
                    {
                      type: "run",
                      content: [{ type: "text", text: "Drop me" }],
                    },
                  ],
                },
                {
                  type: "blockSdt",
                  properties: {
                    sdtType: "richText",
                    id: 21,
                    tag: "firstLocked",
                    lock: "sdtLocked",
                  },
                  content: [
                    {
                      type: "paragraph",
                      paraId: "00000011",
                      content: [
                        { type: "run", content: [{ type: "text", text: "A" }] },
                        { type: "bookmarkEnd", id: 9 },
                      ],
                    },
                  ],
                },
                {
                  type: "paragraph",
                  paraId: "00000012",
                  content: [
                    {
                      type: "deletion",
                      info: {
                        id: 42,
                        author: "Reviewer",
                        date: "2026-01-01T00:00:00Z",
                      },
                      content: [
                        {
                          type: "inlineSdt",
                          properties: {
                            sdtType: "richText",
                            id: 22,
                            tag: "secondLocked",
                            lock: "sdtLocked",
                          },
                          content: [
                            {
                              type: "run",
                              content: [{ type: "text", text: "B" }],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const emptied = setContentControlContent(doc, { tag: "parent" }, "");
    const parent = emptied.package.document.content.at(0);
    expect(parent?.type).toBe("blockSdt");
    if (parent?.type !== "blockSdt") return;

    // Order is preserved: bookmarkStart paragraph, then firstLocked ("A"), then secondLocked ("B") inside its w:del wrapper.
    expect(parent.content).toHaveLength(3);
    const first = parent.content.at(0);
    expect(
      first?.type === "paragraph" &&
        first.content.some((n) => n.type === "bookmarkStart" && n.id === 9),
    ).toBe(true);
    const second = parent.content.at(1);
    expect(
      second?.type === "blockSdt" && second.properties.tag === "firstLocked",
    ).toBe(true);
    const third = parent.content.at(2);
    expect(third?.type).toBe("paragraph");
    if (third?.type === "paragraph") {
      const [del] = third.content;
      expect(del?.type).toBe("deletion");
      if (del?.type === "deletion") {
        expect(del.info.id).toBe(42);
        expect(del.content.at(0)?.type).toBe("inlineSdt");
      }
    }

    // Passing the control's own content as replacement does not duplicate locked controls or crossing markers.
    const origParent = doc.package.document.content.at(0);
    if (origParent?.type !== "blockSdt") return;
    const sameContent = setContentControlContent(
      doc,
      { tag: "parent" },
      origParent.content,
    );
    const sameParent = sameContent.package.document.content.at(0);
    expect(sameParent?.type).toBe("blockSdt");
    if (sameParent?.type === "blockSdt") {
      expect(
        sameParent.content.filter(
          (b) => b.type === "blockSdt" && b.properties.tag === "firstLocked",
        ),
      ).toHaveLength(1);
    }

    // Replacing with only locked child #21 (holding bookmarkEnd 9) places retained bookmarkStart 9 BEFORE #21.
    const lockedChild = origParent.content.at(1);
    if (lockedChild?.type !== "blockSdt") return;
    const partialReplacement = setContentControlContent(
      doc,
      { tag: "parent" },
      [lockedChild],
    );
    const partialParent = partialReplacement.package.document.content.at(0);
    expect(partialParent?.type).toBe("blockSdt");
    if (partialParent?.type === "blockSdt") {
      const startIndex = partialParent.content.findIndex(
        (b) =>
          b.type === "paragraph" &&
          b.content.some((n) => n.type === "bookmarkStart" && n.id === 9),
      );
      const childIndex = partialParent.content.findIndex(
        (b) => b.type === "blockSdt" && b.properties.tag === "firstLocked",
      );
      expect(startIndex).toBeGreaterThanOrEqual(0);
      expect(childIndex).toBeGreaterThan(startIndex);
    }
  });

  test("preserves distinct anonymous locked siblings and tables with removal-locked row controls", () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: "blockSdt",
              properties: { sdtType: "richText", id: 30, tag: "parent" },
              content: [
                {
                  type: "blockSdt",
                  properties: { sdtType: "richText", lock: "sdtLocked" },
                  content: [
                    {
                      type: "paragraph",
                      content: [
                        { type: "run", content: [{ type: "text", text: "A" }] },
                      ],
                    },
                  ],
                },
                {
                  type: "blockSdt",
                  properties: { sdtType: "richText", lock: "sdtLocked" },
                  content: [
                    {
                      type: "paragraph",
                      content: [
                        { type: "run", content: [{ type: "text", text: "B" }] },
                      ],
                    },
                  ],
                },
                {
                  type: "table",
                  rows: [
                    {
                      type: "tableRow",
                      contentControls: [
                        { sdtType: "richText", id: 31, lock: "sdtLocked" },
                      ],
                      cells: [
                        {
                          type: "tableCell",
                          content: [
                            {
                              type: "paragraph",
                              content: [
                                {
                                  type: "run",
                                  content: [{ type: "text", text: "RowCell" }],
                                },
                              ],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const origParent = doc.package.document.content.at(0);
    if (origParent?.type !== "blockSdt") return;
    const onlyFirstAnon = origParent.content.at(0);
    if (!onlyFirstAnon) return;
    const replaced = setContentControlContent(doc, { tag: "parent" }, [
      onlyFirstAnon,
    ]);
    const nextParent = replaced.package.document.content.at(0);
    expect(nextParent?.type).toBe("blockSdt");
    if (nextParent?.type !== "blockSdt") return;
    // Both "A" (from replacement) and "B" (retained) plus the row-locked table survive.
    expect(collectText(nextParent)).toBe("ABRowCell");
    expect(nextParent.content.some((b) => b.type === "table")).toBe(true);
  });

  test("refuses a paragraph break over an inner prompt SDT when enclosed inside an outer inline SDT", () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                { type: "bookmarkStart", id: 3, name: "span" },
                {
                  type: "inlineSdt",
                  properties: { sdtType: "richText", id: 8, tag: "outer" },
                  content: [
                    { type: "run", content: [{ type: "text", text: "A" }] },
                    {
                      type: "inlineSdt",
                      properties: {
                        sdtType: "richText",
                        id: 9,
                        tag: "prompt",
                        showingPlaceholder: true,
                      },
                      content: [
                        { type: "run", content: [{ type: "text", text: "X" }] },
                        { type: "bookmarkEnd", id: 3 },
                      ],
                    },
                    { type: "run", content: [{ type: "text", text: "B" }] },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const compiled = compileEditorIntent(doc, {
      intent: {
        type: "splitParagraph",
        at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 1 },
        to: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 2 },
        newBlockId: "00000002",
      },
      mode: {
        type: "suggesting",
        revision: { id: 10, author: "Editor", date: "2026-01-01T00:00:00Z" },
        newIds: { revision: [11, 12, 13], control: [100, 101] },
      },
    });
    expect(compiled.isErr()).toBe(true);
    if (compiled.isErr()) {
      expect(compiled.error.message).toContain('"outer"');
    }
  });

  test("direct emptying of a parent inlineSdt keeps nested locked inlineSdt and crossing bookmarkEnd intact", async () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                { type: "bookmarkStart", id: 1, name: "cross" },
                { type: "run", content: [{ type: "text", text: "Before " }] },
                {
                  type: "inlineSdt",
                  properties: { sdtType: "richText", id: 10, tag: "parent" },
                  content: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "Outer " }],
                    },
                    {
                      type: "inlineSdt",
                      properties: {
                        sdtType: "richText",
                        id: 11,
                        tag: "nested",
                        lock: "sdtLocked",
                      },
                      content: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "Locked" }],
                        },
                      ],
                    },
                    { type: "bookmarkEnd", id: 1 },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const reviewer = await FolioDocxReviewer.fromBuffer(await createDocx(doc), {
      author: "Editor",
      session: "canonical",
    });
    const [block] = reviewer.snapshot().blocks;
    if (block === undefined) throw new Error("Missing paragraph");
    const res = reviewer.applyOperations(
      [
        {
          id: "clear",
          type: "replaceInBlock",
          blockId: block.id,
          find: "Outer Locked",
          replace: "",
        },
      ],
      { mode: "direct", undefinedReferences: "refuse" },
    );
    expect(res.skipped).toEqual([]);

    const paragraph = reviewer.toDocument().package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") return;
    const parent = paragraph.content.find(
      (n): n is Extract<ParagraphContent, { type: "inlineSdt" }> =>
        n.type === "inlineSdt" && n.properties.tag === "parent",
    );
    expect(parent).toBeDefined();
    expect(
      parent?.content.some(
        (n) => n.type === "inlineSdt" && n.properties.tag === "nested",
      ),
    ).toBe(true);
    expect(
      parent?.content.some((n) => n.type === "bookmarkEnd" && n.id === 1),
    ).toBe(true);
  });
});

describe("table row and column inserts beside locked content controls", () => {
  test.each(["direct", "tracked-changes"] as const)(
    "inserting rows and columns beside locked inline and block SDTs succeeds (%s)",
    async (mode) => {
      const doc: Document = {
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
                            type: "blockSdt",
                            properties: {
                              sdtType: "richText",
                              id: 21,
                              lock: "sdtContentLocked",
                            },
                            content: [
                              {
                                type: "paragraph",
                                paraId: "00000001",
                                content: [
                                  {
                                    type: "run",
                                    content: [
                                      { type: "text", text: "Locked block" },
                                    ],
                                  },
                                ],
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
                            paraId: "00000002",
                            content: [
                              {
                                type: "inlineSdt",
                                properties: {
                                  sdtType: "richText",
                                  id: 22,
                                  lock: "sdtContentLocked",
                                },
                                content: [
                                  {
                                    type: "run",
                                    content: [
                                      { type: "text", text: "Locked inline" },
                                    ],
                                  },
                                ],
                              },
                            ],
                          },
                        ],
                      },
                    ],
                  },
                ],
              },
              {
                type: "paragraph",
                paraId: "00000003",
                content: [
                  { type: "run", content: [{ type: "text", text: "After." }] },
                ],
              },
            ],
          },
        },
      };

      const reviewer = await FolioDocxReviewer.fromBuffer(
        await createDocx(doc),
        {
          author: "Editor",
          session: "canonical",
        },
      );
      const blocks = reviewer.snapshot().blocks;
      const cellBlock = blocks.at(0);
      if (cellBlock === undefined) throw new Error("Missing cell block");

      const rowRes = reviewer.applyOperations(
        [
          {
            id: "rowAfter",
            type: "insertTableRow",
            blockId: cellBlock.id,
            position: "after",
          },
        ],
        { mode, undefinedReferences: "refuse" },
      );
      expect(rowRes.skipped).toEqual([]);

      const colRes = reviewer.applyOperations(
        [
          {
            id: "colAfter",
            type: "insertTableColumn",
            blockId: cellBlock.id,
            position: "after",
          },
        ],
        { mode, undefinedReferences: "refuse" },
      );
      expect(colRes.skipped).toEqual([]);

      const table = reviewer.toDocument().package.document.content.at(0);
      expect(table?.type).toBe("table");
      if (table?.type === "table") {
        expect(table.rows).toHaveLength(2);
        expect(table.rows.at(0)?.cells).toHaveLength(3);
      }
    },
  );
});

describe("revising the same author's own pending tracked insertion", () => {
  test("revises and retracts own pending insertion without nesting a deletion inside the insertion", async () => {
    const doc = fromMarkdown("The Seller delivers goods on notice.");
    const reviewer = await FolioDocxReviewer.fromBuffer(await createDocx(doc), {
      author: "Alice",
      session: "canonical",
    });
    const [block] = reviewer.snapshot().blocks;
    if (block === undefined) throw new Error("Missing paragraph");

    const inserted = reviewer.applyOperations(
      [
        {
          id: "ins",
          type: "replaceInBlock",
          blockId: block.id,
          find: "delivers",
          replace: "delivers promptly",
        },
      ],
      { mode: "tracked-changes", undefinedReferences: "refuse" },
    );
    expect(inserted.skipped).toEqual([]);

    const revised = reviewer.applyOperations(
      [
        {
          id: "revise",
          type: "replaceInBlock",
          blockId: block.id,
          find: "promptly",
          replace: "immediately",
        },
      ],
      { mode: "tracked-changes", undefinedReferences: "refuse" },
    );
    expect(revised.skipped).toEqual([]);

    const paragraph = reviewer.toDocument().package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") return;
    const insertions = paragraph.content.filter((n) => n.type === "insertion");
    expect(insertions).toHaveLength(1);
    expect(collectText(insertions.at(0))).toBe(" immediately");
    expect(paragraph.content.some((n) => n.type === "deletion")).toBe(false);

    const retracted = reviewer.applyOperations(
      [
        {
          id: "retract",
          type: "replaceInBlock",
          blockId: block.id,
          find: " immediately",
          replace: "",
        },
      ],
      { mode: "tracked-changes", undefinedReferences: "refuse" },
    );
    expect(retracted.skipped).toEqual([]);
    const afterRetract = reviewer.toDocument().package.document.content.at(0);
    expect(afterRetract?.type).toBe("paragraph");
    if (afterRetract?.type === "paragraph") {
      expect(
        afterRetract.content.some(
          (n) => n.type === "insertion" || n.type === "deletion",
        ),
      ).toBe(false);
      expect(collectText(afterRetract)).toBe(
        "The Seller delivers goods on notice.",
      );
    }
  });
});
