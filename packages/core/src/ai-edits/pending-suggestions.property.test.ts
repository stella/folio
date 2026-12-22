/**
 * The old suggestion/save property checked that proposed text vanished from a
 * DOCX, but had no host-store fixture or rehydration oracle. This property
 * adds that missing export, JSON, reopen, and load sequence; targeted stale
 * cases exercise anchor identity rather than only example text matching.
 */

import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { parseDocx } from "../docx/parser";
import { createDocx, repackDocx } from "../docx/rezip";
import { paragraph } from "../docx/server/build";
import { schema } from "../prosemirror/schema";
import type {
  HeaderFooter,
  Paragraph,
  ParagraphContent,
} from "../types/document";
import { SDT_LOCK_VALUES } from "../types/documentEnumValues";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";
import { FolioPendingSuggestionRegistry } from "./pending-suggestions";
import {
  createFolioAIEditSnapshot,
  createFolioAITextRangeHandle,
} from "./snapshot";

const FIRST_ID = "10000001";
const SECOND_ID = "10000002";
const FIRST_TEXT = "First clause remains.";

const documentBytes = async (
  secondText: string,
  includeSecond = true,
): Promise<ArrayBuffer> => {
  const document = createEmptyDocument();
  document.package.document.content = [
    { ...paragraph(FIRST_TEXT), paraId: FIRST_ID },
    ...(includeSecond ? [{ ...paragraph(secondText), paraId: SECOND_ID }] : []),
  ];
  return createDocx(document);
};

const projection = (reviewer: FolioDocxReviewer) =>
  reviewer.snapshot().blocks.map(({ id, kind, text }) => ({ id, kind, text }));

const stage = async (text: string, replacement: string) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await documentBytes(text),
  );
  const result = reviewer.applyOperations(
    [
      {
        id: "proposal-1",
        type: "replaceInBlock",
        blockId: SECOND_ID,
        find: text,
        replace: replacement,
      },
    ],
    { undefinedReferences: "refuse", mode: "suggested" },
  );
  expect(result.applied).toHaveLength(1);
  const records = JSON.parse(
    JSON.stringify(reviewer.exportPendingSuggestions()),
  );
  expect(records).toHaveLength(1);
  return { reviewer, records };
};

describe("host-persisted pending suggestions", () => {
  test("a stored lowercase anchor reports documentChanged without applying", async () => {
    const document = createEmptyDocument();
    document.package.document.content = [
      { ...paragraph(FIRST_TEXT), paraId: "12ABCDEF" },
    ];
    const bytes = await createDocx(document);
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes);
    reviewer.applyOperations(
      [
        {
          id: "proposal-1",
          type: "replaceInBlock",
          blockId: "12ABCDEF",
          find: "First",
          replace: "New",
        },
      ],
      { undefinedReferences: "refuse", mode: "suggested" },
    );
    const serialized = JSON.stringify(reviewer.exportPendingSuggestions());
    expect(serialized).toContain('"paraId":"12ABCDEF"');
    const records = JSON.parse(serialized.replaceAll("12ABCDEF", "12abcdef"));
    const reopened = await FolioDocxReviewer.fromBuffer(bytes);
    const before = projection(reopened);
    expect(reopened.loadPendingSuggestions(records)).toEqual([
      {
        status: "stale",
        suggestionId: "proposal-1",
        reason: "documentChanged",
      },
    ]);
    expect(projection(reopened)).toEqual(before);
    expect(reopened.exportPendingSuggestions()).toEqual([]);
  });
  test(
    "export, JSON save, reopen, and load restore the live projection",
    async () => {
      await fc.assert(
        fc.asyncProperty(
          fc.stringMatching(/^[A-Za-z]{3,12}$/u),
          fc.stringMatching(/^[A-Za-z]{3,12}$/u),
          async (original, replacement) => {
            fc.pre(original !== replacement);
            const text = `Clause ${original}.`;
            const { reviewer, records } = await stage(
              text,
              `Clause ${replacement}.`,
            );
            const before = projection(reviewer);
            const reopened = await FolioDocxReviewer.fromBuffer(
              await reviewer.toBuffer(),
            );
            expect(projection(reopened)).not.toEqual(before);
            expect(reopened.loadPendingSuggestions(records)).toEqual([
              { status: "restaged", suggestionId: "proposal-1" },
            ]);
            expect(projection(reopened)).toEqual(before);
            expect(reopened.exportPendingSuggestions()).toEqual(records);
            expect(reopened.loadPendingSuggestions(records)).toEqual([
              { status: "restaged", suggestionId: "proposal-1" },
            ]);
            expect(projection(reopened)).toEqual(before);
            expect(reopened.acceptAll().resolved).toBe(0);
            expect(reopened.exportPendingSuggestions()).toEqual(records);
          },
        ),
        propertyConfig({ numRuns: 12, seed: 174496237 }),
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "a story whose paragraphs name no ids restages after a save on both engines",
    async () => {
      const operations = {
        paragraph: (blockId: string) => ({
          id: "proposal-1",
          type: "insertAfterBlock" as const,
          blockId,
          text: "Added clause.",
        }),
        signature: (blockId: string) => ({
          id: "proposal-1",
          type: "insertSignatureTable" as const,
          blockId,
          parties: [{ name: "Party", signatories: [] }],
        }),
      };
      await fc.assert(
        fc.asyncProperty(
          fc.constantFrom(...Object.keys(operations)),
          fc.boolean(),
          fc.stringMatching(/^[A-Za-z]{3,12}$/u),
          async (kind, statesIds, word) => {
            const document = createEmptyDocument();
            document.package.document.content = [
              {
                ...paragraph(FIRST_TEXT),
                ...(statesIds && { paraId: FIRST_ID }),
              },
              {
                ...paragraph(`Clause ${word}.`),
                ...(statesIds && { paraId: SECOND_ID }),
              },
            ];
            const open = async (bytes: ArrayBuffer) =>
              FolioDocxReviewer.fromBuffer(bytes);
            const reviewer = await open(await createDocx(document));
            const anchor = reviewer.snapshot().blocks.at(0)?.id ?? "";
            const operation =
              kind === "signature"
                ? operations.signature(anchor)
                : operations.paragraph(anchor);
            expect(
              reviewer.applyDocumentOperations(
                {
                  version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                  mode: "suggested",
                  operations: [operation],
                },
                { undefinedReferences: "refuse" },
              ).applied,
            ).toHaveLength(1);
            const records = JSON.parse(
              JSON.stringify(reviewer.exportPendingSuggestions()),
            );
            // A restaged insertion mints its paragraphs afresh.
            const texts = (x: FolioDocxReviewer) =>
              x.snapshot().blocks.map((block) => ({
                kind: block.kind,
                text: block.text,
              }));
            const before = texts(reviewer);
            const reopened = await open(await reviewer.toBuffer());
            expect(reopened.loadPendingSuggestions(records)).toEqual([
              { status: "restaged", suggestionId: "proposal-1" },
            ]);
            expect(texts(reopened)).toEqual(before);
            expect(reopened.rejectSuggestion("proposal-1")).toBe(true);
            expect(reopened.snapshot().blocks.map(({ text }) => text)).toEqual([
              FIRST_TEXT,
              `Clause ${word}.`,
            ]);
          },
        ),
        propertyConfig({ numRuns: 16, seed: 1940273 }),
      );
    },
    propertyTestTimeout(60_000),
  );

  test("changed text and deleted anchors stay inert", async () => {
    const { records } = await stage("Second clause.", "Revised clause.");
    const changed = await FolioDocxReviewer.fromBuffer(
      await documentBytes("Changed clause."),
    );
    const changedBefore = projection(changed);
    expect(changed.loadPendingSuggestions(records)).toEqual([
      { status: "stale", suggestionId: "proposal-1", reason: "textChanged" },
    ]);
    expect(projection(changed)).toEqual(changedBefore);
    expect(changed.exportPendingSuggestions()).toEqual([]);

    const deleted = await FolioDocxReviewer.fromBuffer(
      await documentBytes("", false),
    );
    const deletedBefore = projection(deleted);
    expect(deleted.loadPendingSuggestions(records)).toEqual([
      { status: "stale", suggestionId: "proposal-1", reason: "missingAnchor" },
    ]);
    expect(projection(deleted)).toEqual(deletedBefore);
  });

  test("range records retain offsets and the selected-text hash", async () => {
    const text = "Second clause.";
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await documentBytes(text),
    );
    const range = createFolioAITextRangeHandle({
      blockId: SECOND_ID,
      text,
      startOffset: 0,
      endOffset: 6,
    });
    const result = reviewer.applyOperations(
      [
        {
          id: "range-proposal",
          type: "replaceRange",
          range,
          replace: "Revised",
        },
      ],
      {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
        mode: "suggested",
      },
    );
    expect(result.applied).toHaveLength(1);
    const record = reviewer.exportPendingSuggestions().at(0);
    expect(record?.anchor).toMatchObject({
      selectedTextHash: range.selectedTextHash,
      startOffset: range.startOffset,
      endOffset: range.endOffset,
    });
  });

  test("loading retains the original proposal author", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await documentBytes("Second clause."),
      {
        author: "Origin Author",
      },
    );
    const result = reviewer.applyOperations(
      [
        {
          id: "authored",
          type: "replaceInBlock",
          blockId: SECOND_ID,
          find: "Second",
          replace: "Revised",
        },
      ],
      { undefinedReferences: "refuse", mode: "suggested" },
    );
    expect(result.applied).toHaveLength(1);
    const records = JSON.parse(
      JSON.stringify(reviewer.exportPendingSuggestions()),
    );
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
      {
        author: "Review Author",
      },
    );
    expect(reopened.loadPendingSuggestions(records)).toEqual([
      { status: "restaged", suggestionId: "authored" },
    ]);
    expect(new Set(reopened.getChanges().map(({ author }) => author))).toEqual(
      new Set(["Origin Author"]),
    );
  });

  test("sequential proposals in one paragraph replay in order", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await documentBytes("Second clause."),
    );
    for (const [id, find, replace] of [
      ["first-proposal", "Second", "Revised"],
      ["second-proposal", "clause", "section"],
    ]) {
      const result = reviewer.applyOperations(
        [{ id, type: "replaceInBlock", blockId: SECOND_ID, find, replace }],
        {
          snapshot: reviewer.snapshot(),
          undefinedReferences: "refuse",
          mode: "suggested",
        },
      );
      expect(result.applied).toHaveLength(1);
    }
    const records = JSON.parse(
      JSON.stringify(reviewer.exportPendingSuggestions()),
    );
    expect(records).toHaveLength(2);
    const before = projection(reviewer);
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
    );
    expect(reopened.loadPendingSuggestions(records)).toEqual([
      { status: "restaged", suggestionId: "first-proposal" },
      { status: "restaged", suggestionId: "second-proposal" },
    ]);
    expect(projection(reopened)).toEqual(before);
    const loadedInBatches = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
    );
    expect(loadedInBatches.loadPendingSuggestions(records.slice(0, 1))).toEqual(
      [{ status: "restaged", suggestionId: "first-proposal" }],
    );
    expect(loadedInBatches.loadPendingSuggestions(records.slice(1))).toEqual([
      { status: "restaged", suggestionId: "second-proposal" },
    ]);
    expect(projection(loadedInBatches)).toEqual(before);
  });

  test("replay records the comment id allocated by the host", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await documentBytes("Second clause."),
    );
    expect(
      reviewer.applyOperations(
        [
          {
            id: "commented-proposal",
            type: "replaceInBlock",
            blockId: SECOND_ID,
            find: "Second",
            replace: "Revised",
            comment: { text: "Review this edit." },
          },
        ],
        { undefinedReferences: "refuse", mode: "suggested" },
      ).applied,
    ).toHaveLength(1);
    const records = reviewer.exportPendingSuggestions();
    expect(records.at(0)?.commentId).toBeDefined();
    const source = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
    );
    const snapshot = source.snapshot();
    const registry = new FolioPendingSuggestionRegistry();
    let active = false;
    expect(
      registry.loadPendingSuggestions({
        records,
        snapshotForStory: () => snapshot,
        sourceSnapshotForStory: () => snapshot,
        apply: (record) => {
          active = true;
          return {
            applied: [
              {
                id: record.operation.id,
                suggestionId: record.suggestionId,
                commentId: 999,
              },
            ],
            skipped: [],
          };
        },
        activeSuggestionIds: () =>
          new Set(active ? ["commented-proposal"] : []),
      }),
    ).toEqual([{ status: "restaged", suggestionId: "commented-proposal" }]);
    const replayed = registry.exportPendingSuggestions({
      activeSuggestionIds: new Set(["commented-proposal"]),
      snapshotForStory: () => snapshot,
    });
    expect(replayed.at(0)?.commentId).toBe(999);
  });

  test("a formatting-only document change invalidates a saved proposal", async () => {
    const { records } = await stage("Second clause.", "Revised clause.");
    const changed = await FolioDocxReviewer.fromBuffer(
      await documentBytes("Second clause."),
    );
    const range = createFolioAITextRangeHandle({
      blockId: SECOND_ID,
      text: "Second clause.",
      startOffset: 0,
      endOffset: 6,
    });
    expect(
      changed.applyOperations(
        [
          {
            id: "direct-format",
            type: "formatRange",
            range,
            formatting: { bold: true },
          },
        ],
        {
          snapshot: changed.snapshot(),
          undefinedReferences: "refuse",
          mode: "direct",
        },
      ).applied,
    ).toHaveLength(1);
    expect(changed.loadPendingSuggestions(records)).toEqual([
      {
        status: "stale",
        suggestionId: "proposal-1",
        reason: "documentChanged",
      },
    ]);
  });

  test("a formatted baseline keeps the same fingerprint across a save", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await documentBytes("Second clause."),
    );
    const range = createFolioAITextRangeHandle({
      blockId: SECOND_ID,
      text: "Second clause.",
      startOffset: 0,
      endOffset: 6,
    });
    expect(
      reviewer.applyOperations(
        [
          {
            id: "baseline-format",
            type: "formatRange",
            range,
            formatting: { bold: true },
          },
        ],
        {
          snapshot: reviewer.snapshot(),
          undefinedReferences: "refuse",
          mode: "direct",
        },
      ).applied,
    ).toHaveLength(1);
    expect(
      reviewer.applyOperations(
        [
          {
            id: "formatted-proposal",
            type: "replaceInBlock",
            blockId: SECOND_ID,
            find: "clause",
            replace: "section",
          },
        ],
        { undefinedReferences: "refuse", mode: "suggested" },
      ).applied,
    ).toHaveLength(1);
    const records = JSON.parse(
      JSON.stringify(reviewer.exportPendingSuggestions()),
    );
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
    );
    expect(reopened.loadPendingSuggestions(records)).toEqual([
      { status: "restaged", suggestionId: "formatted-proposal" },
    ]);
  });

  test("an unrelated direct edit after staging refreshes the saved story fingerprint", async () => {
    const { reviewer } = await stage("Second clause.", "Revised clause.");
    expect(
      reviewer.applyOperations(
        [
          {
            id: "later-edit",
            type: "replaceInBlock",
            blockId: FIRST_ID,
            find: "First",
            replace: "Opening",
          },
        ],
        { undefinedReferences: "refuse", mode: "direct" },
      ).applied,
    ).toHaveLength(1);
    const records = JSON.parse(
      JSON.stringify(reviewer.exportPendingSuggestions()),
    );
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
    );
    expect(reopened.loadPendingSuggestions(records)).toEqual([
      { status: "restaged", suggestionId: "proposal-1" },
    ]);
  });

  test("secondary-story proposals retain their story on reload", async () => {
    const relationshipId = "rId_pending_header";
    const story = { type: "header", relationshipId } as const;
    const document = await parseDocx(await documentBytes("Second clause."), {
      detectVariables: false,
      preloadFonts: false,
    });
    const header: HeaderFooter = {
      type: "header",
      hdrFtrType: "default",
      content: [{ ...paragraph("Header clause."), paraId: "10000003" }],
    };
    document.package.headers = new Map([[relationshipId, header]]);
    document.package.document.finalSectionProperties = {
      ...document.package.document.finalSectionProperties,
      headerReferences: [{ type: "default", rId: relationshipId }],
    };
    const bytes = await repackDocx(document, { updateModifiedDate: false });
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes);
    const snapshot = reviewer.snapshotStory(story);
    expect(snapshot).not.toBeNull();
    const result = reviewer.applyDocumentOperationsToStory({
      undefinedReferences: "refuse",
      story,
      batch: {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "suggested",
        operations: [
          {
            id: "header-proposal",
            type: "replaceInBlock",
            blockId: "10000003",
            find: "Header",
            replace: "Revised",
          },
        ],
      },
    });
    expect(result.applied).toHaveLength(1);
    const records = JSON.parse(
      JSON.stringify(reviewer.exportPendingSuggestions()),
    );
    expect(records.at(0)?.story).toEqual(story);
    const live = reviewer.snapshotStory(story)?.blocks.map(({ text }) => text);
    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
    );
    expect(reopened.loadPendingSuggestions(records)).toEqual([
      { status: "restaged", suggestionId: "header-proposal" },
    ]);
    expect(
      reopened.snapshotStory(story)?.blocks.map(({ text }) => text),
    ).toEqual(live);
  });

  test("a duplicated paragraph id cannot redirect a saved proposal", async () => {
    const { records } = await stage("Second clause.", "Revised clause.");
    const duplicateDoc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: SECOND_ID }, [
        schema.text("Second clause."),
      ]),
      schema.node("paragraph", { paraId: SECOND_ID }, [
        schema.text("Second clause."),
      ]),
    ]);
    const snapshot = createFolioAIEditSnapshot(duplicateDoc);
    const registry = new FolioPendingSuggestionRegistry();
    let applied = false;
    expect(
      registry.loadPendingSuggestions({
        records,
        snapshotForStory: () => snapshot,
        sourceSnapshotForStory: () => snapshot,
        apply: () => {
          applied = true;
          return { applied: [], skipped: [] };
        },
        activeSuggestionIds: () => new Set(),
      }),
    ).toEqual([
      {
        status: "stale",
        suggestionId: "proposal-1",
        reason: "ambiguousAnchor",
      },
    ]);
    expect(applied).toBe(false);
  });

  test("unsupported record versions stay inert", async () => {
    const { records } = await stage("Second clause.", "Revised clause.");
    const target = await FolioDocxReviewer.fromBuffer(
      await documentBytes("Second clause."),
    );
    const record = records.at(0);
    expect(target.loadPendingSuggestions([{ ...record, version: 2 }])).toEqual([
      {
        status: "stale",
        suggestionId: "proposal-1",
        reason: "unsupportedVersion",
      },
    ]);
    expect(target.exportPendingSuggestions()).toEqual([]);
  });

  test("a loaded suggestion id cannot mask a different operation", async () => {
    const { records } = await stage("Second clause.", "Revised clause.");
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await documentBytes("Second clause."),
    );
    expect(reviewer.loadPendingSuggestions(records)).toEqual([
      { status: "restaged", suggestionId: "proposal-1" },
    ]);
    const changed = structuredClone(records);
    changed[0].operation.replace = "Different clause.";
    expect(reviewer.loadPendingSuggestions(changed)).toEqual([
      { status: "stale", suggestionId: "proposal-1", reason: "invalidRecord" },
    ]);
    expect(reviewer.exportPendingSuggestions()).toEqual(records);
  });
});

/** What another producer does to the saved file before the proposal restages. */
type OutsideEdit =
  | { type: "none" }
  | { type: "lock"; lock: (typeof SDT_LOCK_VALUES)[number] }
  | { type: "comment" | "picture" | "bookmark"; target: string };

const CONTROLLED_ID = FIRST_ID;
const PNG_DATA_URL = "data:image/png;base64,AA==";

const OUTSIDE_EDITS: readonly OutsideEdit[] = [
  { type: "none" },
  ...SDT_LOCK_VALUES.map((lock) => ({ type: "lock" as const, lock })),
  ...(["comment", "picture", "bookmark"] as const).flatMap((type) =>
    [CONTROLLED_ID, SECOND_ID].map((target) => ({ type, target })),
  ),
];

const textRun = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

/** `own` as another producer left it: none of the edits adds text. */
const edited = (
  edit: OutsideEdit,
  paraId: string,
  own: ParagraphContent[],
): ParagraphContent[] => {
  switch (edit.type) {
    case "none":
    case "lock":
      return own;
    case "comment":
      return edit.target === paraId
        ? [
            { type: "commentRangeStart", id: 0 },
            ...own,
            { type: "commentRangeEnd", id: 0 },
            { type: "commentReference", id: 0 },
          ]
        : own;
    case "picture":
      return edit.target === paraId
        ? [
            ...own,
            {
              type: "run",
              content: [
                {
                  type: "drawing",
                  image: {
                    type: "image",
                    src: PNG_DATA_URL,
                    size: { width: 914_400, height: 457_200 },
                    wrap: { type: "inline" },
                  },
                },
              ],
            },
          ]
        : own;
    case "bookmark":
      return edit.target === paraId
        ? [
            { type: "bookmarkStart", id: 5, name: "Clause" },
            ...own,
            { type: "bookmarkEnd", id: 5 },
          ]
        : own;
    default:
      edit satisfies never;
      throw new Error("Unhandled outside edit");
  }
};

/** The first paragraph holds a content control, the second the proposal's anchor. */
const outsideEditBytes = (edit: OutsideEdit) => {
  const controlled: Paragraph = {
    type: "paragraph",
    paraId: CONTROLLED_ID,
    content: edited(edit, CONTROLLED_ID, [
      textRun("First "),
      {
        type: "inlineSdt",
        properties: {
          id: 9,
          sdtType: "richText",
          ...(edit.type === "lock" && { lock: edit.lock }),
        },
        content: [textRun("CTRL")],
      },
    ]),
  };
  const anchor: Paragraph = {
    type: "paragraph",
    paraId: SECOND_ID,
    content: edited(edit, SECOND_ID, [textRun("Second clause.")]),
  };
  const document = createEmptyDocument();
  document.package.document.content = [controlled, anchor];
  if (edit.type === "comment")
    document.package.document.comments = [
      {
        id: 0,
        author: "Dana Lindqvist",
        initials: "DL",
        date: "2026-01-01T00:00:00Z",
        content: [{ type: "paragraph", content: [textRun("Check.")] }],
      },
    ];
  return createDocx(document);
};

/** A proposal on the anchor, staged on the unedited file and exported. */
const stagedOnUnedited = async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await outsideEditBytes({ type: "none" }),
  );
  expect(
    reviewer.applyOperations(
      [
        {
          id: "proposal-1",
          type: "replaceInBlock",
          blockId: SECOND_ID,
          find: "Second",
          replace: "Revised",
        },
      ],
      { undefinedReferences: "refuse", mode: "suggested" },
    ).applied,
  ).toHaveLength(1);
  return JSON.parse(JSON.stringify(reviewer.exportPendingSuggestions()));
};

describe("a saved proposal and the file another producer changed", () => {
  test(
    "restages only while every block reads as it was saved, a control's lock aside",
    async () => {
      const records = await stagedOnUnedited();
      for (const edit of OUTSIDE_EDITS) {
        const changed = await FolioDocxReviewer.fromBuffer(
          await outsideEditBytes(edit),
        );
        expect({
          edit,
          loaded: changed.loadPendingSuggestions(records),
        }).toEqual({
          edit,
          loaded: [
            edit.type === "none" || edit.type === "lock"
              ? { status: "restaged", suggestionId: "proposal-1" }
              : {
                  status: "stale",
                  suggestionId: "proposal-1",
                  reason: "documentChanged",
                },
          ],
        });
      }
    },
    propertyTestTimeout(30_000),
  );

  test("a reload stays idempotent when the host's live view differs from its saved one", async () => {
    const records = await stagedOnUnedited();
    const saved = (
      await FolioDocxReviewer.fromBuffer(
        await outsideEditBytes({ type: "none" }),
      )
    ).snapshot();
    // Content only the live editor shows, such as a host's own markers.
    const live = (
      await FolioDocxReviewer.fromBuffer(
        await outsideEditBytes({ type: "bookmark", target: CONTROLLED_ID }),
      )
    ).snapshot();
    const registry = new FolioPendingSuggestionRegistry();
    const active = new Set<string>();
    const load = () =>
      registry.loadPendingSuggestions({
        records,
        snapshotForStory: () => live,
        sourceSnapshotForStory: () => saved,
        apply: (record, snapshot) => {
          const applied = [
            { id: record.operation.id, suggestionId: record.suggestionId },
          ];
          active.add(record.suggestionId);
          registry.recordApplied({
            snapshot,
            story: record.story,
            operations: [record.operation],
            applied,
            author: record.author,
            activeSuggestionIds: active,
          });
          return { applied, skipped: [] };
        },
        activeSuggestionIds: () => active,
      });
    for (const _round of ["first", "second"])
      expect(load()).toEqual([
        { status: "restaged", suggestionId: "proposal-1" },
      ]);
  });
});
