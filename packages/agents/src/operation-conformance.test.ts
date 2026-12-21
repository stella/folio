import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE,
  FOLIO_DOCUMENT_OPERATION_TYPES,
  FOLIO_GUARDED_BLOCK_OPERATION_TYPES,
  type FolioDocumentOperationBatch,
  type FolioDocumentOperationResult,
  type FolioDocumentOperationType,
  FolioDocxReviewer,
  InvalidFolioDocumentOperationBatchError,
  parseBlockGuardedFolioDocumentOperationBatch,
  parseFolioDocumentOperationBatch,
  UnsupportedFolioDocumentOperationVersionError,
} from "@stll/folio-core/server";

import {
  createEditorRefBridge,
  type FolioAgentEditorRefLike,
} from "./bridges/editor-ref";
import { createReviewerBridge } from "./bridges/reviewer";
import {
  FOLIO_DOCUMENT_OPERATION_BATCH_JSON_SCHEMA,
  FOLIO_DOCUMENT_OPERATION_JSON_SCHEMA,
  folioDocumentOperationBatchSchema,
  type FolioJsonSchema,
} from "./operation-schema";

const AUTHOR = "Conformance";
const SOURCE_PATH = path.join(
  import.meta.dir,
  "../../core/src/docx/__tests__/__fixtures__/corpus/authored-empty-paragraph.docx",
);
const OPERATION_FIXTURE_PATH = path.join(
  import.meta.dir,
  "../../../tests/operations/tracked-replace.v1.json",
);

const readArrayBuffer = (filePath: string): ArrayBuffer => {
  const bytes = readFileSync(filePath);
  return bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  );
};

const SESSIONS = ["canonical"] as const;

/**
 * The source writes no `w14:paraId`, so each engine mints its own block ids.
 * The fixture's operation is retargeted at the heading block the reviewer
 * names; its content-hash precondition still pins the paragraph it edits.
 */
const readOperationFixture = (
  headingBlockId: string,
): FolioDocumentOperationBatch =>
  parseFolioDocumentOperationBatch(
    JSON.parse(
      readFileSync(OPERATION_FIXTURE_PATH, "utf8"),
      (key, value: unknown) => (key === "blockId" ? headingBlockId : value),
    ),
  );

type ConformanceSurface = {
  name: string;
  reviewer: FolioDocxReviewer;
  apply(batch: FolioDocumentOperationBatch): FolioDocumentOperationResult;
};

const createEditorRef = (
  reviewer: FolioDocxReviewer,
): FolioAgentEditorRefLike => ({
  createAIEditSnapshot: () => reviewer.snapshot(),
  applyAIEditOperations: ({ operations, mode }) =>
    reviewer.applyOperations(operations, {
      snapshot: reviewer.snapshot(),
      undefinedReferences: "refuse",
      ...(mode !== undefined && { mode }),
    }),
  applyDocumentOperations: ({ batch }) =>
    reviewer.applyDocumentOperations(batch, {
      snapshot: reviewer.snapshot(),
      undefinedReferences: "refuse",
    }),
  scrollToBlock: () => false,
  getTotalPages: () => 1,
  replyToComment: () => ({ status: "unmounted" }),
  getTrackedChanges: () => reviewer.getChanges(),
});

type Surfaces = {
  surfaces: ConformanceSurface[];
  /** The source's block ids, as every surface's reviewer names them. */
  blockIds: { heading: string; trailing: string };
};

const createSurfaces = async (
  session: (typeof SESSIONS)[number],
): Promise<Surfaces> => {
  const source = readArrayBuffer(SOURCE_PATH);
  const headlessReviewer = await FolioDocxReviewer.fromBuffer(source, {
    author: AUTHOR,
    session,
  });
  const reviewerBridgeReviewer = await FolioDocxReviewer.fromBuffer(source, {
    author: AUTHOR,
    session,
  });
  const editorBridgeReviewer = await FolioDocxReviewer.fromBuffer(source, {
    author: AUTHOR,
    session,
  });
  const reviewerBridge = createReviewerBridge(reviewerBridgeReviewer);
  const editorBridge = createEditorRefBridge({
    ref: createEditorRef(editorBridgeReviewer),
    author: AUTHOR,
    getComments: () => [],
    setComments: () => {},
  });

  const { blocks } = headlessReviewer.snapshot();
  const blockIdOf = (text: string) =>
    blocks.find((block) => block.text === text)?.id ??
    panic(`Expected the source paragraph "${text}"`);
  const heading = blockIdOf("Heading paragraph.");
  const trailing = blockIdOf("Trailing paragraph.");
  for (const reviewer of [reviewerBridgeReviewer, editorBridgeReviewer])
    expect(reviewer.snapshot().blocks.map(({ id }) => id)).toEqual(
      blocks.map(({ id }) => id),
    );

  const surfaces: ConformanceSurface[] = [
    {
      name: "headless",
      reviewer: headlessReviewer,
      apply: (batch) =>
        headlessReviewer.applyDocumentOperations(batch, {
          snapshot: headlessReviewer.snapshot(),
          undefinedReferences: "refuse",
        }),
    },
    {
      name: "reviewer bridge",
      reviewer: reviewerBridgeReviewer,
      apply: (batch) =>
        reviewerBridge.applyDocumentOperations({
          read: "blocks",
          batch: parseBlockGuardedFolioDocumentOperationBatch(batch),
        }),
    },
    {
      name: "editor-ref bridge",
      reviewer: editorBridgeReviewer,
      apply: (batch) =>
        editorBridge.applyDocumentOperations({
          read: "blocks",
          batch: parseBlockGuardedFolioDocumentOperationBatch(batch),
        }),
    },
  ];
  return { surfaces, blockIds: { heading, trailing } };
};

const normalizeResult = ({
  version,
  status,
  applied,
  skipped,
  issues,
  receipts,
}: FolioDocumentOperationResult) => ({
  version,
  status,
  applied: applied.map(({ id }) => ({ id })),
  skipped,
  issues,
  receipts,
});

const normalizeChanges = (reviewer: FolioDocxReviewer) =>
  reviewer.getChanges().map(({ type, author, text, blockId }) => ({
    type,
    author,
    text,
    blockId,
  }));

describe.each(SESSIONS)(
  "document operation cross-surface conformance (%s)",
  (session) => {
    test("produces equivalent results and saved semantics", async () => {
      const { surfaces, blockIds } = await createSurfaces(session);
      const batch = readOperationFixture(blockIds.heading);
      const outputs = [];

      for (const surface of surfaces) {
        const result = surface.apply(batch);
        const savedReviewer = await FolioDocxReviewer.fromBuffer(
          await surface.reviewer.toBuffer(),
          {
            session,
          },
        );
        outputs.push({
          name: surface.name,
          result: normalizeResult(result),
          content: surface.reviewer.getContentAsText(),
          changes: normalizeChanges(surface.reviewer),
          savedContent: savedReviewer.getContentAsText(),
          savedChanges: normalizeChanges(savedReviewer),
        });
      }

      const expected = {
        result: {
          version: 1,
          status: "committed",
          applied: [{ id: "replace-heading" }],
          skipped: [],
          issues: [],
          receipts: [
            {
              operationId: "replace-heading",
              operationIndex: 0,
              affected: [
                {
                  type: "block",
                  story: "main",
                  blockId: blockIds.heading,
                  effect: "updated",
                },
              ],
            },
          ],
        },
        content: `[${blockIds.heading}] Intro paragraph.\n[${blockIds.trailing}] Trailing paragraph.`,
        changes: [
          {
            type: "deletion",
            author: AUTHOR,
            text: "Heading",
            blockId: blockIds.heading,
          },
          {
            type: "insertion",
            author: AUTHOR,
            text: "Intro",
            blockId: blockIds.heading,
          },
        ],
      };

      // The fixture writes no `w14:paraId`, and the save keeps it that way: the
      // edited paragraph is spliced without the id folio minted for it, so the
      // reopened package mints its ids afresh. The saved semantics are compared
      // with the ids set aside, plus the one thing the ids must still say: every
      // change sits on the edited paragraph.
      const withoutBlockIds = (content: string): string =>
        content.replaceAll(/^\[[0-9A-F]{8}\] /gmu, "");
      const withoutChangeBlockIds = (changes: typeof expected.changes) =>
        changes.map(({ blockId: _blockId, ...change }) => change);

      for (const output of outputs) {
        expect(output.result, output.name).toEqual(expected.result);
        expect(output.content, output.name).toBe(expected.content);
        expect(output.changes, output.name).toEqual(expected.changes);
        expect(withoutBlockIds(output.savedContent), output.name).toBe(
          withoutBlockIds(expected.content),
        );
        expect(withoutChangeBlockIds(output.savedChanges), output.name).toEqual(
          withoutChangeBlockIds(expected.changes),
        );
        const editedBlockId = /^\[(?<id>[0-9A-F]{8})\]/u.exec(
          output.savedContent,
        )?.groups?.["id"];
        expect(
          output.savedChanges.map(({ blockId }) => blockId),
          output.name,
        ).toEqual(expected.changes.map(() => editedBlockId));
      }
    });

    test("previews equivalent results without mutating any surface", async () => {
      const { surfaces, blockIds } = await createSurfaces(session);
      const batch = { ...readOperationFixture(blockIds.heading), dryRun: true };
      const outputs = [];

      for (const surface of surfaces) {
        const contentBefore = surface.reviewer.getContentAsText();
        const result = surface.apply(batch);
        outputs.push({
          name: surface.name,
          result: normalizeResult(result),
          contentBefore,
          contentAfter: surface.reviewer.getContentAsText(),
          changes: normalizeChanges(surface.reviewer),
        });
      }

      for (const output of outputs) {
        expect(output.result, output.name).toEqual({
          version: 1,
          status: "previewed",
          applied: [{ id: "replace-heading" }],
          skipped: [],
          issues: [],
          receipts: [
            {
              operationId: "replace-heading",
              operationIndex: 0,
              affected: [
                {
                  type: "block",
                  story: "main",
                  blockId: blockIds.heading,
                  effect: "updated",
                },
              ],
            },
          ],
        });
        expect(output.contentAfter, output.name).toBe(output.contentBefore);
        expect(output.changes, output.name).toEqual([]);
      }
    });
  },
);

/**
 * Targeted structural JSON Schema checker (no ajv): supports exactly the
 * keywords the exported contract schemas use, so a keyword the checker does
 * not know cannot silently pass.
 */
type JsonSchemaNode = FolioJsonSchema;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const admitsObject = (schema: JsonSchemaNode, value: unknown): boolean => {
  if (!isRecord(value)) {
    return false;
  }
  if (schema.required?.some((key) => !(key in value))) {
    return false;
  }
  const keys = Object.keys(value);
  if (
    schema.minProperties !== undefined &&
    keys.length < schema.minProperties
  ) {
    return false;
  }
  const properties = schema.properties ?? {};
  return keys.every((key) => {
    const propertySchema = properties[key];
    if (propertySchema === undefined) {
      return schema.additionalProperties !== false;
    }
    return admits(propertySchema, value[key]);
  });
};

const admits = (schema: JsonSchemaNode, value: unknown): boolean => {
  if (schema.not !== undefined && admits(schema.not, value)) return false;
  if (schema.oneOf !== undefined) {
    // oneOf semantics: exactly one variant must admit the value, so the union
    // stays a real discriminated union.
    const { oneOf, ...baseSchema } = schema;
    return (
      admits(baseSchema, value) &&
      oneOf.filter((variant) => admits(variant, value)).length === 1
    );
  }
  if (schema.enum !== undefined && !schema.enum.includes(value)) {
    return false;
  }
  switch (schema.type) {
    case "string":
      return (
        typeof value === "string" &&
        (schema.minLength === undefined || value.length >= schema.minLength) &&
        (schema.pattern === undefined ||
          new RegExp(schema.pattern, "u").test(value))
      );
    case "integer":
      return (
        typeof value === "number" &&
        Number.isInteger(value) &&
        (schema.minimum === undefined || value >= schema.minimum) &&
        (schema.maximum === undefined || value <= schema.maximum)
      );
    case "boolean":
      return typeof value === "boolean";
    case "null":
      return value === null;
    case "array": {
      if (!Array.isArray(value)) {
        return false;
      }
      const { items } = schema;
      return items === undefined || value.every((item) => admits(items, item));
    }
    case "object":
      return admitsObject(schema, value);
    default:
      return schema.required === undefined && schema.properties === undefined
        ? true
        : admitsObject(schema, value);
  }
};

const OPERATION_SCHEMA: JsonSchemaNode = FOLIO_DOCUMENT_OPERATION_JSON_SCHEMA;
const BATCH_SCHEMA: JsonSchemaNode = FOLIO_DOCUMENT_OPERATION_BATCH_JSON_SCHEMA;

const CONTRACT_RANGE = {
  type: "textRange",
  story: "main",
  blockId: "0304003A",
  startOffset: 0,
  endOffset: 5,
  selectedTextHash: "h1a2b3",
} as const;

/**
 * One representative fixture per contract operation type, exercising every
 * optional field the parser accepts for that type at least once across the
 * set.
 */
const CONTRACT_OPERATION_FIXTURES: Record<
  FolioDocumentOperationType,
  Record<string, unknown>
> = {
  replaceInBlock: {
    id: "op-replace-in-block",
    type: "replaceInBlock",
    blockId: "0304003A",
    find: "Heading",
    replace: "Intro",
    comment: { text: "Tighten the heading." },
    severity: "low",
    area: "Style",
    precondition: { blockContentHash: "1a2b3000000000000000000000000000" },
  },
  replaceRange: {
    id: "op-replace-range",
    type: "replaceRange",
    range: CONTRACT_RANGE,
    replace: "Intro",
    comment: { text: "Reworded." },
  },
  commentOnRange: {
    id: "op-comment-on-range",
    type: "commentOnRange",
    range: CONTRACT_RANGE,
    comment: { text: "Check this clause." },
  },
  formatRange: {
    id: "op-format-range",
    type: "formatRange",
    range: CONTRACT_RANGE,
    formatting: { bold: true, underline: false },
  },
  insertAfterBlock: {
    id: "op-insert-after",
    type: "insertAfterBlock",
    blockId: "0304003A",
    text: "New paragraph.",
    inheritFormatting: true,
    alignment: "both",
    spacing: { spaceBefore: 0, lineSpacing: -240, beforeAutospacing: false },
    numbering: { kind: "levelOnly", ilvl: 1 },
    moveId: "move-1",
    pageBreakBefore: true,
    styleId: "Heading1",
  },
  insertBeforeBlock: {
    id: "op-insert-before",
    type: "insertBeforeBlock",
    blockId: "0304003A",
    text: "New paragraph.",
    numbering: { kind: "newList", format: "bullet", level: 1 },
  },
  replaceBlock: {
    id: "op-replace-block",
    type: "replaceBlock",
    blockId: "0304003A",
    precondition: { blockContentHash: "1a2b3000000000000000000000000000" },
    text: "Replacement text.",
    preserveFormatting: true,
    styleId: "Normal",
  },
  deleteBlock: {
    id: "op-delete-block",
    type: "deleteBlock",
    blockId: "0304003A",
    precondition: { blockContentHash: "1a2b3000000000000000000000000000" },
    moveId: "move-1",
    comment: { text: "Redundant." },
  },
  setBlockParagraphProperties: {
    id: "op-set-paragraph-properties",
    type: "setBlockParagraphProperties",
    blockId: "0304003A",
    properties: {
      styleId: "ClauseHeading1",
      numbering: { kind: "levelOnly", ilvl: 1 },
      alignment: "both",
      spacing: {
        spaceAfter: 360,
        lineSpacingRule: "atLeast",
        afterAutospacing: true,
      },
    },
  },
  splitBlock: {
    id: "op-split-block",
    type: "splitBlock",
    blockId: "0304003A",
    offset: 12,
    separator: " ",
    firstParagraphProperties: {
      styleId: "OpeningBody",
      alignment: "center",
      spacing: { spaceBefore: 240 },
    },
    secondParagraphProperties: {
      styleId: "ClosingBody",
      alignment: "right",
      spacing: { spaceAfter: 360 },
    },
  },
  mergeBlockWithNext: {
    id: "op-merge-block-with-next",
    type: "mergeBlockWithNext",
    blockId: "0304003A",
    precondition: { blockContentHash: "1a2b3000000000000000000000000000" },
    separator: " ",
    mergedParagraphProperties: {
      styleId: "JoinedBody",
      alignment: "both",
      spacing: { lineSpacing: 480, lineSpacingRule: "exact" },
    },
  },
  insertTable: {
    id: "op-insert-table",
    type: "insertTable",
    blockId: "0304003A",
    position: "after",
    rows: [["Heading", "Value"]],
  },
  deleteTable: {
    id: "op-delete-table",
    type: "deleteTable",
    blockId: "0304003A",
  },
  commentOnBlock: {
    id: "op-comment-on-block",
    type: "commentOnBlock",
    blockId: "0304003A",
    quote: "Heading",
    comment: { text: "Rename this?" },
  },
  insertSignatureTable: {
    id: "op-signature-table",
    type: "insertSignatureTable",
    blockId: "0304003A",
    position: "before",
    parties: [
      {
        name: "Acme s.r.o.",
        signatories: [{ name: "Jane Doe", title: "CEO" }],
      },
    ],
  },
  insertTableRow: {
    id: "op-insert-table-row",
    type: "insertTableRow",
    blockId: "0304003A",
    position: "before",
    cellTexts: ["First", "Second"],
  },
  deleteTableRow: {
    id: "op-delete-table-row",
    type: "deleteTableRow",
    blockId: "0304003A",
  },
  insertTableColumn: {
    id: "op-insert-table-column",
    type: "insertTableColumn",
    blockId: "0304003A",
    position: "before",
    cellTexts: ["First", "Second"],
  },
  deleteTableColumn: {
    id: "op-delete-table-column",
    type: "deleteTableColumn",
    blockId: "0304003A",
  },
  mergeTableCells: {
    id: "op-merge-table-cells",
    type: "mergeTableCells",
    blockId: "0304003A",
    endBlockId: "0304003B",
  },
  splitTableCell: {
    id: "op-split-table-cell",
    type: "splitTableCell",
    blockId: "0304003A",
  },
  deleteNote: {
    id: "op-delete-note",
    type: "deleteNote",
    blockId: "0304003A",
    marker: "[^e2]",
  },
};

const variantTypeOf = (variant: JsonSchemaNode): unknown =>
  variant.properties?.["type"]?.enum?.[0];

const variantForType = (type: FolioDocumentOperationType): JsonSchemaNode => {
  const variant = OPERATION_SCHEMA.oneOf?.find(
    (candidate) => variantTypeOf(candidate) === type,
  );
  if (variant === undefined) {
    throw new Error(`no schema variant for operation type "${type}"`);
  }
  return variant;
};

describe("document operation contract JSON schema conformance", () => {
  test("insertion schemas agree with the parser on hard-break combinations and numbering clears", () => {
    for (const type of ["insertBeforeBlock", "insertAfterBlock"] as const) {
      for (const options of [
        { text: "", hardPageBreak: {} },
        { text: "text", hardPageBreak: {} },
        { text: "", hardPageBreak: {}, pageBreakBefore: false },
        { text: "", hardPageBreak: {}, lineBreakMode: "inline" },
        { text: "text", numbering: { kind: "reference", numId: 0, ilvl: 0 } },
        { text: "text", numbering: { kind: "reference", numId: 1, ilvl: 0 } },
        { text: "text", numbering: { kind: "inherit" } },
        { text: "text", numbering: null },
      ]) {
        const operation = {
          id: "insert",
          type,
          blockId: "0304003A",
          ...options,
        };
        const result = folioDocumentOperationBatchSchema["~standard"].validate({
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          operations: [operation],
          mode: "direct",
          atomic: true,
          dryRun: true,
        });
        if (result instanceof Promise)
          throw new Error("expected synchronous parser");
        expect(admits(OPERATION_SCHEMA, operation)).toBe(
          result.issues === undefined,
        );
      }
    }
  });

  test.each([
    { label: "legacy listLevel", properties: { listLevel: 0 } },
    { label: "null numbering", properties: { numbering: null } },
  ])("rejects $label in both the parser and schema", ({ properties }) => {
    const operation = {
      id: "removed-numbering-shape",
      type: "setBlockParagraphProperties",
      blockId: "0304003A",
      properties,
    };
    expect(() =>
      parseFolioDocumentOperationBatch({ version: 1, operations: [operation] }),
    ).toThrow(InvalidFolioDocumentOperationBatchError);
    expect(admits(OPERATION_SCHEMA, operation)).toBe(false);
  });

  test("the schema union covers exactly the contract's operation types", () => {
    const variantTypes = (OPERATION_SCHEMA.oneOf ?? []).map(variantTypeOf);
    expect(variantTypes).toEqual([...FOLIO_DOCUMENT_OPERATION_TYPES]);
  });

  test("every schema variant declares exactly the keys the contract accepts", () => {
    // The parser's key table is typed against the operation union, so a
    // property added to a type must be decided there; this keeps the wire
    // schema from drifting away from that decision.
    for (const type of FOLIO_DOCUMENT_OPERATION_TYPES) {
      const schemaKeys = Object.keys(
        variantForType(type).properties ?? {},
      ).sort();
      const contractKeys = [
        ...FOLIO_DOCUMENT_OPERATION_KEYS_BY_TYPE[type],
      ].sort();
      expect(schemaKeys, type).toEqual(contractKeys);
    }
  });

  test("every operation type round-trips the parser and is admitted by the schema", () => {
    for (const type of FOLIO_DOCUMENT_OPERATION_TYPES) {
      const operation = CONTRACT_OPERATION_FIXTURES[type];
      const batch = {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        operations: [operation],
        mode: "direct",
        atomic: true,
        dryRun: true,
      };
      const parsed = parseFolioDocumentOperationBatch(batch);
      expect(JSON.parse(JSON.stringify(parsed)), type).toEqual(batch);
      expect(admits(OPERATION_SCHEMA, operation), type).toBe(true);
      expect(admits(BATCH_SCHEMA, batch), type).toBe(true);
    }
  });

  test.each([
    {
      label: "insertAfterBlock",
      operation: {
        id: "clear-after",
        type: "insertAfterBlock",
        blockId: "0304003A",
        text: "Ordinary paragraph",
        styleId: null,
        numbering: { kind: "none" },
      },
    },
    {
      label: "insertBeforeBlock",
      operation: {
        id: "clear-before",
        type: "insertBeforeBlock",
        blockId: "0304003A",
        text: "Ordinary paragraph",
        styleId: null,
        numbering: { kind: "none" },
      },
    },
    {
      label: "setBlockParagraphProperties",
      operation: {
        id: "clear-properties",
        type: "setBlockParagraphProperties",
        blockId: "0304003A",
        properties: { styleId: null, numbering: { kind: "none" } },
      },
    },
    {
      label: "replaceBlock",
      operation: {
        id: "clear-replacement-style",
        type: "replaceBlock",
        blockId: "0304003A",
        text: "Unstyled replacement",
        styleId: null,
        precondition: { blockContentHash: "1a2b3000000000000000000000000000" },
      },
    },
  ] as const)(
    "admits explicit style and numbering clears for $label",
    ({ operation }) => {
      const batch = {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        operations: [operation],
        mode: "direct" as const,
        atomic: true,
        dryRun: true,
      };
      expect(parseFolioDocumentOperationBatch(batch)).toEqual(batch);
      expect(admits(OPERATION_SCHEMA, operation)).toBe(true);
      expect(admits(BATCH_SCHEMA, batch)).toBe(true);
    },
  );

  test.each([
    {
      label: "negative space before",
      spacing: { spaceBefore: -1 },
    },
    {
      label: "unsafe space after",
      spacing: { spaceAfter: 1e100 },
    },
    {
      label: "unsafe signed line spacing",
      spacing: { lineSpacing: -1e100 },
    },
  ] as const)("rejects $label in both the parser and schema", ({ spacing }) => {
    const operation = {
      id: "invalid-spacing",
      type: "setBlockParagraphProperties",
      blockId: "0304003A",
      properties: { spacing },
    };
    expect(() =>
      parseFolioDocumentOperationBatch({ version: 1, operations: [operation] }),
    ).toThrow(InvalidFolioDocumentOperationBatchError);
    expect(admits(OPERATION_SCHEMA, operation)).toBe(false);
  });

  test.each([
    {
      label: "an out-of-range heading",
      outlineLevel: { kind: "heading", level: 9 },
    },
    { label: "an unknown kind", outlineLevel: { kind: "unknown" } },
    {
      label: "a body-text heading level",
      outlineLevel: { kind: "bodyText", level: 3 },
    },
    {
      label: "an undefined body-text level",
      outlineLevel: { kind: "bodyText", level: undefined },
    },
  ] as const)(
    "rejects $label in both the parser and schema for every outline operation",
    ({ outlineLevel }) => {
      for (const type of ["insertBeforeBlock", "insertAfterBlock"] as const) {
        const operation = {
          id: "invalid-outline",
          type,
          blockId: "0304003A",
          text: "New",
          outlineLevel,
        };
        expect(
          () =>
            parseFolioDocumentOperationBatch({
              version: 1,
              operations: [operation],
            }),
          type,
        ).toThrow(InvalidFolioDocumentOperationBatchError);
        expect(admits(OPERATION_SCHEMA, operation), type).toBe(false);
      }
      const operation = {
        id: "invalid-outline",
        type: "setBlockParagraphProperties",
        blockId: "0304003A",
        properties: { outlineLevel },
      };
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [operation],
        }),
      ).toThrow(InvalidFolioDocumentOperationBatchError);
      expect(admits(OPERATION_SCHEMA, operation)).toBe(false);
    },
  );

  test.each([
    {
      label: "an unknown list format",
      numbering: { kind: "newList", format: "roman" },
    },
    {
      label: "a level past the ninth",
      numbering: { kind: "newList", format: "bullet", level: 9 },
    },
    {
      label: "a new list naming an instance",
      numbering: { kind: "newList", format: "bullet", numId: 3 },
    },
    { label: "a new list without a format", numbering: { kind: "newList" } },
    {
      label: "an unknown numbering format",
      numbering: { kind: "newList", format: "numbered", numFmt: "roman" },
    },
    {
      label: "a custom numbering format",
      numbering: { kind: "newList", format: "numbered", numFmt: "custom" },
    },
    {
      label: "a non-string label",
      numbering: { kind: "newList", format: "numbered", lvlText: 3 },
    },
    ...[-1, 0.5, Number.MAX_SAFE_INTEGER + 1].map((start) => ({
      label: `an invalid start of ${start}`,
      numbering: { kind: "newList", format: "numbered", start },
    })),
  ] as const)(
    "rejects $label in both the parser and schema",
    ({ numbering }) => {
      const operation = {
        id: "invalid-new-list",
        type: "setBlockParagraphProperties",
        blockId: "0304003A",
        properties: { numbering },
      };
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [operation],
        }),
      ).toThrow(InvalidFolioDocumentOperationBatchError);
      expect(admits(OPERATION_SCHEMA, operation)).toBe(false);
    },
  );

  test.each(["darkGreen", "none", null, "lime", "#FFFF00", false])(
    "highlight %j agrees in the parser and schema",
    (highlight) => {
      const operation = {
        id: "highlight",
        type: "formatRange",
        range: CONTRACT_RANGE,
        formatting: { highlight },
      };
      const batch = {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        operations: [operation],
      };
      const valid =
        highlight === "darkGreen" || highlight === "none" || highlight === null;
      expect(admits(OPERATION_SCHEMA, operation)).toBe(valid);
      if (valid) {
        expect(parseFolioDocumentOperationBatch(batch).operations).toEqual([
          operation,
        ]);
      } else {
        expect(() => parseFolioDocumentOperationBatch(batch)).toThrow(
          InvalidFolioDocumentOperationBatchError,
        );
      }
    },
  );

  test("only insertion operations accept the Markdown text format", () => {
    const operation = {
      id: "markdown",
      type: "insertAfterBlock",
      blockId: "0304003A",
      text: "# Terms",
      textFormat: "markdown",
    };
    for (const candidate of [
      operation,
      { ...operation, type: "insertBeforeBlock" },
    ]) {
      expect(admits(OPERATION_SCHEMA, candidate)).toBe(true);
      expect(
        parseFolioDocumentOperationBatch({
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          operations: [candidate],
        }).operations,
      ).toEqual([candidate]);
    }
    for (const candidate of [
      { ...operation, textFormat: "html" },
      { ...operation, type: "replaceBlock" },
    ]) {
      expect(admits(OPERATION_SCHEMA, candidate)).toBe(false);
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          operations: [candidate],
        }),
      ).toThrow(InvalidFolioDocumentOperationBatchError);
    }
  });

  test("a Markdown table is normalized to rows", () => {
    const operation = {
      id: "table",
      type: "insertTable",
      blockId: "0304003A",
      textFormat: "markdown",
      text: "| A | B |\n| --- | --- |\n| C | D |",
    };
    const batch = {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      operations: [operation],
    };
    expect(admits(OPERATION_SCHEMA, operation)).toBe(true);
    expect(parseFolioDocumentOperationBatch(batch).operations).toEqual([
      {
        id: operation.id,
        type: operation.type,
        blockId: operation.blockId,
        rows: [
          ["A", "B"],
          ["C", "D"],
        ],
      },
    ]);
    expect(admits(OPERATION_SCHEMA, { ...operation, rows: [["A"]] })).toBe(
      false,
    );
    expect(admits(OPERATION_SCHEMA, { ...operation, textFormat: "html" })).toBe(
      false,
    );
    for (const text of [
      operation.text.replace("C", "**C**"),
      operation.text.replace("---", ":---"),
      `${operation.text}\n\nA paragraph.`,
    ]) {
      expect(() =>
        parseFolioDocumentOperationBatch({
          ...batch,
          operations: [{ ...operation, text }],
        }),
      ).toThrow(InvalidFolioDocumentOperationBatchError);
    }
  });

  test.each([
    { kind: "newList", format: "numbered" },
    {
      kind: "newList",
      format: "numbered",
      level: 2,
      numFmt: "lowerRoman",
      lvlText: "%3)",
      start: 3,
    },
    {
      kind: "newList",
      format: "bullet",
      level: 8,
      numFmt: "decimalZero",
      lvlText: "",
      start: 0,
    },
  ] as const)("admits new lists in both the parser and schema", (numbering) => {
    const operation = {
      id: "new-list",
      type: "setBlockParagraphProperties",
      blockId: "0304003A",
      properties: { numbering },
    };
    const batch = {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      operations: [operation],
    };
    expect(parseFolioDocumentOperationBatch(batch).operations).toEqual([
      operation,
    ]);
    expect(admits(OPERATION_SCHEMA, operation)).toBe(true);
  });

  test.each([
    {
      label: "unsafe text-range offset",
      operation: {
        id: "unsafe-range",
        type: "replaceRange",
        range: {
          type: "textRange",
          story: "main",
          blockId: "0304003A",
          startOffset: 1e100,
          endOffset: 2,
          selectedTextHash: "h1",
        },
        replace: "replacement",
      },
    },
    {
      label: "unsafe list level",
      operation: {
        id: "unsafe-list-level",
        type: "setBlockParagraphProperties",
        blockId: "0304003A",
        properties: { numbering: { kind: "levelOnly", ilvl: 1e100 } },
      },
    },
    {
      label: "unsafe split offset",
      operation: {
        id: "unsafe-split-offset",
        type: "splitBlock",
        blockId: "0304003A",
        offset: 1e100,
      },
    },
    {
      label: "unsafe merge row count",
      operation: {
        id: "unsafe-row-count",
        type: "mergeTableCells",
        blockId: "0304003A",
        rowCount: 1e100,
      },
    },
  ] as const)(
    "rejects $label wherever the shared reader is exposed",
    ({ operation }) => {
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [operation],
        }),
      ).toThrow(InvalidFolioDocumentOperationBatchError);
      expect(admits(OPERATION_SCHEMA, operation)).toBe(false);
    },
  );

  test("cell merge targeting admits exactly one endpoint form", () => {
    const anchored = CONTRACT_OPERATION_FIXTURES.mergeTableCells;
    const counted = {
      id: "op-merge-table-cells-down",
      type: "mergeTableCells",
      blockId: "0304003A",
      rowCount: 3,
    };
    expect(admits(OPERATION_SCHEMA, counted)).toBe(true);
    expect(
      admits(OPERATION_SCHEMA, {
        ...anchored,
        rowCount: 3,
      }),
    ).toBe(false);
    expect(
      admits(OPERATION_SCHEMA, {
        id: "op-merge-table-cells-missing-target",
        type: "mergeTableCells",
        blockId: "0304003A",
      }),
    ).toBe(false);
  });

  test("rejects a wrong contract version in both the parser and the schema", () => {
    const wrongVersion = { version: 2, operations: [] };
    expect(() => parseFolioDocumentOperationBatch(wrongVersion)).toThrow(
      UnsupportedFolioDocumentOperationVersionError,
    );
    expect(admits(BATCH_SCHEMA, wrongVersion)).toBe(false);
  });

  test("rejects an unknown operation type in both the parser and the schema", () => {
    const unknownType = {
      id: "op-unknown",
      type: "renameBlock",
      blockId: "0304003A",
    };
    expect(() =>
      parseFolioDocumentOperationBatch({
        version: 1,
        operations: [unknownType],
      }),
    ).toThrow(InvalidFolioDocumentOperationBatchError);
    expect(admits(OPERATION_SCHEMA, unknownType)).toBe(false);
  });

  test("rejects an unexpected property in both the parser and the schema", () => {
    const extraProperty = {
      ...CONTRACT_OPERATION_FIXTURES.deleteBlock,
      bogus: true,
    };
    expect(() =>
      parseFolioDocumentOperationBatch({
        version: 1,
        operations: [extraProperty],
      }),
    ).toThrow(InvalidFolioDocumentOperationBatchError);
    expect(admits(OPERATION_SCHEMA, extraProperty)).toBe(false);
  });

  test("the schema requires the block guard on exactly the guarded operation types", () => {
    const guarded = new Set<string>(FOLIO_GUARDED_BLOCK_OPERATION_TYPES);
    for (const type of FOLIO_DOCUMENT_OPERATION_TYPES) {
      expect(
        variantForType(type).required?.includes("precondition") ?? false,
        type,
      ).toBe(guarded.has(type));
    }
  });

  test("rejects each missing required field in both the guarded parser and the schema", () => {
    for (const type of FOLIO_DOCUMENT_OPERATION_TYPES) {
      for (const missingKey of variantForType(type).required ?? []) {
        const { [missingKey]: _removed, ...broken } =
          CONTRACT_OPERATION_FIXTURES[type];
        const label = `${type} without ${missingKey}`;
        expect(
          () =>
            parseBlockGuardedFolioDocumentOperationBatch({
              version: 1,
              operations: [broken],
            }),
          label,
        ).toThrow(InvalidFolioDocumentOperationBatchError);
        expect(admits(OPERATION_SCHEMA, broken), label).toBe(false);
      }
    }
  });
});

describe("document operation batch standard schema", () => {
  const validate = folioDocumentOperationBatchSchema["~standard"].validate;

  test.each(["allow", "refuse-cross-author"])(
    "admits an existing revision policy of %s",
    (existingRevisions) => {
      const batch = { version: 1, operations: [], existingRevisions };
      expect(admits(BATCH_SCHEMA, batch)).toBe(true);
      expect(validate(batch)).toEqual({ value: batch });
    },
  );

  test("refuses an unknown existing revision policy", () => {
    const batch = { version: 1, operations: [], existingRevisions: "strict" };
    expect(admits(BATCH_SCHEMA, batch)).toBe(false);
    expect(validate(batch)).toMatchObject({
      issues: [{ path: ["existingRevisions"] }],
    });
  });

  test("exposes the standard-schema surface and the attached JSON schema", () => {
    expect(folioDocumentOperationBatchSchema["~standard"].version).toBe(1);
    expect(folioDocumentOperationBatchSchema["~standard"].vendor).toBe("folio");
    expect(folioDocumentOperationBatchSchema.jsonSchema).toBe(
      FOLIO_DOCUMENT_OPERATION_BATCH_JSON_SCHEMA,
    );
  });

  test("returns the parser's exact output for a valid batch", () => {
    const batch = {
      version: 1,
      operations: [CONTRACT_OPERATION_FIXTURES.replaceInBlock],
      mode: "tracked-changes",
    };
    const result = validate(batch);
    if (result.issues !== undefined) {
      throw new Error("expected a success result");
    }
    expect(result.value).toEqual(
      parseBlockGuardedFolioDocumentOperationBatch(batch),
    );
  });

  test("returns issues with a path for an invalid operation instead of throwing", () => {
    const result = validate({
      version: 1,
      operations: [{ id: "op-1", type: "deleteBlock" }],
    });
    if (result.issues === undefined) {
      throw new Error("expected a failure result");
    }
    expect(result.issues).toEqual([
      {
        message:
          "Invalid document operation batch at $.operations[0].blockId: expected a string.",
        path: ["operations", 0, "blockId"],
      },
    ]);
  });

  test("returns a version issue for an unsupported contract version", () => {
    const result = validate({ version: 2, operations: [] });
    if (result.issues === undefined) {
      throw new Error("expected a failure result");
    }
    expect(result.issues).toEqual([
      {
        message: "Unsupported document operation contract version.",
        path: ["version"],
      },
    ]);
  });

  test("never throws, whatever the input", () => {
    const inputs: unknown[] = [
      undefined,
      null,
      42,
      "batch",
      [],
      {},
      { version: "1", operations: [] },
      { version: 1 },
      { version: 1, operations: [{}] },
      {
        version: 1,
        operations: [{ id: "a", type: "deleteBlock", blockId: "b" }],
        mode: "bulk",
      },
    ];
    for (const input of inputs) {
      const result = validate(input);
      expect(result.issues, JSON.stringify(input)).toBeDefined();
      const issue = result.issues?.at(0);
      expect(typeof issue?.message, JSON.stringify(input)).toBe("string");
      expect(issue?.message.length, JSON.stringify(input)).toBeGreaterThan(0);
    }
  });
});
