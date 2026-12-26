import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import path from "node:path";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document } from "../../model/document";
import { envelopes } from "../__tests__/wireFixtures";
import { applyDocumentOps } from "../apply";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
} from "../types";
import {
  baseFixtures,
  envelopeFixtures,
  sequencedFixture,
  tableBoundarySequencedFixtures,
} from "./__tests__/envelopeFixtures";
import {
  BATCH_REJECTION_REASONS,
  BATCH_WIRE_OP_TYPES,
  MAX_BATCH_WIRE_BYTES,
  parseDocumentBatch,
  sequencedEffectType,
  TABLE_EXCLUSIVE_OP_TYPES,
  validateDocumentBatch,
  validateSequencedBatch,
} from "./envelope";
import { transformPosition } from "./position";

setDefaultTimeout(propertyTestTimeout(30_000));

const fixture = baseFixtures[0];
const withOp = (op: unknown) => ({ ...fixture, ops: [op] });

test("every production-shaped operation decodes", () => {
  const decoded = new Set<string>();
  for (const { op } of envelopes()) {
    const result = parseDocumentBatch(JSON.stringify(withOp(op)));
    // One fixture carries a field its kind does not declare; it must refuse.
    if (op.type === "setParagraphProps" && "propertyReview" in op) {
      expect(result.isErr()).toBe(true);
      continue;
    }
    if (result.isErr())
      throw new Error(`${op.type} must decode: ${result.error.message}`);
    expect(result.value.ops).toStrictEqual([op]);
    decoded.add(op.type);
  }
  // The fixtures exercise every kind, comment operations among them.
  expect([...decoded].toSorted()).toEqual([...BATCH_WIRE_OP_TYPES].toSorted());
});

test("every operation kind is sendable and records a sequenced effect", () => {
  expect([...BATCH_WIRE_OP_TYPES].toSorted()).toEqual(
    Object.values(DOCUMENT_OP_TYPES).toSorted(),
  );
  const exercised = new Set<DocumentOp["type"]>();
  for (const { op } of envelopes()) {
    expect(sequencedEffectType(op)).toBeDefined();
    exercised.add(op.type);
  }
  expect([...exercised].toSorted()).toEqual(
    Object.values(DOCUMENT_OP_TYPES).toSorted(),
  );
});

test("story lifecycle wire ownership keeps complete views separate from indexed metadata", () => {
  for (const field of ["expected", "parts"] as const) {
    const overlapping = {
      type: DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS,
      expected: {},
      parts: {},
      [field]: { sectionView: { type: "omitted" }, sections: [{ index: 0 }] },
    };
    expect(validateDocumentBatch(withOp(overlapping)).isErr()).toBe(true);
  }
});

test("batch wire fixtures pin every supported decoder kind and JSON roundtrip", async () => {
  const pinned: unknown = await Bun.file(
    path.join(
      import.meta.dir,
      "__fixtures__",
      `batches-v${DOCUMENT_OP_SCHEMA_VERSION}.json`,
    ),
  ).json();
  expect(
    JSON.parse(JSON.stringify([...envelopeFixtures, sequencedFixture])),
  ).toEqual(pinned);
  const kinds = new Set(
    envelopeFixtures.flatMap(({ ops }) => ops.map(({ type }) => type)),
  );
  expect([...kinds].toSorted()).toEqual([...BATCH_WIRE_OP_TYPES].toSorted());
  for (const batch of envelopeFixtures) {
    const decoded = parseDocumentBatch(JSON.stringify(batch));
    expect(decoded.isOk()).toBe(true);
    if (decoded.isErr()) throw decoded.error;
    expect(decoded.value).toStrictEqual(batch);
    expect(JSON.stringify(decoded.value)).toBe(JSON.stringify(batch));
  }
  expect(JSON.parse(JSON.stringify(sequencedFixture))).toStrictEqual(
    sequencedFixture,
  );
  expect(
    validateSequencedBatch(JSON.parse(JSON.stringify(sequencedFixture))).isOk(),
  ).toBe(true);
  expect(validateSequencedBatch(fixture).isErr()).toBe(true);
  expect(
    validateSequencedBatch({
      ...sequencedFixture,
      effects: sequencedFixture.effects.map((effect, index) =>
        index === 0 ? { type: "joinBlocks", firstLength: 3 } : effect,
      ),
    }).isErr(),
  ).toBe(true);
  expect(
    validateSequencedBatch({ ...sequencedFixture, effects: [] }).isErr(),
  ).toBe(true);
});

test("unknown envelopes refuse invalid identities, revisions, schemas and keys", () => {
  for (const schema of [
    1,
    2,
    3,
    4,
    5,
    6,
    7,
    8,
    DOCUMENT_OP_SCHEMA_VERSION + 1,
  ]) {
    const refused = validateDocumentBatch({ ...fixture, schema });
    expect(refused.isErr()).toBe(true);
    if (refused.isErr()) expect(refused.error.reason).toBe("unsupportedSchema");
  }
  for (const batch of [
    null,
    [],
    {},
    { ...fixture, schema: 0 },
    { ...fixture, schema: 3 },
    { ...fixture, actor: "" },
    { ...fixture, opId: "" },
    { ...fixture, baseRev: -1 },
    { ...fixture, baseRev: Number.MAX_SAFE_INTEGER + 1 },
    { ...fixture, revision: 1.5 },
    { ...fixture, ops: {} },
    { ...fixture, extra: true },
    { ...fixture, ops: [null] },
  ])
    expect(validateDocumentBatch(batch).isErr()).toBe(true);
  expect(parseDocumentBatch("{invalid").isErr()).toBe(true);
});

test("surplus identity pools retain their JSON and apply like consumed-only pools", async () => {
  await assertProperty(
    fc.property(fc.nat(32), fc.nat(32), (revisionCount, controlCount) => {
      const documents = [
        {
          package: {
            document: {
              content: [
                {
                  type: "paragraph",
                  paraId: "00000001",
                  content: [
                    { type: "run", content: [{ type: "text", text: "abc" }] },
                  ],
                },
              ],
            },
          },
        },
        {
          package: {
            document: {
              content: [
                {
                  type: "paragraph",
                  paraId: "00000001",
                  content: [
                    {
                      type: "inlineSdt",
                      properties: { sdtType: "richText", id: 8 },
                      content: [
                        {
                          type: "insertion",
                          info: { id: 5, author: "Editor" },
                          content: [
                            {
                              type: "run",
                              content: [{ type: "text", text: "abc" }],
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
        },
      ] as const satisfies readonly Document[];
      const compact = {
        type: "splitBlock",
        at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 1 },
        newBlockId: "00000002",
        newIds: { revision: [43], control: [9] },
      } as const satisfies DocumentOp;
      const supplied = {
        ...compact,
        newIds: {
          revision: [
            43,
            ...Array.from({ length: revisionCount }, (_, index) => index + 100),
          ],
          control: [
            9,
            ...Array.from({ length: controlCount }, (_, index) => index + 100),
          ],
        },
      };
      const batch = withOp(supplied);
      const decoded = parseDocumentBatch(JSON.stringify(batch));
      if (decoded.isErr()) throw decoded.error;
      expect(decoded.value).toStrictEqual(batch);
      for (const document of documents) {
        const old = applyDocumentOps(document, decoded.value.ops);
        const first = document.package.document.content.at(0);
        const newIds =
          first?.type === "paragraph" &&
          first.content.at(0)?.type === "inlineSdt"
            ? compact.newIds
            : {};
        const trimmed = applyDocumentOps(document, [{ ...compact, newIds }]);
        if (old.isErr()) throw old.error;
        if (trimmed.isErr()) throw trimmed.error;
        expect(old.value).toStrictEqual(trimmed.value);
        const undone = applyDocumentOps(old.value.document, old.value.inverse);
        if (undone.isErr()) throw undone.error;
        expect(undone.value.document).toStrictEqual(document);
      }
    }),
    {
      id: "surplus identity pools retain their JSON and apply like consumed-only pools",
    },
  );
});

test("empty and omitted identity pools decode without a schema change", () => {
  const op = {
    type: "insertText",
    at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
    text: "A",
    runProps: "inherit",
  } as const satisfies DocumentOp;
  for (const input of [
    op,
    { ...op, newIds: {} },
    { ...op, newIds: { revision: [] } },
    { ...op, newIds: { control: [] } },
    { ...op, newIds: { revision: [], control: [] } },
  ]) {
    const batch = withOp(input);
    const decoded = parseDocumentBatch(JSON.stringify(batch));
    if (decoded.isErr()) throw decoded.error;
    expect(decoded.value).toStrictEqual(batch);
  }
  // A peer still on the previous schema (whose sequenced formats record no
  // cut run) is refused as cleanly as any other, and so is its journal.
  for (const schema of [
    1,
    2,
    3,
    DOCUMENT_OP_SCHEMA_VERSION - 1,
    DOCUMENT_OP_SCHEMA_VERSION + 1,
  ]) {
    const decoded = parseDocumentBatch(
      JSON.stringify({ ...withOp(op), schema }),
    );
    expect(decoded.isErr()).toBe(true);
    if (decoded.isErr())
      expect(decoded.error.reason).toBe(
        BATCH_REJECTION_REASONS.UNSUPPORTED_SCHEMA,
      );
    const sequenced = validateSequencedBatch({
      ...withOp(op),
      schema,
      revision: 1,
      effects: [{ type: "none" }],
    });
    expect(sequenced.isErr()).toBe(true);
    if (sequenced.isErr())
      expect(sequenced.error.reason).toBe(
        BATCH_REJECTION_REASONS.UNSUPPORTED_SCHEMA,
      );
  }
});

test("each supported operation validates every supplied field and nested payload", () => {
  for (const op of fixture.ops) {
    expect(validateDocumentBatch(withOp(op)).isOk()).toBe(true);
    expect(validateDocumentBatch(withOp({ ...op, extra: true })).isErr()).toBe(
      true,
    );
    for (const key of Object.keys(op)) {
      expect(
        validateDocumentBatch(withOp({ ...op, [key]: 12345 })).isErr(),
      ).toBe(true);
    }
  }
  const malformed = [
    {
      type: "insertText",
      at: { story: "header", blockId: "00000001", offset: 0 },
      text: "A",
      runProps: "inherit",
    },
    {
      type: "insertText",
      at: { story: "main", blockId: "0000000G", offset: 0 },
      text: "A",
      runProps: "inherit",
    },
    {
      type: "insertText",
      at: {
        story: "main",
        blockId: "00000001",
        offset: 0,
        zeroWidthBefore: -1,
      },
      text: "A",
      runProps: "inherit",
    },
    {
      type: "insertText",
      at: { story: "main", blockId: "00000001", offset: 0 },
      text: "A",
      runProps: { bold: "true" },
    },
    {
      type: "insertText",
      at: { story: "main", blockId: "00000001", offset: 0 },
      text: "A",
      runProps: "inherit",
      revision: { id: 1, author: "A", date: 0 },
    },
    {
      type: "insertText",
      at: { story: "main", blockId: "00000001", offset: 0 },
      text: "A",
      runProps: "inherit",
      revision: {
        id: 1,
        author: "A",
        date: "2026-01-01T00:00:00Z",
        suggestionId: 7,
      },
    },
    {
      type: "insertContent",
      at: { story: "main", blockId: "00000001", offset: 0 },
      slice: {
        content: [{ type: "run", content: [{ type: "text", text: 0 }] }],
        openStart: 0,
        openEnd: 0,
      },
    },
    {
      type: "insertBlocks",
      story: "main",
      at: { type: "before", blockId: "00000001" },
      blocks: [{ type: "paragraph", paraId: "00000002", content: [null] }],
    },
    { type: "unknown" },
  ];
  for (const op of malformed)
    expect(validateDocumentBatch(withOp(op)).isErr()).toBe(true);
});

test("wire validation accepts a revision stamp naming its suggestion", () => {
  expect(
    validateDocumentBatch(
      withOp({
        type: "insertText",
        at: { story: "main", blockId: "00000001", offset: 0 },
        text: "A",
        runProps: "inherit",
        revision: {
          id: 1,
          author: "A",
          date: "2026-01-01T00:00:00Z",
          suggestionId: "s1",
        },
      }),
    ).isOk(),
  ).toBe(true);
});

test("wire validation refuses non-JSON data without executing getters", () => {
  const cycle: Record<string, unknown> = {};
  cycle["self"] = cycle;
  let getterRead = false;
  const getter = Object.defineProperty({}, "ops", {
    enumerable: true,
    get: () => {
      getterRead = true;
      return [];
    },
  });
  const sparse = Array(1);
  for (const value of [
    cycle,
    getter,
    sparse,
    { ...fixture, actor: undefined },
    { ...fixture, actor: new Date() },
    { ...fixture, baseRev: NaN },
    { ...fixture, baseRev: -0 },
    { ...fixture, baseRev: Infinity },
    { ...fixture, actor: () => "actor" },
    { ...fixture, actor: 1n },
    { ...fixture, [Symbol("hidden")]: true },
  ]) {
    expect(validateDocumentBatch(value).isErr()).toBe(true);
  }
  expect(getterRead).toBe(false);
  let deep: unknown = "leaf";
  for (let index = 0; index < 80; index += 1) deep = { child: deep };
  expect(validateDocumentBatch(deep).isErr()).toBe(true);
});

test("wire byte limit counts UTF-8 bytes and parser input", () => {
  expect(parseDocumentBatch(" ".repeat(MAX_BATCH_WIRE_BYTES + 1)).isErr()).toBe(
    true,
  );
  expect(
    validateDocumentBatch({
      ...fixture,
      actor: "😀".repeat(MAX_BATCH_WIRE_BYTES / 3),
    }).isErr(),
  ).toBe(true);
});

test("actual text inverses normalize absent optional fields and remain decodable", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "00000001",
            content: [
              { type: "run", content: [{ type: "text", text: "abc" }] },
            ],
          },
        ],
      },
    },
  };
  const at = (offset: number) => ({
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    offset,
  });
  const operations = [
    { type: "insertText", at: at(1), text: "X", runProps: "inherit" },
    { type: "deleteRange", from: at(0), to: at(2) },
  ] as const satisfies readonly DocumentOp[];
  for (const op of operations) {
    const applied = applyDocumentOps(document, [op]);
    if (applied.isErr()) throw applied.error;
    const inverseBatch = validateDocumentBatch({
      ...fixture,
      ops: applied.value.inverse,
    });
    expect(inverseBatch.isOk()).toBe(true);
    if (inverseBatch.isErr()) throw inverseBatch.error;
    const undone = applyDocumentOps(
      applied.value.document,
      inverseBatch.value.ops,
    );
    if (undone.isErr()) throw undone.error;
    expect(undone.value.document).toEqual(document);
  }
});

test("property-review and section-boundary payloads decode; undeclared fields refuse", () => {
  const operations = [
    {
      type: "setRunProps",
      from: { story: "main", blockId: "00000001", offset: 0 },
      to: { story: "main", blockId: "00000001", offset: 1 },
      patch: {},
      propertyReview: "append",
    },
    {
      type: "setParagraphProps",
      story: "main",
      blockId: "00000001",
      patch: {},
      propertyReview: "append",
    },
    {
      type: "splitBlock",
      at: { story: "main", blockId: "00000001", offset: 1 },
      newBlockId: "00000002",
      firstSectionProperties: {},
    },
    {
      type: "splitBlock",
      at: { story: "main", blockId: "00000001", offset: 1 },
      newBlockId: "00000002",
      sectionView: { expected: [], restore: [] },
    },
    {
      type: "joinBlocks",
      story: "main",
      blockId: "00000001",
      nextBlockId: "00000002",
      sectionBoundary: "remove",
    },
    {
      type: "joinBlocks",
      story: "main",
      blockId: "00000001",
      nextBlockId: "00000002",
      sectionView: { expected: [], restore: [] },
    },
  ] as const satisfies readonly DocumentOp[];
  for (const op of operations)
    expect(validateDocumentBatch(withOp(op)).isErr()).toBe(
      op.type === "setParagraphProps",
    );
});

test("older batch schemas and persisted batches are refused structurally", async () => {
  for (const schema of Array.from(
    { length: DOCUMENT_OP_SCHEMA_VERSION - 1 },
    (_, index) => index + 1,
  )) {
    const source = { ...fixture, schema };
    const snapshot = structuredClone(source);
    const result = validateDocumentBatch(source);
    expect(result.isErr()).toBe(true);
    if (result.isErr())
      expect(result.error.reason).toBe(
        BATCH_REJECTION_REASONS.UNSUPPORTED_SCHEMA,
      );
    expect(source).toStrictEqual(snapshot);
  }
  const batches: unknown = await Bun.file(
    path.join(import.meta.dir, "__fixtures__", "batches-v5.json"),
  ).json();
  if (!Array.isArray(batches))
    throw new Error("Historical batch fixture must be an array.");
  for (const source of batches) {
    const result = validateDocumentBatch(source);
    expect(result.isErr()).toBe(true);
    if (result.isErr())
      expect(result.error.reason).toBe(
        BATCH_REJECTION_REASONS.UNSUPPORTED_SCHEMA,
      );
  }
});

test("every table family decodes alone and beside text operations", () => {
  const exercised = new Set<string>();
  const text = fixture.ops.at(0);
  if (!text) throw new Error("Fixture text operation missing.");
  for (const { op } of envelopes()) {
    if (!Object.hasOwn(TABLE_EXCLUSIVE_OP_TYPES, op.type)) continue;
    exercised.add(op.type);
    for (const ops of [[op], [text, op], [op, text]]) {
      const batch = { ...fixture, ops };
      const before = structuredClone(batch);
      const result = validateDocumentBatch(batch);
      if (result.isErr()) throw result.error;
      expect(result.value.ops).toStrictEqual(ops);
      expect(batch).toStrictEqual(before);
    }
  }
  expect([...exercised].toSorted()).toEqual(
    Object.keys(TABLE_EXCLUSIVE_OP_TYPES).toSorted(),
  );
});

test("embedded records refuse undeclared fields, unknown kinds and malformed ids", () => {
  const table = envelopes().find(({ op }) => op.type === "insertTable")?.op;
  if (table?.type !== "insertTable") throw new Error("Table fixture missing.");
  const row = table.table.rows.at(0);
  const cell = row?.cells.at(0);
  if (row === undefined || cell === undefined)
    throw new Error("Table fixture has no cell.");
  const withCell = (content: unknown) => ({
    ...table,
    table: {
      ...table.table,
      rows: [{ ...row, cells: [{ ...cell, content }] }],
    },
  });
  const paragraphOf = (fields: object) => ({
    type: "paragraph",
    paraId: "0000ABCD",
    content: [],
    ...fields,
  });
  expect(
    validateDocumentBatch(withOp(withCell([paragraphOf({})]))).isOk(),
  ).toBe(true);
  for (const content of [
    [paragraphOf({ paraId: "not-hex" })],
    [paragraphOf({ script: "x" })],
    [paragraphOf({ content: [{ type: "unknownInline" }] })],
    [paragraphOf({ content: [{ type: "run", content: [{ type: "image" }] }] })],
    [paragraphOf({ formatting: { bold: true } })],
    [paragraphOf({ formatting: { keepNext: "yes" } })],
    [{ type: "unknownBlock" }],
  ])
    expect(validateDocumentBatch(withOp(withCell(content))).isErr()).toBe(true);
});

test("a drawing record decodes only as one of the model's drawings", () => {
  const table = envelopes().find(({ op }) => op.type === "insertTable")?.op;
  if (table?.type !== "insertTable") throw new Error("Table fixture missing.");
  const row = table.table.rows.at(0);
  const cell = row?.cells.at(0);
  if (row === undefined || cell === undefined)
    throw new Error("Table fixture has no cell.");
  const decodes = (drawing: object) =>
    validateDocumentBatch(
      withOp({
        ...table,
        table: {
          ...table.table,
          rows: [
            {
              ...row,
              cells: [
                {
                  ...cell,
                  content: [
                    {
                      type: "paragraph",
                      paraId: "0000ABCD",
                      content: [
                        {
                          type: "run",
                          content: [{ type: "drawing", image, ...drawing }],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      }),
    ).isOk();
  const lifted = [{ path: [0, 1], text: "fingerprint" }];
  const image = {
    type: "image",
    size: { width: 914_400, height: 457_200 },
    wrap: { type: "inline" },
  };
  const preview = {
    rawXml: "<w:drawing/>",
    rawImageFingerprint: "{}",
    rawXmlMode: "previewOnly",
  };
  const preserved = { rawXml: "<w:drawing/>", rawXmlMode: "preserveOnly" };
  for (const drawing of [
    {},
    { rawXml: "<w:drawing/>", rawImageFingerprint: "{}" },
    preserved,
    preview,
    { ...preview, liftedTextBoxes: lifted },
  ])
    expect(decodes(drawing)).toBe(true);
  for (const drawing of [
    { liftedTextBoxes: lifted },
    { ...preserved, liftedTextBoxes: lifted },
    { ...preserved, rawImageFingerprint: "{}" },
    { rawXmlMode: "preserveOnly" },
    { ...preview, rawImageFingerprint: undefined },
    { ...preview, rawXmlMode: "editable" },
    { ...preview, liftedTextBoxes: [] },
    { ...preview, liftedTextBoxes: [{ path: ["0"], text: "fingerprint" }] },
    { ...preview, liftedTextBoxes: [{ path: [], text: "x" }] },
    { ...preview, liftedTextBoxes: [{ path: [0] }] },
    { ...preview, liftedTextBoxes: [{ path: [0], text: "x", extra: 1 }] },
    // An image serialization cannot write: no size, no wrap, or no image.
    { image: {} },
    { image: { type: "image", wrap: image.wrap } },
    { image: { type: "image", size: image.size } },
    { image: { ...image, wrap: { type: "sideways" } } },
  ])
    expect(decodes(drawing)).toBe(false);
});

test("table-side and list-start insertion effects are validated by boundary variant without rewriting schema14", () => {
  expect(tableBoundarySequencedFixtures).toHaveLength(6);
  for (const sample of tableBoundarySequencedFixtures) {
    expect(validateSequencedBatch(sample).isOk()).toBe(true);
    const mismatched = {
      ...sample,
      effects: sample.effects.map(() => ({ type: "none" })),
    };
    expect(validateSequencedBatch(mismatched).isErr()).toBe(true);
    const old = validateSequencedBatch({ ...sample, schema: 14 });
    expect(old.isErr()).toBe(true);
    if (old.isErr()) expect(old.error.reason).toBe("unsupportedSchema");
  }
});

test("paragraph records and operation targets decode to uppercase without changing text", () => {
  for (const id of ["0000000a", "4eBe0123", "7fffffff", "7FFFFFFF"]) {
    const at = { story: OP_STORIES.MAIN, blockId: id, offset: 0 };
    for (const op of [
      { type: "insertText", at, text: id, runProps: "inherit" },
      {
        type: "insertBlocks",
        story: OP_STORIES.MAIN,
        at: { type: "before", blockId: "00000001" },
        blocks: [{ type: "paragraph", paraId: id, textId: id, content: [] }],
      },
    ] satisfies DocumentOp[]) {
      const result = validateDocumentBatch(withOp(op));
      expect(result.isOk()).toBe(true);
      if (result.isOk()) {
        const key = id.toUpperCase();
        expect(result.value.ops.at(0)).toEqual(
          op.type === "insertText"
            ? { ...op, at: { ...at, blockId: key } }
            : {
                ...op,
                blocks: [
                  { type: "paragraph", paraId: key, textId: key, content: [] },
                ],
              },
        );
      }
      expect(at.blockId).toBe(id);
    }
  }
});

test("paragraph edits, position transforms and collisions ignore independent hex case", async () => {
  const spelling = fc
    .array(fc.boolean(), { minLength: 8, maxLength: 8 })
    .map((mask) =>
      [..."1abcdefa"]
        .map((char, index) => (mask[index] ? char.toUpperCase() : char))
        .join(""),
    );
  await assertProperty(
    fc.property(spelling, spelling, spelling, (paraId, blockId, newBlockId) => {
      const create = validateDocumentBatch(
        withOp({
          type: "insertBlocks",
          story: OP_STORIES.MAIN,
          at: { type: "before", blockId: "00000001" },
          blocks: [{ type: "paragraph", paraId, content: [] }],
        }),
      )
        .unwrap()
        .ops.at(0);
      if (create?.type !== "insertBlocks") throw new Error("Missing paragraph");
      const doc: Document = {
        package: { document: { content: [...create.blocks] } },
      };
      const key = "1ABCDEFA";
      const at = { story: OP_STORIES.MAIN, blockId, offset: 0 };
      const op = {
        type: "insertText",
        at,
        text: "A",
        runProps: "inherit",
      } as const;
      const batch = validateDocumentBatch(withOp(op)).unwrap();
      const edited = applyDocumentOps(doc, batch.ops).unwrap();
      const expected = applyDocumentOps(doc, [
        { ...op, at: { ...at, blockId: key } },
      ]).unwrap();
      expect(edited.document).toStrictEqual(expected.document);
      expect(edited.document.package.document.content.at(0)).toMatchObject({
        paraId: key,
      });
      const point = { ...at, blockId: key };
      expect(
        transformPosition(point, [{ ...batch, revision: batch.baseRev + 1 }]),
      ).toEqual({ ...point, offset: 1 });
      expect(
        applyDocumentOps(
          doc,
          validateDocumentBatch(
            withOp({ type: "splitBlock", at, newBlockId }),
          ).unwrap().ops,
        ).isErr(),
      ).toBe(true);
    }),
    {
      id: "paragraph edits, position transforms and collisions ignore independent hex case",
    },
  );
});
