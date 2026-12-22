/**
 * A `createNumberingInstance` that crosses the wire can be saved.
 *
 * The wire validator is the boundary a peer's numbering definitions meet:
 * whatever it accepts is applied and later written. The property replaces or
 * removes one value at any depth below a fully stated instance and abstract
 * definition, so every nested record is reached, and holds the validator to
 * two things: a value of another JSON kind than the model states is refused,
 * and an operation it lets through applies and saves.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  applyDocumentOps,
  type CreateNumberingInstanceOp,
  DOCUMENT_OP_TYPES,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type {
  AbstractNumbering,
  Document,
  ListLevel,
  NumberingInstance,
  PreservedAttribute,
  PreservedMarkup,
} from "../types/document";
import {
  LEADING_CHILD,
  malformed,
  pathsIn,
  peerBatch,
  REPLACEMENTS,
  WIRE_ID_BOUNDARIES,
} from "./__tests__/wireMutations";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const text = async (): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="10000001"><w:r><w:t>abc</w:t></w:r></w:p><w:sectPr/></w:body></w:document>',
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

const ATTRIBUTES = [
  {
    namespace: "http://schemas.microsoft.com/office/word/2010/wordml",
    name: "kept",
    value: "1",
  },
  { name: "kept", value: "2" },
] satisfies PreservedAttribute[];
const PRESERVED = {
  children: [
    {
      index: 0,
      xml: '<w:kept xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
    },
    LEADING_CHILD,
  ],
} satisfies PreservedMarkup;

const LEVEL = {
  ilvl: 0,
  tplc: "04090001",
  tentative: false,
  start: 1,
  numFmt: "decimal",
  lvlText: "%1.",
  lvlJc: "left",
  suffix: "tab",
  pStyle: "ListParagraph",
  lvlPicBulletId: 0,
  pPr: { indentLeft: 720, hangingIndent: true, indentFirstLine: 360 },
  rPr: { bold: true, color: { rgb: "FF0000" } },
  lvlRestart: 0,
  isLgl: false,
  legacy: { legacy: true, legacySpace: 0, legacyIndent: 360 },
  preserved: PRESERVED,
  preservedAttributes: ATTRIBUTES,
} satisfies ListLevel;

/** Every nested record the model states for a numbering instance. */
const STATED_IN_FULL = {
  num: {
    numId: 1,
    abstractNumId: 1,
    levelOverrides: [
      {
        ilvl: 0,
        startOverride: 3,
        lvl: LEVEL,
        preserved: PRESERVED,
        preservedAttributes: ATTRIBUTES,
      },
    ],
    preserved: PRESERVED,
    preservedAttributes: ATTRIBUTES,
  } satisfies NumberingInstance,
  abstractNum: {
    abstractNumId: 1,
    nsid: "1A2B3C4D",
    multiLevelType: "hybridMultilevel",
    tmpl: "0409001F",
    levels: [LEVEL, { ...LEVEL, ilvl: 1, numFmt: "lowerLetter" }],
    name: "Outline",
    preserved: PRESERVED,
    preservedAttributes: ATTRIBUTES,
  } satisfies AbstractNumbering,
};

const opWith = (fields: unknown) => ({
  type: DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE,
  ...Object(fields),
});

describe("a createNumberingInstance from the wire", () => {
  test("whatever the wire accepts applies and saves; a value of another kind is refused", async () => {
    const document = await text();
    const saves = async (op: CreateNumberingInstanceOp) => {
      const applied = applyDocumentOps(document, [op]);
      if (applied.isErr())
        throw new Error(`apply refused: ${applied.error.message}`);
      const saved = await repackDocx(applied.value.document, {
        updateModifiedDate: false,
      });
      await parseDocx(saved, { preloadFonts: false });
    };

    // The fully stated definitions themselves cross and save.
    const accepted = peerBatch(
      "create-numbering-instance",
      opWith(STATED_IN_FULL),
    );
    expect(accepted.isOk()).toBe(true);
    if (accepted.isOk()) {
      const [op] = accepted.value.ops;
      if (op?.type === DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE)
        await saves(op);
    }

    await assertProperty(
      fc.asyncProperty(
        // Below the two definitions: dropping the abstract definition whole
        // names one the document lacks, which apply refuses by design.
        fc.constantFrom(
          ...pathsIn(STATED_IN_FULL).filter((path) => path.length > 1),
        ),
        fc.constantFrom(...REPLACEMENTS),
        async (path, replacement) => {
          const { json, ofAnotherKind } = malformed({
            value: STATED_IN_FULL,
            path,
            replacement,
            nullStates: false,
          });
          const decoded = peerBatch("create-numbering-instance", opWith(json));
          if (ofAnotherKind) expect(decoded.isErr()).toBe(true);
          if (decoded.isErr()) return;
          const [op] = decoded.value.ops;
          expect(op?.type).toBe(DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE);
          if (op?.type !== DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE) return;
          await saves(op);
        },
      ),
      {
        id: "a createNumberingInstance the wire accepts applies and saves, and one of another kind is refused",
        numRuns: 300,
        examples: [
          [["num", "levelOverrides", 0, "lvl", "numFmt"], 1],
          [["abstractNum", "levels", 0, "pPr", "indentLeft"], "x"],
          [["abstractNum", "levels", 1, "legacy"], "x"],
          [["abstractNum", "multiLevelType"], 1],
          [["num", "preserved", "children", 0, "xml"], []],
          [["num", "preserved", "children", 0, "xml"], "x"],
          [
            ["abstractNum", "levels", 0, "preservedAttributes", 0, "namespace"],
            "x",
          ],
        ],
      },
    );
  });
});

test("attribute names must be local names and cannot declare a namespace", () => {
  for (const [name, accepted] of [
    ["kept", true],
    ["xmlns", false],
    ["a b", false],
  ] as const) {
    const preservedAttributes = [{ name, value: "1" }];
    expect(
      peerBatch(
        "attribute-name",
        opWith({ num: { ...STATED_IN_FULL.num, preservedAttributes } }),
      ).isOk(),
    ).toBe(accepted);
  }
});

test("every numbering identity uses the writer's signed domain", () => {
  const { num, abstractNum } = STATED_IN_FULL;
  for (const [id, accepted] of WIRE_ID_BOUNDARIES) {
    for (const fields of [
      { num: { ...num, numId: id } },
      { num: { ...num, abstractNumId: id } },
      { num, abstractNum: { ...abstractNum, abstractNumId: id } },
      {
        num,
        abstractNum: {
          ...abstractNum,
          levels: [{ ...LEVEL, lvlPicBulletId: id }],
        },
      },
      {
        num,
        expected: {
          type: "definitions",
          value: { nums: [], abstractNums: [], danglingNumIds: [id] },
        },
      },
    ])
      expect(peerBatch("numbering-id", opWith(fields)).isOk()).toBe(accepted);
  }
});
