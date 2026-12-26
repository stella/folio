/**
 * A `setParagraphProps` that crosses the wire can be saved.
 *
 * The wire validator is the boundary a peer's paragraph properties meet: whatever
 * it accepts is applied and later written. The property replaces or removes
 * one value at any depth of a fully stated property set, so every nested
 * record is reached, and holds the validator to two things: a value of
 * another JSON kind than the model states is refused, and a patch it lets
 * through applies and saves.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  type SetParagraphPropsOp,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type {
  BorderSpec,
  Document,
  ParagraphFormatting,
  PreservedAttribute,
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

const BLOCK_ID = "10000001";
const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
].join(" ");

const text = async (): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body><w:p w14:paraId="${BLOCK_ID}"><w:r><w:t>abc</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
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
const BORDER = {
  style: "single",
  color: { rgb: "FF0000" },
  size: 4,
  space: 1,
  shadow: false,
  frame: false,
  preservedAttributes: ATTRIBUTES,
} satisfies BorderSpec;

/** Every nested record the model states for paragraph properties, each with a value. */
const STATED_IN_FULL = {
  alignment: "center",
  bidi: false,
  kinsoku: true,
  autoSpaceDE: true,
  autoSpaceDN: true,
  overflowPunctuation: true,
  spaceBefore: 120,
  spaceAfter: 240,
  lineSpacing: 276,
  lineSpacingRule: "auto",
  snapToGrid: true,
  beforeAutospacing: false,
  afterAutospacing: false,
  spacingExplicit: { before: true, after: true },
  spacingPreservedAttributes: ATTRIBUTES,
  indentLeft: 720,
  indentRight: 0,
  indentFirstLine: 360,
  hangingIndent: false,
  indentPreservedAttributes: ATTRIBUTES,
  borders: {
    top: BORDER,
    bottom: { ...BORDER, style: { kind: "unrecognised", raw: "custom" } },
    left: BORDER,
    right: BORDER,
    between: BORDER,
    bar: BORDER,
  },
  shading: { fill: { rgb: "CCCCCC" }, pattern: "clear" },
  tabs: [
    { position: 720, alignment: "left", leader: "dot" },
    { position: 1440, alignment: "decimal", preservedAttributes: ATTRIBUTES },
  ],
  keepNext: true,
  keepLines: false,
  widowControl: true,
  pageBreakBefore: false,
  contextualSpacing: false,
  numPr: { kind: "levelOnly", ilvl: 1 },
  numberingStyleIndentOverrides: { left: true, firstLine: false },
  outlineLevel: { kind: "heading", level: 2 },
  styleId: "Heading3",
  frame: {
    dropCap: "drop",
    lines: 3,
    width: 1440,
    height: 720,
    hSpace: 0,
    vSpace: 0,
    hAnchor: "text",
    vAnchor: "page",
    x: 0,
    y: 0,
    xAlign: "left",
    yAlign: "top",
    wrap: "around",
    preservedAttributes: ATTRIBUTES,
  },
  suppressLineNumbers: false,
  suppressAutoHyphens: false,
  runProperties: { bold: true, color: { rgb: "0000FF" } },
  runInWithNext: false,
  preserved: {
    children: [
      {
        index: 0,
        xml: '<w:mirrorIndents xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
      },
      LEADING_CHILD,
    ],
  },
} satisfies ParagraphFormatting;

const opWith = (patch: unknown) => ({
  type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
  story: OP_STORIES.MAIN,
  blockId: BLOCK_ID,
  patch,
});

describe("a setParagraphProps from the wire", () => {
  test("whatever the wire accepts applies and saves; a value of another kind is refused", async () => {
    const document = await text();
    const saves = async (op: SetParagraphPropsOp) => {
      const applied = applyDocumentOps(document, [op]);
      if (applied.isErr())
        throw new Error(`apply refused: ${applied.error.message}`);
      const saved = await repackDocx(applied.value.document, {
        updateModifiedDate: false,
      });
      await parseDocx(saved, { preloadFonts: false });
    };

    // The fully stated property set itself crosses and saves.
    const accepted = peerBatch("set-paragraph-props", opWith(STATED_IN_FULL));
    expect(accepted.isOk()).toBe(true);
    if (accepted.isOk()) {
      const [op] = accepted.value.ops;
      if (op?.type === DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS) await saves(op);
    }

    await assertProperty(
      fc.property(
        fc.constantFrom(...pathsIn(STATED_IN_FULL)),
        fc.constantFrom(...REPLACEMENTS),
        async (path, replacement) => {
          const { json, ofAnotherKind } = malformed({
            value: STATED_IN_FULL,
            path,
            replacement,
            // A patch's top-level null removes that property; below it, null
            // is not a model value.
            nullStates: path.length === 1,
          });
          const decoded = peerBatch("set-paragraph-props", opWith(json));
          if (ofAnotherKind) expect(decoded.isErr()).toBe(true);
          if (decoded.isErr()) return;
          const [op] = decoded.value.ops;
          expect(op?.type).toBe(DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS);
          if (op?.type !== DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS) return;
          await saves(op);
        },
      ),
      {
        id: "a setParagraphProps the wire accepts applies and saves, and one of another kind is refused",
        numRuns: 300,
        examples: [
          [["borders", "top", "style"], 1],
          [["tabs", 0, "alignment"], 1],
          [["numPr", "ilvl"], "x"],
          [["outlineLevel", "level"], "x"],
          [["frame", "wrap"], 1],
          [["runProperties", "color"], "x"],
          [["spacingPreservedAttributes", 0, "namespace"], "x"],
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
        opWith({ spacingPreservedAttributes: preservedAttributes }),
      ).isOk(),
    ).toBe(accepted);
  }
});

test("direct and inherited references use the writer's signed id domain", () => {
  for (const [numId, accepted] of WIRE_ID_BOUNDARIES) {
    for (const key of ["numPr", "numPrFromStyle"])
      expect(
        peerBatch(
          "numbering-reference",
          opWith({ [key]: { kind: "reference", numId } }),
        ).isOk(),
      ).toBe(accepted);
  }
});
