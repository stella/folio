/**
 * A `setRunProps` that crosses the wire can be saved.
 *
 * The wire validator is the boundary a peer's run properties meet: whatever
 * it accepts is applied and later written. The property replaces or removes
 * one value at any depth of a fully stated property set, so every nested
 * record is reached, and holds the validator to two things: a value of
 * another JSON kind than the model states is refused, and a patch it lets
 * through applies and saves.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  type SetRunPropsOp,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Document, TextFormatting } from "../types/document";
import {
  LEADING_CHILD,
  malformed,
  pathsIn,
  peerBatch,
  REPLACEMENTS,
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

/** Every nested record the model states for run properties, each with a value. */
const STATED_IN_FULL = {
  bold: true,
  boldCs: true,
  italic: true,
  italicCs: false,
  underline: { style: "double", color: { rgb: "FF0000", auto: false } },
  strike: false,
  doubleStrike: false,
  vertAlign: "superscript",
  smallCaps: false,
  allCaps: false,
  hidden: false,
  noProof: true,
  color: {
    rgb: "00FF00",
    themeColor: "accent1",
    themeTint: "80",
    themeShade: "40",
  },
  highlight: "yellow",
  shading: {
    color: { auto: true },
    fill: { rgb: "CCCCCC" },
    pattern: "pct10",
    preservedAttributes: [
      {
        namespace: "http://schemas.microsoft.com/office/word/2010/wordml",
        name: "shadingTint",
        value: "1",
      },
      { name: "kept", value: "2" },
    ],
  },
  fontSize: 24,
  fontSizeCs: 24,
  fontFamily: {
    ascii: "Arial",
    hAnsi: "Arial",
    eastAsia: "SimSun",
    cs: "Arial",
    hint: "eastAsia",
    asciiTheme: "minorHAnsi",
    hAnsiTheme: "minorHAnsi",
    eastAsiaTheme: "minorEastAsia",
    csTheme: "minorBidi",
  },
  language: { val: "cs-CZ", eastAsia: "ja-JP", bidi: "ar-SA" },
  spacing: 20,
  position: 2,
  scale: 90,
  kerning: 28,
  effect: "shimmer",
  emphasisMark: "dot",
  emboss: false,
  imprint: false,
  outline: false,
  shadow: false,
  rtl: false,
  cs: false,
  styleId: "Emphasis",
  preserved: {
    children: [
      {
        index: 0,
        xml: '<w:specVanish xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
      },
      LEADING_CHILD,
    ],
  },
} as const satisfies TextFormatting;

const opWith = (patch: unknown) => ({
  type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
  from: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: 0 },
  to: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: 3 },
  patch,
});

describe("a setRunProps from the wire", () => {
  test("whatever the wire accepts applies and saves; a value of another kind is refused", async () => {
    const document = await text();
    const saves = async (op: SetRunPropsOp) => {
      const applied = applyDocumentOps(document, [op]);
      if (applied.isErr())
        throw new Error(`apply refused: ${applied.error.message}`);
      const saved = await repackDocx(applied.value.document, {
        updateModifiedDate: false,
      });
      await parseDocx(saved, { preloadFonts: false });
      return saved;
    };

    // The fully stated property set itself crosses and saves.
    const accepted = peerBatch("set-run-props", opWith(STATED_IN_FULL));
    expect(accepted.isOk()).toBe(true);
    if (accepted.isOk()) {
      const [op] = accepted.value.ops;
      if (op?.type === DOCUMENT_OP_TYPES.SET_RUN_PROPS) {
        const zip = await ZipArchive.read(await saves(op));
        const xml = await zip.entry("word/document.xml")?.text();
        expect(xml).toContain(`<w:rPr>${LEADING_CHILD.xml}<w:specVanish`);
      }
    }

    await assertProperty(
      fc.asyncProperty(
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
          const decoded = peerBatch("set-run-props", opWith(json));
          if (ofAnotherKind) expect(decoded.isErr()).toBe(true);
          if (decoded.isErr()) return;
          const [op] = decoded.value.ops;
          expect(op?.type).toBe(DOCUMENT_OP_TYPES.SET_RUN_PROPS);
          if (op?.type !== DOCUMENT_OP_TYPES.SET_RUN_PROPS) return;
          await saves(op);
        },
      ),
      {
        id: "a setRunProps the wire accepts applies and saves, and one of another kind is refused",
        numRuns: 300,
        examples: [
          [["underline", "style"], 1],
          [["shading", "preservedAttributes", 0, "value"], {}],
          [["shading", "preservedAttributes", 0, "namespace"], "x"],
          [["preserved", "children", 0, "xml"], []],
          [["preserved", "children", 0, "xml"], "x"],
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
        opWith({ shading: { preservedAttributes } }),
      ).isOk(),
    ).toBe(accepted);
  }
});

test("property sequence positions start at -1 and must be safe integers", () => {
  for (const index of [-2, -1.5, 0.5, Number.MAX_SAFE_INTEGER + 1]) {
    const preserved = { children: [{ ...LEADING_CHILD, index }] };
    expect(peerBatch("position", opWith({ preserved })).isErr()).toBe(true);
  }
});
