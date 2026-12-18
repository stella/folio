/**
 * The attr codec is the one crossing between the model's numbering union and
 * the persisted `numPr` attr. Before it existed the two tiers traded values
 * directly and each read the other's shape as its own: `toProseDoc` stored a
 * model `ParagraphFormatting` verbatim in `_originalFormatting` while the attr
 * beside it held the two `<w:numPr>` slots, and `paragraphRejectOriginalFormatting`
 * copied the slots back into that model-typed field — where
 * `sameStatedParagraphNumbering` switches on `kind` and a slot pair has none,
 * so an untouched save started materialising numbering as direct formatting.
 */

import { Panic } from "better-result";
import { describe, expect, test } from "bun:test";

import {
  type ParagraphNumberingOverride,
  paragraphNumberingReference,
} from "@stll/docx-core/model";

import { paragraphRejectOriginalFormatting } from "./commands/propertyChangeScope";
import {
  effectiveParagraphNumbering,
  effectiveParagraphNumberingReference,
  paragraphNumberingAttr,
  paragraphNumberingFromAttrValue,
  readParagraphNumberingAttr,
} from "./numberingAttr";

describe("paragraphNumberingFromAttrValue", () => {
  test.each([
    [
      "a cancellation",
      { kind: "none" },
      paragraphNumberingAttr({ kind: "none" }),
    ],
    [
      "a reference with a level",
      { kind: "reference", numId: 4, ilvl: 2 },
      paragraphNumberingAttr(
        paragraphNumberingReference({ numId: 4, ilvl: 2 }),
      ),
    ],
    [
      "a reference without one",
      { kind: "reference", numId: 4 },
      paragraphNumberingAttr(paragraphNumberingReference({ numId: 4 })),
    ],
    [
      "a level alone",
      { kind: "levelOnly", ilvl: 3 },
      paragraphNumberingAttr({ kind: "levelOnly", ilvl: 3 }),
    ],
  ])("accepts %s", (_name, stored, expected) => {
    expect(paragraphNumberingFromAttrValue(stored)).toEqual(expected);
  });

  test.each([
    ["the pre-union slot pair", { numId: 4, ilvl: 2 }],
    ["the pre-union cancellation", { numId: 0 }],
    ["an unknown kind", { kind: "sentinel", numId: 4 }],
    ["the reserved id inside a reference", { kind: "reference", numId: 0 }],
    ["a negative id", { kind: "reference", numId: -1 }],
    ["a fractional level", { kind: "reference", numId: 1, ilvl: 0.5 }],
    ["a level alone with no level", { kind: "levelOnly" }],
    ["an array", [{ kind: "none" }]],
    ["a bare number", 4],
  ])("refuses %s", (_name, stored) => {
    expect(paragraphNumberingFromAttrValue(stored)).toBeNull();
  });

  test("a reference states no level unless the attr did", () => {
    expect(
      paragraphNumberingFromAttrValue({ kind: "reference", numId: 4 }),
    ).not.toHaveProperty("ilvl");
  });
});

describe("paragraphNumberingAttr", () => {
  test("mints a value the shape check accepts, for every arm", () => {
    for (const numbering of [
      { kind: "none" },
      paragraphNumberingReference({ numId: 2 }),
      paragraphNumberingReference({ numId: 2, ilvl: 5 }),
      { kind: "levelOnly", ilvl: 5 },
    ] as const) {
      const minted: ParagraphNumberingOverride =
        paragraphNumberingAttr(numbering);
      expect(minted).toEqual(numbering);
      const decoded: ParagraphNumberingOverride | null =
        paragraphNumberingFromAttrValue(minted);
      expect(decoded).toEqual(numbering);
    }
  });
});

describe("readParagraphNumberingAttr", () => {
  test("reads the attr's absent state as absent", () => {
    expect(readParagraphNumberingAttr(null)).toBeNull();
    expect(readParagraphNumberingAttr(undefined)).toBeNull();
  });

  test("panics on a shape this build does not store, instead of ignoring it", () => {
    expect(() => readParagraphNumberingAttr({ numId: 4, ilvl: 2 })).toThrow(
      Panic,
    );
  });
});

describe("a rejected w:pPrChange rebuilds the serializer's pPr source", () => {
  test("carries the stored numbering across as the union", () => {
    expect(
      paragraphRejectOriginalFormatting(
        {
          numPr: paragraphNumberingAttr(
            paragraphNumberingReference({ numId: 1, ilvl: 0 }),
          ),
        },
        null,
      ),
    ).toEqual({ numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }) });
  });

  test("drops the numbering a record states nothing about", () => {
    expect(
      paragraphRejectOriginalFormatting({ styleId: "Normal" }, null),
    ).toEqual({
      styleId: "Normal",
    });
  });

  /**
   * The leak, as a refusal. A record carrying the pre-union slot pair used to
   * be copied into `_originalFormatting` unexamined, and the serializer then
   * compared it against a union and found it different from itself. That the
   * snapshot type no longer admits the pair is proved in
   * `typecheck/prosemirror/numberingAttr.typecheck.ts`; persisted documents
   * still carry it, so the refusal has to hold at runtime too.
   */
  test("refuses a record carrying the pre-union shape", () => {
    // SAFETY: the pre-union shape is the fixture. This build cannot mint it,
    // and a record stored by one that could is the input under test.
    const storedByAnOlderBuild = {
      numPr: { numId: 1, ilvl: 0 },
    } as unknown as Parameters<typeof paragraphRejectOriginalFormatting>[0];
    expect(() =>
      paragraphRejectOriginalFormatting(storedByAnOlderBuild, null),
    ).toThrow(Panic);
  });
});

describe("effective paragraph numbering", () => {
  test.each([
    { numPr: undefined, numPrFromStyle: undefined },
    {
      numPr: paragraphNumberingAttr({ kind: "none" }),
      numPrFromStyle: undefined,
    },
    {
      numPr: paragraphNumberingAttr({ kind: "levelOnly", ilvl: 3 }),
      numPrFromStyle: undefined,
    },
  ])("no effective reference is typed none, never level zero", (sources) => {
    expect(effectiveParagraphNumbering(sources)).toEqual({ kind: "none" });
    expect(effectiveParagraphNumberingReference(sources)).toBeUndefined();
  });

  test("only an existing reference defaults an omitted level to zero", () => {
    const stated = paragraphNumberingAttr(
      paragraphNumberingReference({ numId: 4 }),
    );
    expect(
      effectiveParagraphNumberingReference({
        numPr: stated,
        numPrFromStyle: undefined,
      }),
    ).toEqual(paragraphNumberingReference({ numId: 4, ilvl: 0 }));
    expect(stated).toEqual(
      paragraphNumberingAttr(paragraphNumberingReference({ numId: 4 })),
    );
  });
});
