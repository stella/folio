import { describe, expect, test } from "bun:test";

import { parseFieldInstruction } from "../docx/fieldParser";
import { parseParagraph } from "../docx/paragraphParser";
import { parseXmlDocument } from "../docx/xmlParser";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import type { FieldRun } from "../layout-engine/types";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document } from "../types/document";
import { evaluateField } from "./evaluateField";
import { DEFAULT_FIELD_CLOCK } from "./fieldClock";
import type { FieldContext } from "./fieldContext";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const fldChar = (type: "begin" | "separate" | "end"): string =>
  `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const instr = (text: string): string =>
  `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const text = (value: string): string =>
  `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const field = (code: string, result: string): string =>
  fldChar("begin") + code + fldChar("separate") + result + fldChar("end");

const fieldRunsOf = (inner: string): FieldRun[] => {
  const root = parseXmlDocument(`<w:p xmlns:w="${W}">${inner}</w:p>`);
  if (!root) {
    throw new Error("fixture did not parse");
  }
  const paragraph = parseParagraph(root, null, null, null, null, null);
  const doc: Document = { package: { document: { content: [paragraph] } } };
  const block = toFlowBlocks(toProseDoc(doc)).at(0);
  if (block?.kind !== "paragraph") {
    throw new Error("expected a paragraph block");
  }
  return block.runs.filter((run): run is FieldRun => run.kind === "field");
};

const context = (overrides: Partial<FieldContext> = {}): FieldContext => ({
  pageNumber: 2,
  totalPages: 6,
  sectionPages: 4,
  bookmarkPages: new Map(),
  bookmarkText: new Map(),
  seqValues: new Map(),
  clock: DEFAULT_FIELD_CLOCK,
  ...overrides,
});

const paint = (run: FieldRun, ctx: FieldContext): string =>
  evaluateField(parseFieldInstruction(run.instruction ?? ""), ctx, {
    fallback: run.fallback ?? "",
    ...(run.fldLock ? { locked: true } : {}),
    ...(run.formula ? { formula: run.formula } : {}),
  });

const PAGE = field(instr(" PAGE "), text("1"));
const NUMPAGES = field(instr(" NUMPAGES "), text("9"));
const SECTIONPAGES = field(instr(" SECTIONPAGES "), text("9"));

/** The one field of a paragraph holding `{ <code> }` with cached result "C". */
const formulaField = (...code: string[]): FieldRun => {
  const runs = fieldRunsOf(field(code.join(""), text("C")));
  expect(runs).toHaveLength(1);
  return runs[0]!;
};

describe("= formula fields over page fields", () => {
  test("a footer 'Page { PAGE } of { = { NUMPAGES } - 1 }' shows this layout's count", () => {
    const runs = fieldRunsOf(
      text("Page ") +
        field(instr(" PAGE "), text("1")) +
        text(" of ") +
        field(
          instr(" = ") + field(instr(" NUMPAGES "), text("9")) + instr(" - 1 "),
          text("8"),
        ),
    );
    expect(runs).toHaveLength(2);
    const formula = runs[1]!;
    expect(paint(formula, context())).toBe("5");
    expect(paint(formula, context({ totalPages: 12 }))).toBe("11");
  });

  test("each page reads its own PAGE operand", () => {
    const run = formulaField(instr(" = "), PAGE, instr(" + 1 "));
    expect(paint(run, context({ pageNumber: 1 }))).toBe("2");
    expect(paint(run, context({ pageNumber: 9 }))).toBe("10");
  });

  test("SECTIONPAGES reads the section count and falls back without one", () => {
    const run = formulaField(instr("= "), SECTIONPAGES, instr("-1"));
    expect(paint(run, context({ sectionPages: 4 }))).toBe("3");
    const { sectionPages: _sectionPages, ...withoutSectionPages } = context();
    expect(paint(run, withoutSectionPages)).toBe("C");
  });

  test("operators follow their precedence, comparisons give 1 or 0", () => {
    expect(
      paint(
        formulaField(instr("= 2 * "), PAGE, instr(" + 1")),
        context({ pageNumber: 3 }),
      ),
    ).toBe("7");
    expect(
      paint(
        formulaField(
          instr("= ("),
          NUMPAGES,
          instr(" - "),
          PAGE,
          instr(") * 2"),
        ),
        context({ pageNumber: 2, totalPages: 6 }),
      ),
    ).toBe("8");
    expect(
      paint(
        formulaField(instr("= -"), PAGE, instr(" ^ 2")),
        context({ pageNumber: 3 }),
      ),
    ).toBe("9");
    const last = formulaField(instr("= "), PAGE, instr(" = "), NUMPAGES);
    expect(paint(last, context({ pageNumber: 6, totalPages: 6 }))).toBe("1");
    expect(paint(last, context({ pageNumber: 2, totalPages: 6 }))).toBe("0");
    expect(
      paint(
        formulaField(instr("= "), PAGE, instr(" - 3")),
        context({ pageNumber: 1 }),
      ),
    ).toBe("-2");
  });

  test("result switches format a whole result", () => {
    const at = (...switches: string[]): string =>
      paint(
        formulaField(
          instr("= "),
          NUMPAGES,
          instr(` - 1 ${switches.join(" ")}`),
        ),
        context({ totalPages: 6 }),
      );
    expect(at("\\* MERGEFORMAT")).toBe("5");
    expect(at("\\* roman")).toBe("v");
    expect(at("\\* ROMAN \\* MERGEFORMAT")).toBe("V");
    expect(at('\\# "00"')).toBe("05");
    // Unsupported formats, pictures and mixed switches keep the cached result.
    expect(at('\\# "0.00"')).toBe("5.00");
    expect(at("\\* CardText")).toBe("C");
    expect(at('\\# "0,00"')).toBe("C");
    expect(at("\\* roman \\# 00")).toBe("C");
    expect(at("\\h")).toBe("C");
  });

  test("a formula outside the evaluated subset keeps its cached result", () => {
    const ctx = context();
    const cached = (...code: string[]): string =>
      paint(formulaField(...code), ctx);
    // Bare names are bookmarks, not page fields.
    expect(cached(instr(" = NUMPAGES - 1 "))).toBe("C");
    // No page operand: the cached value is already right on every page.
    expect(cached(instr(" = 2 + 3 "))).toBe("C");
    expect(cached(instr("= "), NUMPAGES, instr(" % 2"))).toBe("C");
    // A fraction with no picture to say how many decimals it shows.
    expect(cached(instr("= "), NUMPAGES, instr(" - 1.5"))).toBe("C");
    expect(cached(instr("= "), PAGE, instr(" ^ -1"))).toBe("C");
    expect(cached(instr("= "), PAGE, instr(" / 0"))).toBe("C");
    expect(cached(instr("= "), PAGE, instr(" ^ 2 ^ 2"))).toBe("C");
    expect(cached(instr("= "), PAGE, instr(" , 2"))).toBe("C");
    expect(cached(instr("= 1.2.3 + "), PAGE)).toBe("C");
    // Functions outside the subset, a wrong argument count, table references.
    expect(cached(instr("= ROUND("), PAGE, instr(", 0)"))).toBe("C");
    expect(cached(instr("= MOD("), PAGE, instr(", 2)"))).toBe("C");
    expect(cached(instr("= IF("), PAGE, instr(", 1)"))).toBe("C");
    expect(cached(instr("= SUM(ABOVE) + "), PAGE)).toBe("C");
    expect(cached(instr("= MAX "), PAGE)).toBe("C");
    expect(cached(instr("= ("), PAGE, instr(" + 1"))).toBe("C");
    expect(
      cached(
        instr("= "),
        field(instr(" REF total "), text("4")),
        instr(" + 1"),
      ),
    ).toBe("C");
    expect(
      cached(
        instr("= "),
        field(instr(" PAGE \\* roman "), text("i")),
        instr("+1"),
      ),
    ).toBe("C");
    expect(
      cached(
        instr("= "),
        field(instr(" = "), text("x")) + "",
        instr("+"),
        PAGE,
      ),
    ).toBe("C");
    expect(
      cached(
        instr("= "),
        field(instr(" IF 1 = 1 ") + PAGE, text("1")),
        instr(" + 1"),
      ),
    ).toBe("C");
  });

  test("division and decimal constants show through a number picture", () => {
    const at = (pageNumber: number, ...code: string[]): string =>
      paint(formulaField(...code), context({ pageNumber, totalPages: 6 }));
    expect(at(2, instr("= "), NUMPAGES, instr(' / 4 \\# "0.00"'))).toBe("1.50");
    expect(at(2, instr("= "), NUMPAGES, instr(" / 3 \\# 0.0"))).toBe("2.0");
    // A whole result needs no picture.
    expect(at(2, instr("= "), NUMPAGES, instr(" / 2"))).toBe("3");
    expect(at(2, instr("= "), PAGE, instr(" * 1.5"))).toBe("3");
    expect(at(2, instr("= .5 * "), PAGE)).toBe("1");
    // A negative exponent is a fraction.
    expect(at(4, instr("= "), PAGE, instr(' ^ -1 \\# "0.00"'))).toBe("0.25");
    // Rounded half away from zero to the picture's places.
    expect(at(1, instr("= "), PAGE, instr(" / 8 \\# 0.00"))).toBe("0.13");
    expect(at(1, instr("= -"), PAGE, instr(" / 8 \\# 0.00"))).toBe("-0.13");
    expect(at(1, instr("= "), PAGE, instr(" * 1.005 \\# 0.00"))).toBe("1.01");
    expect(at(2, instr("= "), NUMPAGES, instr(" / 4 \\# 0"))).toBe("2");
    expect(at(2, instr("= ("), PAGE, instr(" + 1) / 2 \\# #.0"))).toBe("1.5");
    // Comparisons read the values as they show.
    expect(
      at(1, instr("= "), PAGE, instr(" + 0.1 + 0.2 = "), PAGE, instr(" + 0.3")),
    ).toBe("1");
  });

  test("functions over page operands", () => {
    const at = (...code: string[]): string =>
      paint(formulaField(...code), context({ pageNumber: 2, totalPages: 6 }));
    expect(at(instr("= MAX("), PAGE, instr(", 5)"))).toBe("5");
    expect(at(instr("= max ("), PAGE, instr(", 1)"))).toBe("2");
    expect(at(instr("= MIN("), NUMPAGES, instr(", 3, 4)"))).toBe("3");
    expect(
      at(instr("= SUM("), PAGE, instr(", "), NUMPAGES, instr(", 1)")),
    ).toBe("9");
    expect(
      at(instr("= PRODUCT("), PAGE, instr(", "), NUMPAGES, instr(")")),
    ).toBe("12");
    expect(
      at(instr("= AVERAGE("), PAGE, instr(", "), NUMPAGES, instr(")")),
    ).toBe("4");
    expect(at(instr("= COUNT("), PAGE, instr(", "), NUMPAGES, instr(")"))).toBe(
      "2",
    );
    expect(at(instr("= ABS("), PAGE, instr(" - "), NUMPAGES, instr(")"))).toBe(
      "4",
    );
    expect(at(instr("= SIGN("), PAGE, instr(" - "), NUMPAGES, instr(")"))).toBe(
      "-1",
    );
    expect(
      at(instr("= IF("), PAGE, instr(" = "), NUMPAGES, instr(", 1, 0)")),
    ).toBe("0");
    expect(
      at(instr("= AND("), PAGE, instr(" > 1, "), PAGE, instr(" &lt; 6)")),
    ).toBe("1");
    expect(
      at(instr("= OR("), PAGE, instr(" = 1, "), PAGE, instr(" = 6)")),
    ).toBe("0");
    expect(at(instr("= NOT("), PAGE, instr(" = 1)"))).toBe("1");
    expect(
      at(
        instr("= "),
        NUMPAGES,
        instr(" - MAX("),
        PAGE,
        instr(", 3) \\* roman"),
      ),
    ).toBe("iii");
  });

  test("PAGE in a section with a non-decimal page format has no numeric value", () => {
    const run = formulaField(instr("= "), PAGE, instr(" + 1"));
    expect(paint(run, context({ pageNumberFormat: "lowerRoman" }))).toBe("C");
    const arabic = formulaField(
      instr("= "),
      field(instr(" PAGE \\* Arabic "), text("i")),
      instr(" + 1"),
    );
    expect(
      paint(arabic, context({ pageNumber: 4, pageNumberFormat: "lowerRoman" })),
    ).toBe("5");
  });

  test("a locked formula keeps its cached result", () => {
    const runs = fieldRunsOf(
      '<w:r><w:fldChar w:fldCharType="begin" w:fldLock="1"/></w:r>' +
        instr(" = ") +
        NUMPAGES +
        instr(" - 1 ") +
        fldChar("separate") +
        text("C") +
        fldChar("end"),
    );
    expect(paint(runs[0]!, context())).toBe("C");
  });

  test("only = fields carry a formula", () => {
    expect(formulaField(instr(" PAGE ")).formula).toBeUndefined();
    expect(formulaField(instr(" = "), PAGE).formula).toEqual([
      { kind: "text", text: " = " },
      { kind: "field", instruction: " PAGE " },
    ]);
  });
});
