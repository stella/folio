import { describe, expect, test } from "bun:test";

import {
  evaluateCompareField,
  evaluateFormulaExpression,
  evaluateIfField,
  type ExpressionEvalContext,
  parseNumericText,
} from "./expressionEvaluator";
import {
  formatRelativePosition,
  primaryLanguageSubtag,
} from "./relativePositionLabels";
import { applyTextFormatSwitch } from "./textFormatSwitch";

const emptyCtx: ExpressionEvalContext = {
  bookmarkText: new Map(),
};

describe("parseNumericText", () => {
  test("parses plain, grouped, currency, accounting, and percent numbers", () => {
    expect(parseNumericText("42")).toBe(42);
    expect(parseNumericText("1,234.50")).toBe(1234.5);
    expect(parseNumericText("$1,250.25")).toBe(1250.25);
    expect(parseNumericText("€99.95")).toBe(99.95);
    expect(parseNumericText("(50.00)")).toBe(-50);
    expect(parseNumericText("-$12.50")).toBe(-12.5);
    expect(parseNumericText("25%")).toBe(0.25);
    expect(parseNumericText("Header")).toBeUndefined();
    expect(parseNumericText("")).toBeUndefined();
  });
});

test("FIRSTCAP changes only the leading code point", () => {
  expect(applyTextFormatSwitch("𐐨abc", "FIRSTCAP")).toBe("𐐀abc");
  expect(applyTextFormatSwitch("", "FIRSTCAP")).toBe("");
});

describe("evaluateFormulaExpression", () => {
  test("formats grouped values and leaves unsupported precision alone", () => {
    expect(
      evaluateFormulaExpression('1234567.5 \\# "#,##0.00"', emptyCtx),
    ).toBe("1,234,567.50");
    const picture = "0." + "0".repeat(101);
    expect(
      evaluateFormulaExpression('1 \\# "' + picture + '"', emptyCtx),
    ).toBeUndefined();
  });
  test("evaluates directional table aggregates and stops at header text", () => {
    const table = {
      grid: [
        ["Item", "Amount"],
        ["Apples", "$10.50"],
        ["Oranges", "$20.25"],
        ["Total", ""],
      ],
      row: 3,
      col: 1,
    };
    const ctx: ExpressionEvalContext = { bookmarkText: new Map(), table };
    expect(evaluateFormulaExpression("SUM(ABOVE)", ctx)).toBe("30.75");
    expect(evaluateFormulaExpression('SUM(ABOVE) \\# "$#,##0.00"', ctx)).toBe(
      "$30.75",
    );
    expect(evaluateFormulaExpression("AVERAGE(ABOVE)", ctx)).toBe("15.375");
    expect(evaluateFormulaExpression("COUNT(ABOVE)", ctx)).toBe("2");
    expect(evaluateFormulaExpression("MAX(ABOVE)", ctx)).toBe("20.25");
    expect(evaluateFormulaExpression("MIN(ABOVE)", ctx)).toBe("10.5");
  });

  test("evaluates LEFT, RIGHT, BELOW, and A1 cell ranges", () => {
    const table = {
      grid: [
        ["2", "3", "4", ""],
        ["5", "6", "7", ""],
      ],
      row: 0,
      col: 3,
    };
    const ctx: ExpressionEvalContext = { bookmarkText: new Map(), table };
    expect(evaluateFormulaExpression("SUM(LEFT)", ctx)).toBe("9");
    expect(evaluateFormulaExpression("PRODUCT(LEFT)", ctx)).toBe("24");
    expect(evaluateFormulaExpression("SUM(A1:C2)", ctx)).toBe("27");
    expect(evaluateFormulaExpression("A1 + B2 * 2", ctx)).toBe("14");
  });

  test("evaluates numeric bookmarks and preserves clean decimals", () => {
    const ctx: ExpressionEvalContext = {
      bookmarkText: new Map([
        ["Subtotal", "$100.00"],
        ["Rate", "0.1"],
      ]),
    };
    expect(evaluateFormulaExpression("Subtotal * (1 + Rate)", ctx)).toBe("110");
    expect(evaluateFormulaExpression("0.1 + 0.2", ctx)).toBe("0.3");
    expect(evaluateFormulaExpression("ROUND(3.14159, 2)", ctx)).toBe("3.14");
    expect(evaluateFormulaExpression("DEFINED(Subtotal)", ctx)).toBe("1");
    expect(evaluateFormulaExpression("DEFINED(Missing)", ctx)).toBe("0");
  });

  test("formats negative and zero picture sections", () => {
    expect(
      evaluateFormulaExpression(
        '10 - 25 \\# "#,##0.00;(#,##0.00);0.00"',
        emptyCtx,
      ),
    ).toBe("(15.00)");
    expect(
      evaluateFormulaExpression(
        '5 - 5 \\# "#,##0.00;(#,##0.00);0.00"',
        emptyCtx,
      ),
    ).toBe("0.00");
  });
});

describe("COMPARE and IF fields", () => {
  test("matches Unicode code points and keeps costly wildcard results unresolved", () => {
    expect(evaluateCompareField('"A😃B" = "A?B"')).toBe("1");
    const expression = `"${"a".repeat(1024)}" <> "*${"a".repeat(256)}b"`;
    expect(evaluateCompareField(expression)).toBeUndefined();
    expect(evaluateIfField(`${expression} "yes" "no"`)).toBeUndefined();
  });
  test("evaluates numeric and string COMPARE expressions", () => {
    expect(evaluateCompareField("10 > 5")).toBe("1");
    expect(evaluateCompareField("10 <= 5")).toBe("0");
    expect(evaluateCompareField('"Alpha" = "Al*"')).toBe("1");
    expect(evaluateCompareField('"Beta" <> "Alpha"')).toBe("1");
  });

  test("evaluates IF expressions and casing switches", () => {
    expect(evaluateIfField('100 >= 50 "Pass" "Fail"')).toBe("Pass");
    expect(evaluateIfField('10 >= 50 "Pass" "Fail"')).toBe("Fail");
    expect(
      evaluateIfField('"draft" = "draft" "pending review" \\* UPPER'),
    ).toBe("PENDING REVIEW");
    expect(evaluateIfField('"a" = "b" "OnlyTrue"')).toBe("");
  });
});

describe("relativePositionLabels", () => {
  test("localizes above, below, and onPage by field language tag", () => {
    expect(primaryLanguageSubtag("de-DE")).toBe("de");
    expect(primaryLanguageSubtag("pt_BR")).toBe("pt");
    expect(primaryLanguageSubtag(undefined)).toBe("en");

    expect(
      formatRelativePosition({ language: "en-US", relation: "above" }),
    ).toBe("above");
    expect(
      formatRelativePosition({
        language: "de-DE",
        relation: "onPage",
        formattedPage: "3",
      }),
    ).toBe("auf Seite 3");
    expect(
      formatRelativePosition({
        language: "fr-FR",
        relation: "below",
      }),
    ).toBe("ci-dessous");
    expect(
      formatRelativePosition({
        language: "ja-JP",
        relation: "onPage",
        formattedPage: "4",
      }),
    ).toBe("4 ページ");
    expect(
      formatRelativePosition({
        language: "cs-CZ",
        relation: "onPage",
        formattedPage: "7",
      }),
    ).toBe("na straně 7");
  });
});
