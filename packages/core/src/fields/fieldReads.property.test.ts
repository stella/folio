import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { evaluateFormulaExpression } from "./expressionEvaluator";
import { bookmarksInFormula } from "./fieldReads";

const PROPERTY_RUNS = 500;
const NAMES = ["Total", "_x1", "e5", "sum", "IF", "A1", "Rate_2"] as const;

/** The names `evaluate` looks up while it reads a formula. */
const lookedUpIn = (formula: string): Set<string> => {
  const looked = new Set<string>();
  const bookmarkText = new Map<string, string>(
    NAMES.map((name) => [name, "2"]),
  );
  const get = bookmarkText.get.bind(bookmarkText);
  bookmarkText.get = (name) => {
    looked.add(name);
    return get(name);
  };
  evaluateFormulaExpression(formula, { bookmarkText });
  return looked;
};

const operand = fc.oneof(
  fc.constantFrom(...NAMES),
  fc.constantFrom("1", "2.5", ".5", "1e5", "3Total"),
);
const { formula } = fc.letrec<{ formula: string }>((tie) => ({
  formula: fc.oneof(
    { maxDepth: 4 },
    operand,
    fc
      .tuple(
        tie("formula"),
        fc.constantFrom("+", " - ", "*", "/", "^", "<=", "<>", "="),
        tie("formula"),
      )
      .map((parts) => parts.join("")),
    tie("formula").map((inner) => `(${inner})`),
    fc
      .tuple(
        fc.constantFrom("SUM", "MAX", "IF", "ROUND", "DEFINED", "ABS"),
        fc.array(tie("formula"), { minLength: 1, maxLength: 3 }),
      )
      .map(([name, args]) => `${name}(${args.join(", ")})`),
  ),
}));
const source = fc.oneof(
  { weight: 4, arbitrary: formula },
  {
    weight: 1,
    arbitrary: fc.string({
      unit: fc.constantFrom(...'aZ_19.+(,)<>=\\" #'),
      maxLength: 24,
    }),
  },
);

test("a formula names each bookmark its value reads", () => {
  for (const name of NAMES) {
    if (name === "A1") continue;
    expect([...lookedUpIn(`1 + ${name}`)], name).toEqual([name]);
  }
  expect(bookmarksInFormula('Total * 2 \\# "Rate_2"')).toEqual(["Total"]);
});

test(
  "evaluating a formula looks up no bookmark its names leave out",
  async () => {
    await assertProperty(
      fc.property(
        source,
        fc.constantFrom("", ' \\# "0.00"', " \\* UPPER"),
        async (body, switches) => {
          const text = body + switches;
          const names = new Set(bookmarksInFormula(text));
          expect(
            [...lookedUpIn(text)].filter((name) => !names.has(name)),
          ).toEqual([]);
        },
      ),
      {
        id: "evaluating a formula looks up no bookmark its names leave out",
        numRuns: PROPERTY_RUNS,
      },
    );
  },
  propertyTestTimeout(5000),
);
