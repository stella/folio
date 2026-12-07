import { computePageNumber, parseFieldInstruction } from "../docx/fieldParser";
import type { FieldSwitch } from "../docx/fieldParser";
import type { FieldFormulaPart } from "../layout-engine/types";
import type { Run } from "../types/document";
import type { FieldContext } from "./fieldContext";

/**
 * `=` formula fields (ECMA-376 Part 1, 17.16.1 and 17.16.3) whose operands
 * are the page fields PAGE, NUMPAGES and SECTIONPAGES, nested through
 * `w:fldChar`: `{ = { NUMPAGES } - 1 }`. Such a formula has a different value
 * on every page and in every layout, so its cached result is stale as soon as
 * the page count moves.
 *
 * The evaluated subset is whole-number arithmetic: integer constants, unary
 * minus, `^`, `*`, `+`, `-`, the comparisons `=`, `<>`, `<`, `<=`, `>`, `>=`
 * and parentheses. Anything else the grammar allows (functions, bookmark
 * names, table cell references, `/`, `%`, decimal constants) and any formula
 * without a page-field operand keeps the field's cached result, as does a
 * value that is not a whole number within {@link MAX_MAGNITUDE}.
 *
 * Field codes come from the file, so every loop and recursion here is bounded
 * by {@link MAX_TOKENS} and {@link MAX_DEPTH}.
 */

/** The page facts a formula reads; every paint path can supply them. */
export type FormulaContext = Pick<
  FieldContext,
  "pageNumber" | "pageNumberFormat" | "totalPages" | "sectionPages"
>;

const MAX_TOKENS = 64;
const MAX_DEPTH = 8;
const MAX_OPERANDS = 8;
const MAX_MAGNITUDE = 1e15;
const MAX_PICTURE_CHARS = 32;

type Comparison = "=" | "<>" | "<" | "<=" | ">" | ">=";
type Operator = "+" | "-" | "*" | "^" | "(" | ")" | Comparison;

type Token =
  | { type: "number"; value: number }
  | { type: "operand"; instruction: string }
  | { type: "operator"; value: Operator };

/**
 * Split an `=` field's code runs into its own text and the fields nested in
 * it, or `undefined` when the code holds anything this subset cannot read: a
 * field nested two levels deep, or content other than instruction text.
 * Only the nested fields' code matters; their cached results are ignored.
 */
export function fieldFormulaFromCode(
  runs: readonly Run[],
): readonly FieldFormulaPart[] | undefined {
  const parts: FieldFormulaPart[] = [];
  let depth = 0;
  let nestedInCode = false;
  let nestedInstruction = "";
  const closeNestedCode = (): void => {
    parts.push({ kind: "field", instruction: nestedInstruction });
    nestedInCode = false;
  };
  for (const run of runs) {
    for (const content of run.content) {
      if (content.type === "fieldChar") {
        if (content.charType === "begin") {
          depth += 1;
          if (depth > 1) {
            return undefined;
          }
          nestedInCode = true;
          nestedInstruction = "";
        } else if (depth === 0) {
          return undefined;
        } else {
          if (nestedInCode) {
            closeNestedCode();
          }
          if (content.charType === "end") {
            depth -= 1;
          }
        }
        continue;
      }
      if (depth === 1) {
        if (nestedInCode && content.type === "instrText") {
          nestedInstruction += content.text;
        }
        continue;
      }
      if (content.type !== "instrText") {
        return undefined;
      }
      const last = parts.at(-1);
      if (last?.kind === "text") {
        last.text += content.text;
      } else {
        parts.push({ kind: "text", text: content.text });
      }
    }
  }
  return depth === 0 ? parts : undefined;
}

const isSpace = (char: string): boolean =>
  char === " " ||
  char === "\t" ||
  char === "\n" ||
  char === "\r" ||
  char === " ";

const isDigit = (char: string | undefined): boolean =>
  char !== undefined && char >= "0" && char <= "9";

type Tokenized = { tokens: Token[]; switches: string };

function tokenize(parts: readonly FieldFormulaPart[]): Tokenized | undefined {
  const tokens: Token[] = [];
  let seenEquals = false;
  let switches: string | undefined;
  for (const part of parts) {
    if (part.kind === "field") {
      if (!seenEquals || switches !== undefined) {
        return undefined;
      }
      tokens.push({ type: "operand", instruction: part.instruction });
      if (tokens.length > MAX_TOKENS) {
        return undefined;
      }
      continue;
    }
    if (switches !== undefined) {
      switches += part.text;
      continue;
    }
    const source = part.text;
    let index = 0;
    while (index < source.length) {
      const char = source[index]!;
      if (isSpace(char)) {
        index += 1;
        continue;
      }
      if (!seenEquals) {
        if (char !== "=") {
          return undefined;
        }
        seenEquals = true;
        index += 1;
        continue;
      }
      if (char === "\\") {
        switches = source.slice(index);
        break;
      }
      if (isDigit(char)) {
        let end = index;
        while (isDigit(source[end])) {
          end += 1;
          if (end - index > 15) {
            return undefined;
          }
        }
        // A decimal constant is outside the whole-number subset.
        if (source[end] === "." || source[end] === ",") {
          return undefined;
        }
        tokens.push({
          type: "number",
          value: Number(source.slice(index, end)),
        });
        index = end;
      } else {
        const next = source[index + 1];
        let operator: Operator;
        if (char === "<" && (next === "=" || next === ">")) {
          operator = next === "=" ? "<=" : "<>";
        } else if (char === ">" && next === "=") {
          operator = ">=";
        } else if ("+-*^()=<>".includes(char)) {
          operator = char as Operator;
        } else {
          return undefined;
        }
        tokens.push({ type: "operator", value: operator });
        index += operator.length;
      }
      if (tokens.length > MAX_TOKENS) {
        return undefined;
      }
    }
  }
  return seenEquals ? { tokens, switches: switches ?? "" } : undefined;
}

const NUMERIC_FORMATS: ReadonlySet<string> = new Set([
  "ARABIC",
  "MERGEFORMAT",
  "CHARFORMAT",
]);

/** The value a nested page field contributes, or `undefined` when it is not
 *  a plain number on this page (another field type, an argument, a
 *  non-numeric format, or a non-decimal section page format). */
function operandValue(
  instruction: string,
  ctx: FormulaContext,
): number | undefined {
  const parsed = parseFieldInstruction(instruction);
  if (parsed.argument !== undefined) {
    return undefined;
  }
  let arabic = false;
  for (const fieldSwitch of parsed.switches) {
    const format = fieldSwitch.value?.toUpperCase();
    if (
      fieldSwitch.switch !== "*" ||
      format === undefined ||
      !NUMERIC_FORMATS.has(format)
    ) {
      return undefined;
    }
    arabic ||= format === "ARABIC";
  }
  switch (parsed.type) {
    case "PAGE":
      return arabic ||
        ctx.pageNumberFormat === undefined ||
        ctx.pageNumberFormat === "decimal"
        ? ctx.pageNumber
        : undefined;
    case "NUMPAGES":
      return ctx.totalPages;
    case "SECTIONPAGES":
      return ctx.sectionPages;
    default:
      return undefined;
  }
}

const withinRange = (value: number): number | undefined =>
  Number.isSafeInteger(value) && Math.abs(value) <= MAX_MAGNITUDE
    ? value
    : undefined;

const COMPARISONS: ReadonlySet<Operator> = new Set<Operator>([
  "=",
  "<>",
  "<",
  "<=",
  ">",
  ">=",
]);

function compare(left: number, operator: Operator, right: number): boolean {
  switch (operator) {
    case "=":
      return left === right;
    case "<>":
      return left !== right;
    case "<":
      return left < right;
    case "<=":
      return left <= right;
    case ">":
      return left > right;
    default:
      return left >= right;
  }
}

/**
 * Evaluate the tokens by the precedence of 17.16.3.3: unary minus, `^`, `*`,
 * `+`/`-`, then the comparisons, each binary level left to right. A chained
 * `^` is refused rather than guessing its grouping.
 */
function evaluateTokens(
  tokens: readonly Token[],
  ctx: FormulaContext,
): number | undefined {
  let position = 0;
  let depth = 0;
  const operatorAt = (value: Operator): boolean => {
    const token = tokens[position];
    return token?.type === "operator" && token.value === value;
  };

  const primary = (): number | undefined => {
    const token = tokens[position];
    position += 1;
    if (token === undefined) {
      return undefined;
    }
    if (token.type === "number") {
      return token.value;
    }
    if (token.type === "operand") {
      return operandValue(token.instruction, ctx);
    }
    if (token.value !== "(") {
      return undefined;
    }
    depth += 1;
    if (depth > MAX_DEPTH) {
      return undefined;
    }
    const inner = comparison();
    depth -= 1;
    if (inner === undefined || !operatorAt(")")) {
      return undefined;
    }
    position += 1;
    return inner;
  };

  const unary = (): number | undefined => {
    if (!operatorAt("-")) {
      return primary();
    }
    position += 1;
    depth += 1;
    if (depth > MAX_DEPTH) {
      return undefined;
    }
    const operand = unary();
    depth -= 1;
    return operand === undefined ? undefined : withinRange(-operand);
  };

  const power = (): number | undefined => {
    const base = unary();
    if (base === undefined || !operatorAt("^")) {
      return base;
    }
    position += 1;
    const exponent = unary();
    if (exponent === undefined || exponent < 0 || operatorAt("^")) {
      return undefined;
    }
    return withinRange(base ** exponent);
  };

  const product = (): number | undefined => {
    let value = power();
    while (value !== undefined && operatorAt("*")) {
      position += 1;
      const right = power();
      value = right === undefined ? undefined : withinRange(value * right);
    }
    return value;
  };

  const sum = (): number | undefined => {
    let value = product();
    while (value !== undefined && (operatorAt("+") || operatorAt("-"))) {
      const subtract = operatorAt("-");
      position += 1;
      const right = product();
      value =
        right === undefined
          ? undefined
          : withinRange(subtract ? value - right : value + right);
    }
    return value;
  };

  const comparison = (): number | undefined => {
    let value = sum();
    for (;;) {
      const token = tokens[position];
      if (
        value === undefined ||
        token?.type !== "operator" ||
        !COMPARISONS.has(token.value)
      ) {
        return value;
      }
      position += 1;
      const right = sum();
      if (right === undefined) {
        return undefined;
      }
      value = Number(compare(value, token.value, right));
    }
  };

  const value = comparison();
  return position === tokens.length ? value : undefined;
}

/**
 * Read the switches after the expression: any number of `\*` format
 * switches with at most one that is not MERGEFORMAT/CHARFORMAT, or one `\#`
 * picture of digit placeholders only. Anything else returns `undefined`.
 */
function readResultSwitches(text: string): FieldSwitch[] | undefined {
  const switches: FieldSwitch[] = [];
  let index = 0;
  for (;;) {
    while (index < text.length && isSpace(text[index]!)) {
      index += 1;
    }
    if (index >= text.length) {
      break;
    }
    const name = text[index + 1];
    if (text[index] !== "\\" || (name !== "*" && name !== "#")) {
      return undefined;
    }
    index += 2;
    while (index < text.length && isSpace(text[index]!)) {
      index += 1;
    }
    let value: string;
    if (text[index] === '"') {
      const close = text.indexOf('"', index + 1);
      if (close < 0) {
        return undefined;
      }
      value = text.slice(index + 1, close);
      index = close + 1;
    } else {
      const start = index;
      while (index < text.length && !isSpace(text[index]!)) {
        index += 1;
      }
      value = text.slice(start, index);
    }
    if (value.length === 0) {
      return undefined;
    }
    switches.push({ switch: name, value });
  }
  const formats = switches.filter(
    (entry) =>
      entry.switch === "*" &&
      entry.value?.toUpperCase() !== "MERGEFORMAT" &&
      entry.value?.toUpperCase() !== "CHARFORMAT",
  );
  const pictures = switches.filter((entry) => entry.switch === "#");
  if (formats.length + pictures.length > 1) {
    return undefined;
  }
  const picture = pictures[0]?.value;
  if (
    picture !== undefined &&
    (picture.length > MAX_PICTURE_CHARS || !/^[0#]+$/u.test(picture))
  ) {
    return undefined;
  }
  return [...formats, ...pictures];
}

const RESULT_FORMATS: ReadonlySet<string> = new Set([
  "ARABIC",
  "ROMAN",
  "ALPHABETIC",
]);

function formatResult(
  value: number,
  switches: readonly FieldSwitch[],
): string | undefined {
  const only = switches[0];
  if (only === undefined) {
    return String(value);
  }
  const format = only.switch === "*" ? only.value?.toUpperCase() : undefined;
  if (format !== undefined && !RESULT_FORMATS.has(format)) {
    return undefined;
  }
  const minimum = format === "ROMAN" || format === "ALPHABETIC" ? 1 : 0;
  if (value < minimum) {
    return undefined;
  }
  return computePageNumber(value, {
    type: "UNKNOWN",
    raw: "",
    switches: [only],
  });
}

/**
 * The display text of an `=` formula field on the page `ctx` describes, or
 * `undefined` when the formula falls outside the evaluated subset (the caller
 * then keeps the cached result).
 */
export function evaluateFieldFormula(
  parts: readonly FieldFormulaPart[],
  ctx: FormulaContext,
): string | undefined {
  const tokenized = tokenize(parts);
  if (tokenized === undefined) {
    return undefined;
  }
  const operands = tokenized.tokens.filter(
    (token) => token.type === "operand",
  ).length;
  if (operands === 0 || operands > MAX_OPERANDS) {
    return undefined;
  }
  const switches = readResultSwitches(tokenized.switches);
  if (switches === undefined) {
    return undefined;
  }
  const value = evaluateTokens(tokenized.tokens, ctx);
  return value === undefined ? undefined : formatResult(value, switches);
}
