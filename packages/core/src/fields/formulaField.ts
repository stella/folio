import { computePageNumber, parseFieldInstruction } from "../docx/fieldParser";
import type { FieldSwitch } from "../docx/fieldParser";
import type { FieldFormulaPart } from "../layout-engine/types";
import type { Run } from "../types/document";
import { maxOf, minOf } from "../utils/extremes";
import type { FieldContext } from "./fieldContext";

/**
 * `=` formula fields (ECMA-376 Part 1, 17.16.1 and 17.16.3) whose operands
 * are the page fields PAGE, NUMPAGES and SECTIONPAGES, nested through
 * `w:fldChar`: `{ = { NUMPAGES } - 1 }`. Such a formula has a different value
 * on every page and in every layout, so its cached result is stale as soon as
 * the page count moves.
 *
 * The evaluated subset: constants with an optional `.` decimal point, unary
 * minus, `^` (a negative exponent included), `*`, `/`, `+`, `-`, the
 * comparisons `=`, `<>`, `<`, `<=`, `>`, `>=`, parentheses, and the functions
 * of 17.16.3.2 whose value depends on their numeric arguments alone (ABS,
 * AND, AVERAGE, COUNT, IF, MAX, MIN, NOT, OR, PRODUCT, SIGN, SUM), with `,`
 * between arguments. A result shows as a whole number, or through a `\#`
 * picture of digit placeholders with an optional `.` and fixed decimals,
 * rounded half away from zero.
 *
 * Anything else keeps the field's cached result: bookmark names, table cell
 * references, `%`, a chained `^`, the other functions, a division by zero, a
 * fraction with no picture to place its decimals, a value beyond
 * {@link MAX_MAGNITUDE}, and any formula without a page-field operand.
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
/** Most digits a constant may hold, decimals included. */
const MAX_CONSTANT_DIGITS = 15;
/** Significant digits a result keeps, dropping binary rounding noise. */
const RESULT_PRECISION = 15;

type Comparison = "=" | "<>" | "<" | "<=" | ">" | ">=";
type Operator = "+" | "-" | "*" | "/" | "^" | "(" | ")" | "," | Comparison;

/** The functions of 17.16.3.2 evaluated here, by upper-case name. */
const FUNCTIONS = [
  "ABS",
  "AND",
  "AVERAGE",
  "COUNT",
  "IF",
  "MAX",
  "MIN",
  "NOT",
  "OR",
  "PRODUCT",
  "SIGN",
  "SUM",
] as const;
type FormulaFunction = (typeof FUNCTIONS)[number];
const FUNCTION_NAMES: ReadonlySet<string> = new Set(FUNCTIONS);
const isFormulaFunction = (name: string): name is FormulaFunction =>
  FUNCTION_NAMES.has(name);

type Token =
  | { type: "number"; value: number }
  | { type: "operand"; instruction: string }
  | { type: "operator"; value: Operator }
  | { type: "function"; name: FormulaFunction };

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

const isLetter = (char: string | undefined): boolean =>
  char !== undefined &&
  ((char >= "A" && char <= "Z") || (char >= "a" && char <= "z"));

/** Read a constant at `start`: digits with at most one `.` (17.16.3.1). */
function readConstant(
  source: string,
  start: number,
): { value: number; end: number } | undefined {
  let end = start;
  let digits = 0;
  let point = false;
  for (;;) {
    const char = source[end];
    if (isDigit(char)) {
      digits += 1;
    } else if (char === "." && !point) {
      point = true;
    } else {
      break;
    }
    end += 1;
    if (digits > MAX_CONSTANT_DIGITS) {
      return undefined;
    }
  }
  if (digits === 0 || source[end] === ".") {
    return undefined;
  }
  return { value: Number(source.slice(start, end)), end };
}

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
      if (isDigit(char) || char === ".") {
        const constant = readConstant(source, index);
        if (constant === undefined) {
          return undefined;
        }
        tokens.push({ type: "number", value: constant.value });
        index = constant.end;
      } else if (isLetter(char)) {
        // A name is a function only when its argument list follows; a bare
        // name is a bookmark, outside the subset.
        let end = index;
        while (isLetter(source[end]) && end - index <= 8) {
          end += 1;
        }
        const name = source.slice(index, end).toUpperCase();
        let open = end;
        while (open < source.length && isSpace(source[open]!)) {
          open += 1;
        }
        if (!isFormulaFunction(name) || source[open] !== "(") {
          return undefined;
        }
        tokens.push({ type: "function", name });
        index = end;
      } else {
        const next = source[index + 1];
        let operator: Operator;
        if (char === "<" && (next === "=" || next === ">")) {
          operator = next === "=" ? "<=" : "<>";
        } else if (char === ">" && next === "=") {
          operator = ">=";
        } else if ("+-*/^(),=<>".includes(char)) {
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
  Number.isFinite(value) && Math.abs(value) <= MAX_MAGNITUDE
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

const truth = (value: number): number => (value === 0 ? 0 : 1);

/** A function's value over its arguments, or `undefined` for a wrong count. */
function applyFunction(
  name: FormulaFunction,
  args: readonly number[],
): number | undefined {
  const [first, second, third] = args;
  const arity = (count: number): boolean => args.length === count;
  switch (name) {
    case "ABS":
      return arity(1) && first !== undefined ? Math.abs(first) : undefined;
    case "SIGN":
      return arity(1) && first !== undefined ? Math.sign(first) : undefined;
    case "NOT":
      return arity(1) && first !== undefined ? 1 - truth(first) : undefined;
    case "AND":
      return arity(2) && first !== undefined && second !== undefined
        ? truth(first) * truth(second)
        : undefined;
    case "OR":
      return arity(2) && first !== undefined && second !== undefined
        ? truth(truth(first) + truth(second))
        : undefined;
    case "IF":
      if (
        !arity(3) ||
        first === undefined ||
        second === undefined ||
        third === undefined
      ) {
        return undefined;
      }
      return first === 0 ? third : second;
    case "COUNT":
      return args.length;
    case "SUM":
      return args.reduce((total, value) => total + value, 0);
    case "PRODUCT":
      return args.reduce((total, value) => total * value, 1);
    case "AVERAGE":
      return args.reduce((total, value) => total + value, 0) / args.length;
    case "MAX":
      return maxOf(args);
    case "MIN":
      return minOf(args);
    default: {
      const exhaustive: never = name;
      return exhaustive;
    }
  }
}

/**
 * Evaluate the tokens by the precedence of 17.16.3.3: unary minus, `^`,
 * `*`/`/`, `+`/`-`, then the comparisons, each binary level left to right. A
 * chained `^` is refused rather than guessing its grouping.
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
    if (token.type === "function") {
      return call(token.name);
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

  /** A function's parenthesised, comma-separated arguments and its value. */
  const call = (name: FormulaFunction): number | undefined => {
    if (!operatorAt("(")) {
      return undefined;
    }
    position += 1;
    depth += 1;
    if (depth > MAX_DEPTH) {
      return undefined;
    }
    const args: number[] = [];
    for (;;) {
      const argument = comparison();
      if (argument === undefined) {
        return undefined;
      }
      args.push(argument);
      if (operatorAt(",")) {
        position += 1;
        continue;
      }
      if (!operatorAt(")")) {
        return undefined;
      }
      position += 1;
      break;
    }
    depth -= 1;
    const value = applyFunction(name, args);
    return value === undefined ? undefined : withinRange(value);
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
    if (
      exponent === undefined ||
      operatorAt("^") ||
      (base === 0 && exponent < 0) ||
      (base < 0 && !Number.isInteger(exponent))
    ) {
      return undefined;
    }
    return withinRange(base ** exponent);
  };

  const product = (): number | undefined => {
    let value = power();
    while (value !== undefined && (operatorAt("*") || operatorAt("/"))) {
      const divide = operatorAt("/");
      position += 1;
      const right = power();
      value =
        right === undefined || (divide && right === 0)
          ? undefined
          : withinRange(divide ? value / right : value * right);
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
      // Compared as the results show, without binary rounding noise.
      value = Number(
        compare(
          Number(value.toPrecision(RESULT_PRECISION)),
          token.value,
          Number(right.toPrecision(RESULT_PRECISION)),
        ),
      );
    }
  };

  const value = comparison();
  return position === tokens.length ? value : undefined;
}

/**
 * Read the switches after the expression: any number of `\*` format
 * switches with at most one that is not MERGEFORMAT/CHARFORMAT, or one `\#`
 * picture of digit placeholders with an optional `.` and fixed decimals.
 * Anything else returns `undefined`.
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
    (picture.length > MAX_PICTURE_CHARS || !NUMBER_PICTURE.test(picture))
  ) {
    return undefined;
  }
  return [...formats, ...pictures];
}

/**
 * A `\#` picture (17.16.4.2) of `0`/`#` digit placeholders, then optionally
 * a `.` decimal point and `0` placeholders for the decimals it shows.
 */
const NUMBER_PICTURE = /^([0#]+)(?:\.(0+))?$/u;

/** `value` rounded half away from zero to `decimals` places, as a scaled integer. */
function scaledHalfAwayFromZero(value: number, decimals: number): number {
  const scaled = Number(
    (Math.abs(value) * 10 ** decimals).toPrecision(RESULT_PRECISION),
  );
  return Math.round(scaled);
}

/** A value through a `\#` number picture, or `undefined` past safe integers. */
function formatPicture(value: number, picture: string): string | undefined {
  const match = NUMBER_PICTURE.exec(picture);
  const integerPicture = match?.[1];
  if (integerPicture === undefined) {
    return undefined;
  }
  const decimals = match?.[2]?.length ?? 0;
  const scaled = scaledHalfAwayFromZero(value, decimals);
  if (!Number.isSafeInteger(scaled)) {
    return undefined;
  }
  const unit = 10 ** decimals;
  const whole = Math.trunc(scaled / unit);
  const integer = computePageNumber(whole, {
    type: "UNKNOWN",
    raw: "",
    switches: [{ switch: "#", value: integerPicture }],
  });
  const fraction =
    decimals === 0
      ? ""
      : `.${String(scaled - whole * unit).padStart(decimals, "0")}`;
  return `${value < 0 && scaled > 0 ? "-" : ""}${integer}${fraction}`;
}

const RESULT_FORMATS: ReadonlySet<string> = new Set([
  "ARABIC",
  "ROMAN",
  "ALPHABETIC",
]);

function formatResult(
  raw: number,
  switches: readonly FieldSwitch[],
): string | undefined {
  const value = Number(raw.toPrecision(RESULT_PRECISION));
  const only = switches[0];
  if (only?.switch === "#") {
    return only.value === undefined
      ? undefined
      : formatPicture(value, only.value);
  }
  // Without a picture, nothing says how many decimals a fraction shows.
  if (!Number.isInteger(value)) {
    return undefined;
  }
  if (only === undefined) {
    return String(value);
  }
  const format = only.value?.toUpperCase();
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
