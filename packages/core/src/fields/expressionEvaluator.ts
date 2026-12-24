import { computePageNumber } from "../docx/fieldParser";
import type { FieldSwitch } from "../docx/fieldParser";
import { maxOf, minOf } from "../utils/extremes";

/**
 * Formula (`=`), `COMPARE`, and `IF` field evaluation for Update Fields
 * (ECMA-376 Part 1 §17.16.3, §17.16.5.14, §17.16.5.25).
 *
 * Pure and bounded: all inputs come from the supplied context and every loop
 * or recursion is capped against adversarial field codes.
 */

const MAX_TOKENS = 256;
const MAX_DEPTH = 16;
const MAX_RANGE_CELLS = 10_000;
const MAX_MAGNITUDE = 1e15;
const RESULT_PRECISION = 15;

export type TableCellContext = {
  /** Row-major grid of visible text in each cell (undefined for empty/missing). */
  readonly grid: readonly (readonly (string | undefined)[])[];
  readonly row: number;
  readonly col: number;
};

export type ExpressionEvalContext = {
  /** Bookmark name (original or lowercase) -> visible text for numeric refs. */
  readonly bookmarkText: ReadonlyMap<string, string>;
  /** Present when the field sits inside a table cell. */
  readonly table?: TableCellContext;
};

/**
 * Parse a numeric value from table cell or bookmark text.
 * Recognizes optional currency symbols, thousand-grouping commas, accounting
 * parentheses `(12.50)` -> `-12.5`, and trailing `%` -> `/ 100`.
 */
export function parseNumericText(raw: string | undefined): number | undefined {
  if (raw === undefined) return undefined;
  let text = raw.trim();
  if (text.length === 0) return undefined;

  let negative = false;
  if (text.startsWith("(") && text.endsWith(")")) {
    negative = true;
    text = text.slice(1, -1).trim();
  }

  let percent = false;
  if (text.endsWith("%")) {
    percent = true;
    text = text.slice(0, -1).trim();
  }

  // Strip leading/trailing common currency symbols and whitespace.
  text = text.replace(/^[£$€¥₹₩₽₺₪₫]+/u, "").trim();
  text = text.replace(/[£$€¥₹₩₽₺₪₫]+$/u, "").trim();

  if (text.startsWith("-")) {
    negative = !negative;
    text = text.slice(1).trim();
  } else if (text.startsWith("+")) {
    text = text.slice(1).trim();
  }

  // Strip leading currency symbols that appeared after a sign (e.g. "-$12.50").
  text = text.replace(/^[£$€¥₹₩₽₺₪₫]+/u, "").trim();

  if (text.length === 0) return undefined;

  // Allow standard thousand separators (1,234 or 1,234.56) or plain decimals.
  const normalized = /^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/u.test(text)
    ? text.replaceAll(",", "")
    : text;

  if (!/^(?:\d+(?:\.\d+)?|\.\d+)$/u.test(normalized)) {
    return undefined;
  }

  let value = Number(normalized);
  if (!Number.isFinite(value)) return undefined;
  if (negative) value = -value;
  if (percent) value /= 100;
  return value;
}

/** Apply ECMA-376 general text-casing switches (`\* UPPER`, `LOWER`, `FIRSTCAP`, `CAPS`). */
export function applyTextFormatSwitch(
  value: string,
  format: string | undefined,
): string {
  if (!format) return value;
  switch (format.toUpperCase()) {
    case "UPPER":
      return value.toUpperCase();
    case "LOWER":
      return value.toLowerCase();
    case "FIRSTCAP":
      return value.replace(/^./su, (first) => first.toUpperCase());
    case "CAPS":
      return value.replace(
        /(^|[\s\u00A0])(\p{L})/gu,
        (_, sep: string, ch: string) => `${sep}${ch.toUpperCase()}`,
      );
    default:
      return value;
  }
}

// ============================================================================
// FORMULA TOKENIZER & PARSER
// ============================================================================

type ComparisonOp = "=" | "<>" | "<" | "<=" | ">" | ">=";
type Operator =
  "+" | "-" | "*" | "/" | "^" | "%" | "(" | ")" | "," | ":" | ComparisonOp;

type FormulaToken =
  | { type: "number"; value: number }
  | { type: "ident"; raw: string; upper: string }
  | { type: "operator"; value: Operator };

const COMPARISONS: ReadonlySet<Operator> = new Set<Operator>([
  "=",
  "<>",
  "<",
  "<=",
  ">",
  ">=",
]);

const SINGLE_CHAR_OPERATORS: Readonly<Record<string, Operator>> = {
  "+": "+",
  "-": "-",
  "*": "*",
  "/": "/",
  "^": "^",
  "%": "%",
  "(": "(",
  ")": ")",
  ",": ",",
  ":": ":",
  "=": "=",
  "<": "<",
  ">": ">",
};

const isComparisonToken = (op: Operator): op is ComparisonOp =>
  COMPARISONS.has(op);

const AGGREGATE_FUNCTIONS: ReadonlySet<string> = new Set([
  "SUM",
  "AVERAGE",
  "COUNT",
  "MAX",
  "MIN",
  "PRODUCT",
]);

const isSpace = (ch: string | undefined): boolean =>
  ch === " " || ch === "\t" || ch === "\n" || ch === "\r" || ch === "\u00A0";

const isDigit = (ch: string | undefined): boolean =>
  ch !== undefined && ch >= "0" && ch <= "9";

const isIdentStart = (ch: string | undefined): boolean =>
  ch !== undefined &&
  ((ch >= "A" && ch <= "Z") || (ch >= "a" && ch <= "z") || ch === "_");

const isIdentPart = (ch: string | undefined): boolean =>
  isIdentStart(ch) || isDigit(ch);

function splitFormulaAndSwitches(
  source: string,
): { body: string; switches: FieldSwitch[] } | undefined {
  let bodyEnd = source.length;
  let inQuote = false;
  for (let i = 0; i < source.length; i += 1) {
    const ch = source[i];
    if (ch === '"') {
      inQuote = !inQuote;
      continue;
    }
    if (!inQuote && ch === "\\") {
      bodyEnd = i;
      break;
    }
  }
  const body = source.slice(0, bodyEnd).trim();
  const switchSource = source.slice(bodyEnd);
  const switches = parseTrailingSwitches(switchSource);
  if (switches === undefined) return undefined;
  return { body, switches };
}

function parseTrailingSwitches(text: string): FieldSwitch[] | undefined {
  const switches: FieldSwitch[] = [];
  let index = 0;
  while (index < text.length) {
    while (index < text.length && isSpace(text[index])) {
      index += 1;
    }
    if (index >= text.length) break;
    if (text[index] !== "\\") return undefined;
    const sw = text[index + 1];
    if (sw === undefined || isSpace(sw)) return undefined;
    index += 2;
    while (index < text.length && isSpace(text[index])) {
      index += 1;
    }
    let value: string | undefined;
    if (text[index] === '"') {
      const close = text.indexOf('"', index + 1);
      if (close < 0) return undefined;
      value = text.slice(index + 1, close);
      index = close + 1;
    } else if (index < text.length && text[index] !== "\\") {
      const start = index;
      while (
        index < text.length &&
        !isSpace(text[index]) &&
        text[index] !== "\\"
      ) {
        index += 1;
      }
      value = text.slice(start, index);
    }
    switches.push(value === undefined ? { switch: sw } : { switch: sw, value });
  }
  return switches;
}

function tokenizeFormula(body: string): FormulaToken[] | undefined {
  const tokens: FormulaToken[] = [];
  let index = 0;
  while (index < body.length) {
    const ch = body[index];
    if (isSpace(ch)) {
      index += 1;
      continue;
    }
    if (isDigit(ch) || ch === ".") {
      let end = index;
      let sawDot = false;
      while (end < body.length) {
        const c = body[end];
        if (isDigit(c)) {
          end += 1;
        } else if (c === "." && !sawDot) {
          sawDot = true;
          end += 1;
        } else {
          break;
        }
      }
      const numText = body.slice(index, end);
      const value = Number(numText);
      if (!Number.isFinite(value)) return undefined;
      tokens.push({ type: "number", value });
      index = end;
    } else if (isIdentStart(ch)) {
      let end = index + 1;
      while (end < body.length && isIdentPart(body[end])) {
        end += 1;
      }
      const raw = body.slice(index, end);
      tokens.push({ type: "ident", raw, upper: raw.toUpperCase() });
      index = end;
    } else if (ch !== undefined) {
      const next = body[index + 1];
      let op: Operator | undefined;
      if (ch === "<" && next === "=") op = "<=";
      else if (ch === "<" && next === ">") op = "<>";
      else if (ch === ">" && next === "=") op = ">=";
      else op = SINGLE_CHAR_OPERATORS[ch];
      if (op === undefined) return undefined;
      tokens.push({ type: "operator", value: op });
      index += op.length;
    }
    if (tokens.length > MAX_TOKENS) return undefined;
  }
  return tokens;
}

// ============================================================================
// TABLE CELL & DIRECTIONAL RESOLUTION
// ============================================================================

const CELL_REF_RE = /^([A-Z]{1,3})([1-9]\d{0,4})$/u;

function parseA1Ref(upper: string): { row: number; col: number } | undefined {
  const match = CELL_REF_RE.exec(upper);
  if (!match) return undefined;
  const colLetters = match[1];
  const rowDigits = match[2];
  if (!colLetters || !rowDigits) return undefined;
  let col = 0;
  for (const ch of colLetters) {
    col = col * 26 + (ch.charCodeAt(0) - 64);
  }
  const row = Number.parseInt(rowDigits, 10) - 1;
  return { row, col: col - 1 };
}

function resolveDirectionalValues(
  direction: "ABOVE" | "BELOW" | "LEFT" | "RIGHT",
  table: TableCellContext,
): number[] {
  const values: number[] = [];
  const step = (dr: number, dc: number): void => {
    let r = table.row + dr;
    let c = table.col + dc;
    let seenNumber = false;
    let steps = 0;
    while (
      r >= 0 &&
      r < table.grid.length &&
      c >= 0 &&
      c < (table.grid[r]?.length ?? 0) &&
      steps < MAX_RANGE_CELLS
    ) {
      steps += 1;
      const cellText = table.grid[r]?.[c];
      const num = parseNumericText(cellText);
      if (num !== undefined) {
        values.push(num);
        seenNumber = true;
      } else if (
        seenNumber ||
        (cellText !== undefined && cellText.trim().length > 0)
      ) {
        // Stop at the first non-numeric cell (e.g. header row) once scanning
        // hits text, or at a gap after numbers have been collected.
        break;
      }
      r += dr;
      c += dc;
    }
  };
  switch (direction) {
    case "ABOVE":
      step(-1, 0);
      break;
    case "BELOW":
      step(1, 0);
      break;
    case "LEFT":
      step(0, -1);
      break;
    case "RIGHT":
      step(0, 1);
      break;
  }
  return values;
}

function resolveRangeValues(
  startRef: { row: number; col: number },
  endRef: { row: number; col: number },
  table: TableCellContext,
): number[] | undefined {
  const rMin = Math.min(startRef.row, endRef.row);
  const rMax = Math.max(startRef.row, endRef.row);
  const cMin = Math.min(startRef.col, endRef.col);
  const cMax = Math.max(startRef.col, endRef.col);
  const area = (rMax - rMin + 1) * (cMax - cMin + 1);
  if (area > MAX_RANGE_CELLS) return undefined;
  const values: number[] = [];
  for (let r = rMin; r <= rMax; r += 1) {
    const row = table.grid[r];
    if (!row) continue;
    for (let c = cMin; c <= cMax; c += 1) {
      const num = parseNumericText(row[c]);
      if (num !== undefined) values.push(num);
    }
  }
  return values;
}

// ============================================================================
// FORMULA EVALUATOR
// ============================================================================

const withinRange = (value: number): number | undefined =>
  Number.isFinite(value) && Math.abs(value) <= MAX_MAGNITUDE
    ? value
    : undefined;

const truth = (value: number): number => (value === 0 ? 0 : 1);

function compareNumbers(
  left: number,
  op: ComparisonOp,
  right: number,
): boolean {
  const a = Number(left.toPrecision(RESULT_PRECISION));
  const b = Number(right.toPrecision(RESULT_PRECISION));
  switch (op) {
    case "=":
      return a === b;
    case "<>":
      return a !== b;
    case "<":
      return a < b;
    case "<=":
      return a <= b;
    case ">":
      return a > b;
    default:
      op satisfies ">=";
      return a >= b;
  }
}

function lookupBookmarkNumber(
  name: string,
  bookmarkText: ReadonlyMap<string, string>,
): number | undefined {
  const exact = bookmarkText.get(name);
  if (exact !== undefined) return parseNumericText(exact);
  const lower = name.toLowerCase();
  for (const [key, value] of bookmarkText) {
    if (key.toLowerCase() === lower) {
      return parseNumericText(value);
    }
  }
  return undefined;
}

function evaluateFormulaTokens(
  tokens: readonly FormulaToken[],
  ctx: ExpressionEvalContext,
): number | undefined {
  let pos = 0;
  let depth = 0;

  const isOp = (value: Operator): boolean => {
    const t = tokens[pos];
    return t?.type === "operator" && t.value === value;
  };

  const resolveIdentifier = (
    raw: string,
    upper: string,
  ): number | undefined => {
    if (upper === "TRUE") return 1;
    if (upper === "FALSE") return 0;
    if (ctx.table !== undefined) {
      const ref = parseA1Ref(upper);
      if (ref !== undefined) {
        const cellText = ctx.table.grid[ref.row]?.[ref.col];
        return parseNumericText(cellText) ?? 0;
      }
    }
    return lookupBookmarkNumber(raw, ctx.bookmarkText);
  };

  const applyScalarOrAggregate = (
    name: string,
    args: readonly number[],
  ): number | undefined => {
    const [a, b, c] = args;
    switch (name) {
      case "ABS":
        return args.length === 1 && a !== undefined ? Math.abs(a) : undefined;
      case "SIGN":
        return args.length === 1 && a !== undefined ? Math.sign(a) : undefined;
      case "INT":
        return args.length === 1 && a !== undefined ? Math.trunc(a) : undefined;
      case "NOT":
        return args.length === 1 && a !== undefined ? 1 - truth(a) : undefined;
      case "AND":
        return args.length === 2 && a !== undefined && b !== undefined
          ? truth(a) * truth(b)
          : undefined;
      case "OR":
        return args.length === 2 && a !== undefined && b !== undefined
          ? truth(truth(a) + truth(b))
          : undefined;
      case "MOD":
        return args.length === 2 &&
          a !== undefined &&
          b !== undefined &&
          b !== 0
          ? a % b
          : undefined;
      case "ROUND": {
        if (args.length !== 2 || a === undefined || b === undefined) {
          return undefined;
        }
        const factor = 10 ** Math.trunc(b);
        if (!Number.isFinite(factor) || factor === 0) return undefined;
        const sign = a < 0 ? -1 : 1;
        return (sign * Math.round(Math.abs(a) * factor)) / factor;
      }
      case "IF":
        if (
          args.length !== 3 ||
          a === undefined ||
          b === undefined ||
          c === undefined
        ) {
          return undefined;
        }
        return a === 0 ? c : b;
      case "TRUE":
        return args.length === 0 ? 1 : undefined;
      case "FALSE":
        return args.length === 0 ? 0 : undefined;
      case "COUNT":
        return args.length;
      case "SUM":
        return args.reduce((total, v) => total + v, 0);
      case "PRODUCT":
        return args.length === 0 ? 0 : args.reduce((total, v) => total * v, 1);
      case "AVERAGE":
        return args.length === 0
          ? undefined
          : args.reduce((total, v) => total + v, 0) / args.length;
      case "MAX":
        return args.length === 0 ? 0 : maxOf(args);
      case "MIN":
        return args.length === 0 ? 0 : minOf(args);
      default:
        return undefined;
    }
  };

  const callFunction = (name: string): number | undefined => {
    if (!isOp("(")) return undefined;
    pos += 1;
    depth += 1;
    if (depth > MAX_DEPTH) return undefined;

    if (name === "DEFINED") {
      const startPos = pos;
      let parens = 1;
      while (pos < tokens.length && parens > 0) {
        if (isOp("(")) parens += 1;
        else if (isOp(")")) parens -= 1;
        pos += 1;
      }
      if (parens !== 0) return undefined;
      const inner = tokens.slice(startPos, pos - 1);
      depth -= 1;
      return evaluateFormulaTokens(inner, ctx) === undefined ? 0 : 1;
    }

    const args: number[] = [];
    if (!isOp(")")) {
      for (;;) {
        const token = tokens[pos];
        const nextToken = tokens[pos + 1];
        if (
          AGGREGATE_FUNCTIONS.has(name) &&
          ctx.table !== undefined &&
          token?.type === "ident" &&
          (token.upper === "ABOVE" ||
            token.upper === "BELOW" ||
            token.upper === "LEFT" ||
            token.upper === "RIGHT") &&
          (nextToken === undefined ||
            (nextToken.type === "operator" &&
              (nextToken.value === "," || nextToken.value === ")")))
        ) {
          pos += 1;
          args.push(...resolveDirectionalValues(token.upper, ctx.table));
        } else if (
          AGGREGATE_FUNCTIONS.has(name) &&
          ctx.table !== undefined &&
          token?.type === "ident" &&
          nextToken?.type === "operator" &&
          nextToken.value === ":" &&
          tokens[pos + 2]?.type === "ident"
        ) {
          const endToken = tokens[pos + 2]!;
          const startRef = parseA1Ref(token.upper);
          const endRef = parseA1Ref(
            endToken.type === "ident" ? endToken.upper : "",
          );
          if (startRef === undefined || endRef === undefined) return undefined;
          const rangeVals = resolveRangeValues(startRef, endRef, ctx.table);
          if (rangeVals === undefined) return undefined;
          pos += 3;
          args.push(...rangeVals);
        } else {
          const value = comparison();
          if (value === undefined) return undefined;
          args.push(value);
        }
        if (isOp(",")) {
          pos += 1;
          continue;
        }
        if (!isOp(")")) return undefined;
        pos += 1;
        break;
      }
    } else {
      pos += 1;
    }

    depth -= 1;
    const result = applyScalarOrAggregate(name, args);
    return result === undefined ? undefined : withinRange(result);
  };

  const primary = (): number | undefined => {
    const token = tokens[pos];
    if (token === undefined) return undefined;
    if (token.type === "number") {
      pos += 1;
      if (isOp("%")) {
        pos += 1;
        return withinRange(token.value / 100);
      }
      return token.value;
    }
    if (token.type === "ident") {
      pos += 1;
      if (isOp("(")) {
        return callFunction(token.upper);
      }
      return resolveIdentifier(token.raw, token.upper);
    }
    if (token.value === "(") {
      pos += 1;
      depth += 1;
      if (depth > MAX_DEPTH) return undefined;
      const inner = comparison();
      depth -= 1;
      if (inner === undefined || !isOp(")")) return undefined;
      pos += 1;
      if (isOp("%")) {
        pos += 1;
        return withinRange(inner / 100);
      }
      return inner;
    }
    return undefined;
  };

  const unary = (): number | undefined => {
    if (isOp("-")) {
      pos += 1;
      depth += 1;
      if (depth > MAX_DEPTH) return undefined;
      const value = unary();
      depth -= 1;
      return value === undefined ? undefined : withinRange(-value);
    }
    if (isOp("+")) {
      pos += 1;
      depth += 1;
      if (depth > MAX_DEPTH) return undefined;
      const value = unary();
      depth -= 1;
      return value;
    }
    return primary();
  };

  const power = (): number | undefined => {
    const base = unary();
    if (base === undefined || !isOp("^")) return base;
    pos += 1;
    const exp = unary();
    if (
      exp === undefined ||
      isOp("^") ||
      (base === 0 && exp < 0) ||
      (base < 0 && !Number.isInteger(exp))
    ) {
      return undefined;
    }
    return withinRange(base ** exp);
  };

  const product = (): number | undefined => {
    let value = power();
    while (value !== undefined && (isOp("*") || isOp("/"))) {
      const divide = isOp("/");
      pos += 1;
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
    while (value !== undefined && (isOp("+") || isOp("-"))) {
      const subtract = isOp("-");
      pos += 1;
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
      const token = tokens[pos];
      if (
        value === undefined ||
        token?.type !== "operator" ||
        !isComparisonToken(token.value)
      ) {
        return value;
      }
      const op = token.value;
      pos += 1;
      const right = sum();
      if (right === undefined) return undefined;
      value = compareNumbers(value, op, right) ? 1 : 0;
    }
  };

  const value = comparison();
  return pos === tokens.length ? value : undefined;
}

// ============================================================================
// NUMERIC PICTURE FORMATTER (`\#`)
// ============================================================================

// Number.toFixed accepts at most 100 fractional digits. Keep a field
// with an unsupported picture unchanged rather than writing a partial value.
const MAX_FRACTION_DIGITS = 100;
function formatNumericPicture(
  value: number,
  picture: string,
): string | undefined {
  // Split optional positive;negative;zero sections (outside quotes).
  const sections: string[] = [];
  let current = "";
  let inSingle = false;
  for (const ch of picture) {
    if (ch === "'") {
      inSingle = !inSingle;
      current += ch;
    } else if (ch === ";" && !inSingle) {
      sections.push(current);
      current = "";
    } else {
      current += ch;
    }
  }
  sections.push(current);

  const normalized = Number(value.toPrecision(RESULT_PRECISION));
  let section = sections[0] ?? "0";
  let absValue = Math.abs(normalized);
  let implicitMinus = normalized < 0;

  if (normalized < 0 && sections[1] !== undefined) {
    section = sections[1];
    implicitMinus = false;
  } else if (normalized === 0 && sections[2] !== undefined) {
    section = sections[2];
    implicitMinus = false;
  }

  // Extract prefix, numeric pattern, and suffix.
  let prefix = "";
  let suffix = "";
  let patternStart = -1;
  let patternEnd = -1;
  let quote = false;
  for (let i = 0; i < section.length; i += 1) {
    const ch = section[i]!;
    if (ch === "'") {
      quote = !quote;
      continue;
    }
    if (!quote && (ch === "0" || ch === "#" || ch === "." || ch === ",")) {
      if (patternStart === -1) patternStart = i;
      patternEnd = i + 1;
    }
  }

  if (patternStart === -1) {
    return section.replaceAll("'", "");
  }

  prefix = section.slice(0, patternStart).replaceAll("'", "");
  const pattern = section.slice(patternStart, patternEnd);
  suffix = section.slice(patternEnd).replaceAll("'", "");

  if (suffix.includes("%") || prefix.includes("%")) {
    absValue *= 100;
  }

  const dotIdx = pattern.indexOf(".");
  const intPattern = dotIdx === -1 ? pattern : pattern.slice(0, dotIdx);
  const fracPattern = dotIdx === -1 ? "" : pattern.slice(dotIdx + 1);

  const useGrouping = intPattern.includes(",");
  const minIntDigits = intPattern.split("").filter((c) => c === "0").length;
  const maxFracDigits = fracPattern
    .split("")
    .filter((c) => c === "0" || c === "#").length;
  const minFracDigits = fracPattern.split("").filter((c) => c === "0").length;

  if (maxFracDigits > MAX_FRACTION_DIGITS) return undefined;
  const scale = 10 ** maxFracDigits;
  const rounded = Math.round(
    Number((absValue * scale).toPrecision(RESULT_PRECISION)),
  );
  const scaledValue = rounded / scale;

  const fixed = scaledValue.toFixed(maxFracDigits);
  const [rawInt = "0", rawFrac = ""] = fixed.split(".");

  let intPart =
    rawInt === "0" && minIntDigits === 0 && maxFracDigits > 0
      ? ""
      : rawInt.padStart(minIntDigits, "0");

  if (useGrouping && intPart.length > 3) {
    const groups: string[] = [];
    for (let end = intPart.length; end > 0; end -= 3)
      groups.push(intPart.slice(Math.max(0, end - 3), end));
    intPart = groups.reverse().join(",");
  }

  let fracPart = rawFrac;
  if (maxFracDigits > minFracDigits) {
    let trimmedEnd = fracPart.length;
    while (trimmedEnd > minFracDigits && fracPart[trimmedEnd - 1] === "0") {
      trimmedEnd -= 1;
    }
    fracPart = fracPart.slice(0, trimmedEnd);
  }

  const sign = implicitMinus && rounded > 0 ? "-" : "";
  const body = fracPart.length > 0 ? `${intPart}.${fracPart}` : intPart || "0";
  return `${sign}${prefix}${body}${suffix}`;
}

function formatFormulaNumber(
  raw: number,
  switches: readonly FieldSwitch[],
): string | undefined {
  const value = Number(raw.toPrecision(RESULT_PRECISION));
  const cleanZero = Object.is(value, -0) ? 0 : value;

  const picture = switches.find((s) => s.switch === "#")?.value;
  if (picture !== undefined) {
    return formatNumericPicture(cleanZero, picture);
  }

  const formatSwitch = switches.find(
    (s) =>
      s.switch === "*" &&
      s.value !== undefined &&
      s.value.toUpperCase() !== "MERGEFORMAT" &&
      s.value.toUpperCase() !== "CHARFORMAT",
  );
  if (formatSwitch !== undefined && Number.isInteger(cleanZero)) {
    return computePageNumber(cleanZero, {
      type: "UNKNOWN",
      raw: "",
      switches: [formatSwitch],
    });
  }

  return String(cleanZero);
}

/**
 * Evaluate a full `=` formula instruction (without the leading `=`).
 * Returns `undefined` if the expression is malformed or overflows.
 */
/** The names a formula may read as bookmarks. */
export const bookmarksInFormula = (
  formulaBodyWithSwitches: string,
): string[] => {
  const split = splitFormulaAndSwitches(formulaBodyWithSwitches);
  const tokens = split && tokenizeFormula(split.body);
  return (tokens ?? []).flatMap((token) =>
    token.type === "ident" ? [token.raw] : [],
  );
};

export function evaluateFormulaExpression(
  formulaBodyWithSwitches: string,
  ctx: ExpressionEvalContext,
): string | undefined {
  const split = splitFormulaAndSwitches(formulaBodyWithSwitches);
  if (split === undefined || split.body.length === 0) return undefined;
  const tokens = tokenizeFormula(split.body);
  if (tokens === undefined || tokens.length === 0) return undefined;
  const value = evaluateFormulaTokens(tokens, ctx);
  if (value === undefined) return undefined;
  return formatFormulaNumber(value, split.switches);
}

// ============================================================================
// COMPARE & IF FIELDS (ECMA-376 §17.16.5.14 & §17.16.5.25)
// ============================================================================

const COMPARISON_OPS: readonly ComparisonOp[] = [
  "<>",
  "<=",
  ">=",
  "=",
  "<",
  ">",
];

function matchComparisonOpAt(
  input: string,
  pos: number,
): ComparisonOp | undefined {
  for (const op of COMPARISON_OPS) {
    if (input.startsWith(op, pos)) return op;
  }
  return undefined;
}

function tokenizeConditionalArgs(input: string):
  | {
      args: string[];
      switches: FieldSwitch[];
    }
  | undefined {
  const args: string[] = [];
  let index = 0;
  let switchStart = -1;

  while (index < input.length) {
    while (index < input.length && isSpace(input[index])) {
      index += 1;
    }
    if (index >= input.length) break;

    if (input[index] === "\\") {
      switchStart = index;
      break;
    }

    if (input[index] === '"') {
      index += 1;
      let value = "";
      let closed = false;
      while (index < input.length) {
        const ch = input[index]!;
        if (ch === "\\" && input[index + 1] === '"') {
          value += '"';
          index += 2;
          continue;
        }
        if (ch === '"') {
          index += 1;
          closed = true;
          break;
        }
        value += ch;
        index += 1;
      }
      if (!closed) return undefined;
      args.push(value);
      continue;
    }

    // Check for comparison operators standing alone or touching operands.
    const matchedOp = matchComparisonOpAt(input, index);
    if (matchedOp !== undefined) {
      args.push(matchedOp);
      index += matchedOp.length;
      continue;
    }

    let end = index;
    while (
      end < input.length &&
      !isSpace(input[end]) &&
      input[end] !== '"' &&
      input[end] !== "\\" &&
      matchComparisonOpAt(input, end) === undefined
    ) {
      end += 1;
    }
    if (end === index) return undefined;
    args.push(input.slice(index, end));
    index = end;
  }

  const switches =
    switchStart === -1
      ? []
      : (parseTrailingSwitches(input.slice(switchStart)) ?? []);
  return { args, switches };
}

// A wildcard may retry the suffix at every input position. Bound those
// retries and retain the cached field result if the pattern is too costly.
const MAX_WILDCARD_STEPS = 65_536;
function wildcardMatch(text: string, pattern: string): boolean | undefined {
  if (!pattern.includes("*") && !pattern.includes("?")) return text === pattern;
  if (text.length + pattern.length > MAX_WILDCARD_STEPS) return undefined;
  const input = Array.from(text);
  const tokens = Array.from(pattern);
  let i = 0;
  let j = 0;
  let star = -1;
  let retry = 0;
  let steps = 0;
  while (i < input.length) {
    if (++steps > MAX_WILDCARD_STEPS) return undefined;
    if (tokens[j] === "*") {
      star = j++;
      retry = i;
    } else if (tokens[j] === "?" || tokens[j] === input[i]) {
      i += 1;
      j += 1;
    } else if (star >= 0) {
      j = star + 1;
      i = ++retry;
    } else return false;
  }
  while (tokens[j] === "*") j += 1;
  return j === tokens.length;
}

function evaluateComparison(
  left: string,
  op: ComparisonOp,
  right: string,
): boolean | undefined {
  const leftNum = parseNumericText(left);
  const rightNum = parseNumericText(right);
  if (leftNum !== undefined && rightNum !== undefined) {
    return compareNumbers(leftNum, op, rightNum);
  }
  switch (op) {
    case "=":
    case "<>": {
      const match = wildcardMatch(left, right);
      if (match === undefined) return undefined;
      return op === "=" ? match : !match;
    }
    case "<":
      return left < right;
    case "<=":
      return left <= right;
    case ">":
      return left > right;
    default:
      op satisfies ">=";
      return left >= right;
  }
}

const isComparisonOp = (token: string | undefined): token is ComparisonOp =>
  token !== undefined && (COMPARISON_OPS as readonly string[]).includes(token);

/**
 * Evaluate a `COMPARE` field body (everything after `COMPARE`).
 * Returns `"1"` if the comparison holds, `"0"` otherwise, or `undefined` if malformed.
 */
export function evaluateCompareField(body: string): string | undefined {
  const parsed = tokenizeConditionalArgs(body);
  if (parsed === undefined || parsed.args.length < 3) return undefined;
  const [left, op, right] = parsed.args;
  if (left === undefined || !isComparisonOp(op) || right === undefined) {
    return undefined;
  }
  const match = evaluateComparison(left, op, right);
  if (match === undefined) return undefined;
  return match ? "1" : "0";
}

/**
 * Evaluate an `IF` field body (everything after `IF`).
 * Returns the selected branch text (with `\*` casing switch applied), or `undefined` if malformed.
 */
export function evaluateIfField(body: string): string | undefined {
  const parsed = tokenizeConditionalArgs(body);
  if (parsed === undefined || parsed.args.length < 4) return undefined;
  const [left, op, right, trueText, falseText = ""] = parsed.args;
  if (
    left === undefined ||
    !isComparisonOp(op) ||
    right === undefined ||
    trueText === undefined
  ) {
    return undefined;
  }
  const match = evaluateComparison(left, op, right);
  if (match === undefined) return undefined;
  const selected = match ? trueText : falseText;
  const formatSwitch = parsed.switches.find(
    (s) =>
      s.switch === "*" &&
      s.value !== undefined &&
      s.value.toUpperCase() !== "MERGEFORMAT" &&
      s.value.toUpperCase() !== "CHARFORMAT",
  )?.value;
  return applyTextFormatSwitch(selected, formatSwitch);
}
