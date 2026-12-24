import type { Run } from "../types/document";
import { bookmarkKey, parseReference } from "./referenceText";

const MAX_NESTED_FIELD_DEPTH = 8;

type NestedFieldEvaluator = (
  instruction: string,
  cached: string | undefined,
) => string | undefined;

/**
 * The instruction of a complex field with each field nested in its code
 * replaced by its result: what `evaluate` returns, or else the cached one.
 */
export function expandFieldCode(
  instruction: string,
  code: readonly Run[],
  evaluate: NestedFieldEvaluator,
): string | undefined {
  const stack: {
    instruction: string;
    cached: string | undefined;
    locked: boolean;
  }[] = [];
  let out = "";
  let nested = false;
  const append = (text: string) => {
    const current = stack.at(-1);
    if (!current) out += text;
    else if (current.cached !== undefined) current.cached += text;
    else current.instruction += text;
  };

  for (const run of code) {
    for (const part of run.content) {
      if (part.type === "instrText" || part.type === "text") {
        append(part.text);
        continue;
      }
      if (part.type !== "fieldChar") continue;
      if (part.charType === "begin") {
        if (stack.length === MAX_NESTED_FIELD_DEPTH) return undefined;
        nested = true;
        stack.push({
          instruction: "",
          cached: undefined,
          locked: part.fldLock === true,
        });
      } else if (part.charType === "separate") {
        const current = stack.at(-1);
        if (!current || current.cached !== undefined) return undefined;
        current.cached = "";
      } else {
        const current = stack.pop();
        if (!current) return undefined;
        // A locked parent's cached result is authoritative. Evaluating a
        // nested sequence in it would advance the document counter.
        const useCache =
          current.locked ||
          stack.some((parent) => parent.locked || parent.cached !== undefined);
        const result = useCache
          ? current.cached
          : (evaluate(current.instruction, current.cached) ?? current.cached);
        if (result === undefined) return undefined;
        append(result);
      }
    }
  }
  if (stack.length > 0) return undefined;
  return nested ? out : instruction;
}

type FieldSource = {
  instruction: string;
  /** The runs of a complex field's code, with the fields nested in it. */
  code: readonly Run[];
  locked: boolean;
};

/**
 * Every name in a formula that evaluating it may look up as a bookmark; for a
 * malformed one, which reads none, there may be more. Reading the names alone
 * keeps the evaluator out of what a page loads.
 */
export const bookmarksInFormula = (formula: string): readonly string[] => {
  const switches = formula.indexOf("\\");
  const body = switches < 0 ? formula : formula.slice(0, switches);
  return body.match(/[A-Z_a-z][\dA-Z_a-z]*/gu) ?? [];
};

const NO_BOOKMARKS: ReadonlySet<string> = new Set();

/**
 * Keys of the bookmarks whose text updating a field takes into its result: a
 * REF field's, a formula's operands, and those of the fields nested in it. A
 * locked field keeps its result, so nothing reaches through it.
 */
export const bookmarksReadBy = ({
  instruction,
  code,
  locked,
}: FieldSource): ReadonlySet<string> => {
  if (locked) return NO_BOOKMARKS;
  const read = new Set<string>();
  const addFrom = (source: string) => {
    const reference = parseReference(source);
    if (reference?.shows === "text") read.add(bookmarkKey(reference.bookmark));
    const formula = source.trim();
    if (!formula.startsWith("=")) return;
    for (const name of bookmarksInFormula(formula.slice(1))) {
      read.add(bookmarkKey(name));
    }
  };
  const expanded = expandFieldCode(instruction, code, (nested, cached) => {
    addFrom(nested);
    return cached ?? "";
  });
  addFrom(expanded ?? instruction);
  return read;
};
