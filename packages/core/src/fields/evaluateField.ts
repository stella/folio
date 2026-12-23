import {
  computePageNumber,
  formatDate,
  parseFieldInstruction,
} from "../docx/fieldParser";
import type { ParsedFieldInstruction } from "../docx/fieldParser";
import type { FieldFormulaPart } from "../layout-engine/types";
import { localeDate, localeTime } from "./fieldClock";
import type { FieldContext } from "./fieldContext";
import { evaluateFieldFormula } from "./formulaField";
import { resolveRunningStyleReference } from "./runningStyleReferences";

/** The `\@` date picture, or undefined. Unlike the general format switch, this
 *  must NOT match `\*` (e.g. `\* MERGEFORMAT`), which is not a date format. */
function dateFormatSwitch(parsed: ParsedFieldInstruction): string | undefined {
  return parsed.switches.find((s) => s.switch === "@")?.value;
}

function hasRefNumberingOrPositionSwitch(
  parsed: ParsedFieldInstruction,
): boolean {
  return hasAnySwitch(parsed, ["n", "r", "w", "t", "p"]);
}

function hasPageRefPositionSwitch(parsed: ParsedFieldInstruction): boolean {
  return hasAnySwitch(parsed, ["p"]);
}

function hasSeqHiddenSwitch(parsed: ParsedFieldInstruction): boolean {
  return hasAnySwitch(parsed, ["h"]);
}

function hasAnySwitch(
  parsed: ParsedFieldInstruction,
  names: readonly string[],
): boolean {
  return names.some((name) => hasSwitch(parsed, name));
}

function hasSwitch(parsed: ParsedFieldInstruction, name: string): boolean {
  const normalized = name.toLowerCase();
  if (parsed.switches.some((s) => s.switch.toLowerCase() === normalized)) {
    return true;
  }
  const pattern = new RegExp(`\\\\${normalized}\\b`, "iu");
  return pattern.test(parsed.raw);
}

type EvaluateFieldOptions = {
  /** Shown for unsupported field types and unresolved references. */
  fallback?: string;
  /** Run identity (`pmStart`) used to look up a precomputed SEQ value. */
  instanceId?: number;
  /** Locked fields preserve their cached result instead of recalculating. */
  locked?: boolean;
  /** An `=` field's code with its nested fields apart (`FieldRun.formula`). */
  formula?: readonly FieldFormulaPart[];
};

/**
 * Evaluate a parsed field instruction to its display string for `ctx`.
 *
 * Returns `options.fallback` (default empty) for field types this engine does
 * not compute and for references that do not resolve in the current layout, so
 * an unsupported or dangling field keeps its last-known cached text rather than
 * vanishing. Pure: all position-dependent inputs come from `ctx`.
 */
export function evaluateField(
  parsed: ParsedFieldInstruction,
  ctx: FieldContext,
  options: EvaluateFieldOptions = {},
): string {
  const fallback = options.fallback ?? "";
  if (options.locked) {
    return fallback;
  }
  if (options.formula !== undefined) {
    return evaluateFieldFormula(options.formula, ctx) ?? fallback;
  }

  switch (parsed.type) {
    case "PAGE":
      return computePageNumber(ctx.pageNumber, parsed, ctx.pageNumberFormat);
    case "NUMPAGES":
      return computePageNumber(ctx.totalPages, parsed);
    case "SECTIONPAGES":
      return ctx.sectionPages === undefined
        ? fallback
        : computePageNumber(ctx.sectionPages, parsed);

    case "TIME": {
      const format = dateFormatSwitch(parsed);
      return format ? formatDate(ctx.clock, format) : localeTime(ctx.clock);
    }

    case "DATE": {
      const format = dateFormatSwitch(parsed);
      return format ? formatDate(ctx.clock, format) : localeDate(ctx.clock);
    }

    case "CREATEDATE":
    case "SAVEDATE":
    case "PRINTDATE":
      return fallback;

    case "PAGEREF": {
      if (hasPageRefPositionSwitch(parsed)) {
        return fallback;
      }
      const page = parsed.argument
        ? ctx.bookmarkPages.get(parsed.argument)
        : undefined;
      return page === undefined
        ? fallback
        : computePageNumber(page.number, parsed, page.format);
    }

    case "REF": {
      if (hasRefNumberingOrPositionSwitch(parsed)) {
        return fallback;
      }
      const text = parsed.argument
        ? ctx.bookmarkText.get(parsed.argument)
        : undefined;
      return text ?? fallback;
    }

    case "STYLEREF":
      return ctx.runningStyle === undefined
        ? fallback
        : (resolveRunningStyleReference(parsed, ctx.runningStyle) ?? fallback);

    case "SEQ": {
      if (hasSeqHiddenSwitch(parsed)) {
        return fallback;
      }
      const value =
        options.instanceId === undefined
          ? undefined
          : ctx.seqValues.get(options.instanceId);
      return value === undefined ? fallback : computePageNumber(value, parsed);
    }

    default:
      return fallback;
  }
}

/** Parse `instruction` then evaluate it; convenience for callers holding the
 *  raw instruction string rather than a pre-parsed instruction. */
export function evaluateFieldInstruction(
  instruction: string,
  ctx: FieldContext,
  options: EvaluateFieldOptions = {},
): string {
  return evaluateField(parseFieldInstruction(instruction), ctx, options);
}
