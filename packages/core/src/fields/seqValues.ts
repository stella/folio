import {
  type ParsedFieldInstruction,
  parseFieldInstruction,
} from "../docx/fieldParser";
import { forEachBlockContent } from "../layout-engine/fieldRuns";
import type { FlowBlock } from "../layout-engine/types";

/** Counts SEQ fields met in document order, for the page and for updating. */
export type SeqCounter = {
  /** The number of the next SEQ field; it counts from there on. */
  readonly next: (parsed: ParsedFieldInstruction) => number;
};

/**
 * Numbering is per identifier (the field argument, e.g. `Figure`), whose case
 * does not count: `SEQ figure` continues `SEQ Figure`. Honours `\r n` (reset
 * to n) and `\c` (repeat the current number); every other SEQ adds one.
 */
export function createSeqCounter(): SeqCounter {
  const counters = new Map<string, number>();
  return {
    next: ({ argument, switches }) => {
      const id = (argument ?? "").trim().toLowerCase();
      const current = counters.get(id) ?? 0;
      const named = (name: string) =>
        switches.find((candidate) => candidate.switch.toLowerCase() === name);
      const reset = named("r")?.value;
      let value = current + 1;
      if (reset !== undefined) {
        const parsed = Number.parseInt(reset, 10);
        value = Number.isNaN(parsed) ? 1 : parsed;
      } else if (named("c") !== undefined) {
        value = current;
      }
      counters.set(id, value);
      return value;
    },
  };
}

/**
 * Assign each SEQ field instance its number in document order, keyed by the
 * field run's `pmStart`. Independent of pagination, so it runs once per
 * document, not per layout pass.
 */
export function buildSeqValues(
  blocks: readonly FlowBlock[],
): Map<number, number> {
  const counter = createSeqCounter();
  const values = new Map<number, number>();
  for (const block of blocks) {
    forEachBlockContent(block, (run) => {
      if (run.kind !== "field" || run.pmStart === undefined) {
        return;
      }
      const parsed = parseFieldInstruction(run.instruction || run.fieldType);
      if (parsed.type === "SEQ") {
        values.set(run.pmStart, counter.next(parsed));
      }
    });
  }
  return values;
}
