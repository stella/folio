/**
 * The producer's "I could not paint this" channel.
 *
 * A backend cannot tell an empty region from an unimplemented one, so every
 * construct that reaches the builder and does not become primitives is named
 * here instead of being dropped. Entries are deduplicated by
 * construct+page+scope+detail+item: a repeated construct on one page is one
 * fact, not one fact per occurrence, and a list that grows with document length
 * is a list nobody reads. An entry that names its item is a fact about that item,
 * so two items keep two entries.
 */

import { panic } from "better-result";

import type { BlockId } from "../../layout-engine/types";
import type {
  DisplayStoryRef,
  DisplayUnsupported,
  DisplayUnsupportedItem,
} from "../types";
import type { UnsupportedConstruct } from "../unsupportedConstructs";

export type UnsupportedReport = DisplayUnsupported & {
  readonly construct: UnsupportedConstruct;
};

export class UnsupportedCollector {
  private readonly entries: DisplayUnsupported[] = [];
  private readonly seen = new Set<string>();

  report(entry: UnsupportedReport): void {
    const { construct, pageIndex, scope, detail, item } = entry;
    const key = JSON.stringify([
      construct,
      pageIndex,
      scope ?? null,
      detail,
      item ?? null,
    ]);
    if (this.seen.has(key)) {
      return;
    }
    this.seen.add(key);
    this.entries.push(entry);
  }

  snapshot(): readonly DisplayUnsupported[] {
    return this.entries;
  }
}

/** A block of the story being painted. */
export const unsupportedItem = (
  context: { readonly story: DisplayStoryRef },
  blockId: BlockId,
): DisplayUnsupportedItem => ({
  story: context.story,
  blockId: String(blockId),
});

type UnsupportedRun = {
  readonly pmStart?: number;
  readonly pmEnd?: number;
};

/**
 * One run of `block`. A run with no model range is named by its index, so two
 * alike runs of one block stay two items; the painter hands non-text runs on
 * as they are, so the run is always one of the block's own.
 */
export const unsupportedRunItem = (
  context: { readonly story: DisplayStoryRef },
  block: { readonly id: BlockId; readonly runs: readonly UnsupportedRun[] },
  run: UnsupportedRun,
): DisplayUnsupportedItem => ({
  story: context.story,
  blockId: String(block.id),
  run:
    run.pmStart === undefined || run.pmEnd === undefined
      ? { type: "index", index: runIndexIn(block.runs, run) }
      : { type: "range", pmStart: run.pmStart, pmEnd: run.pmEnd },
});

const runIndexIn = (
  runs: readonly UnsupportedRun[],
  run: UnsupportedRun,
): number => {
  const index = runs.indexOf(run);
  return index === -1
    ? panic("A reported run is not one of its block's runs.")
    : index;
};
