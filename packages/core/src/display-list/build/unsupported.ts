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

type UnsupportedRun = {
  readonly pmStart?: number;
  readonly pmEnd?: number;
};

/** A block of the story being painted, and one of its runs when given. */
export const unsupportedItem = (
  context: { readonly story: DisplayStoryRef },
  blockId: BlockId,
  run?: UnsupportedRun,
): DisplayUnsupportedItem => ({
  story: context.story,
  blockId: String(blockId),
  ...(run?.pmStart === undefined || run.pmEnd === undefined
    ? {}
    : { run: { pmStart: run.pmStart, pmEnd: run.pmEnd } }),
});
