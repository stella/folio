/**
 * The producer's "I could not paint this" channel.
 *
 * A backend cannot tell an empty region from an unimplemented one, so every
 * construct that reaches the builder and does not become primitives is named
 * here instead of being dropped. Entries are deduplicated by
 * construct+page+detail: a repeated construct on one page is one fact, not one
 * fact per occurrence, and a list that grows with document length is a list
 * nobody reads.
 */

import type { DisplayUnsupported } from "../types";
import type { UnsupportedConstruct } from "../unsupportedConstructs";

export class UnsupportedCollector {
  private readonly entries: DisplayUnsupported[] = [];
  private readonly seen = new Set<string>();

  report(
    construct: UnsupportedConstruct,
    pageIndex: number | "document",
    detail: string,
  ): void {
    const key = `${construct}\u0000${pageIndex}\u0000${detail}`;
    if (this.seen.has(key)) {
      return;
    }
    this.seen.add(key);
    this.entries.push(
      pageIndex === "document"
        ? { construct, pageIndex: 0, scope: "document", detail }
        : { construct, pageIndex, detail },
    );
  }

  snapshot(): readonly DisplayUnsupported[] {
    return this.entries;
  }
}
