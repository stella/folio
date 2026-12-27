import { Result } from "better-result";

import manifest from "../package.json" with { type: "json" };
import { createFolioAIEditSnapshot } from "./ai-edits/snapshot";
import type { FolioAIBlockAnchor } from "./ai-edits/types";
import type {
  DisplayHitRegion,
  DisplayList,
  DisplayPrimitive,
} from "./display-list/types";
import type { FieldClock } from "./fields/fieldClock";
import {
  createFontsourceFaces,
  type FontsourceFiles,
} from "./fonts/fontsourceFaces";
import {
  type HeadlessFontSubstitution,
  installHeadlessMeasureProvider,
} from "./fonts/headlessMeasure";
import { layoutHeadlessDisplayList } from "./headless-display-list";
import type { HeadlessLayoutError, HeadlessLayoutGap } from "./headless-layout";
import { runExclusively } from "./internal/headlessQueue";
import { ensureParaIdsInDoc } from "./prosemirror/paraIds";
import type { DocxInput } from "./utils/docxInput";
import { itemBefore } from "./utils/listItems";

export const docxBlockPagesVersion = manifest.version;
type PageSpan = { readonly first: number; readonly last: number };
export type DocxBlockPages = {
  readonly engineVersion: string;
  readonly pageCount: number;
  readonly pageByBlockId: Readonly<Partial<Record<string, PageSpan>>>;
  readonly substitutions: readonly HeadlessFontSubstitution[];
  readonly gaps: readonly HeadlessLayoutGap[];
};

// Snapshot anchors are in document order, but table cells and floating text
// need not paint in that order. Find the innermost paragraph at a line start.
const anchorAt = (anchors: readonly FolioAIBlockAnchor[], position: number) => {
  let lo = 0;
  let hi = anchors.length;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    const anchor = anchors.at(mid);
    if (anchor && anchor.from <= position) lo = mid + 1;
    else hi = mid;
  }
  const anchor = itemBefore(anchors, lo);
  return anchor && position < anchor.to ? anchor : undefined;
};

const paintedPages = (
  list: DisplayList,
  anchors: readonly FolioAIBlockAnchor[],
) => {
  const spans = new Map<string, PageSpan>();
  const visit = (regions: readonly DisplayHitRegion[], page: number): void => {
    for (const region of regions) {
      const range = region.model?.pmRange;
      if (region.kind === "line" && range?.story.kind === "body") {
        const anchor = anchorAt(anchors, range.start);
        if (anchor) {
          const prior = spans.get(anchor.id);
          spans.set(anchor.id, { first: prior?.first ?? page, last: page });
        }
      }
      visit(region.children, page);
    }
  };
  // Split rows paint their visible lines in a clip group. Rotated cells
  // also keep a separate region tree, in the coordinates of the group.
  const visitGroups = (
    primitives: readonly DisplayPrimitive[],
    page: number,
  ): void => {
    for (const primitive of primitives) {
      if (primitive.kind === "clipGroup" || primitive.kind === "rotateGroup") {
        visit(primitive.regions, page);
      }
      if ("children" in primitive) visitGroups(primitive.children, page);
    }
  };
  for (const page of list.pages) {
    visit(page.regions, page.pageNumber);
    visitGroups(page.primitives, page.pageNumber);
  }
  return Object.fromEntries(spans);
};

/** Physical pages of rendered body paragraphs, including table cells.
 * Missing entries have no visible line. Supply the same fonts and clock as the reader.
 */
export const docxBlockPages = (
  input: DocxInput,
  options: { readonly fonts: FontsourceFiles; readonly clock: FieldClock },
): Promise<Result<DocxBlockPages, HeadlessLayoutError>> =>
  runExclusively(async () => {
    const faces = createFontsourceFaces(options.fonts);
    const measure = installHeadlessMeasureProvider(faces.source);
    const built = await layoutHeadlessDisplayList(input, {
      cellTextMode: "interactive",
      clock: options.clock,
    });
    if (built.isErr()) return Result.err(built.error);
    const { laidOut, list } = built.value;
    const snapshot = createFolioAIEditSnapshot(
      ensureParaIdsInDoc(laidOut.proseDoc),
    );
    const anchors = Object.values(snapshot.anchors).toSorted(
      (a, b) => a.from - b.from,
    );
    return Result.ok({
      engineVersion: docxBlockPagesVersion,
      pageCount: list.pages.length,
      pageByBlockId: paintedPages(list, anchors),
      substitutions: measure.substitutions(),
      gaps: laidOut.unsupported,
    });
  });
