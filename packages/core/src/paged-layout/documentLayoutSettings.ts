/**
 * Document-wide settings translated into flow conversion and pagination options.
 *
 * Both the interactive editor pipeline (`controller/layoutPipelineExecution.ts`)
 * and headless pagination (`headless-layout.ts`) read from this one helper so
 * body flow, non-body stories (headers, footers, footnotes, endnotes), and
 * pagination compatibility policies stay aligned.
 */

import type { ConvertFootnoteOptions } from "../layout-bridge/convert/footnoteLayout";
import type { ConvertHeaderFooterOptions } from "../layout-bridge/convert/headerFooterLayout";
import type { ToFlowBlocksOptions } from "../layout-bridge/convert/toFlowBlocks";
import { resolveAnchorLayoutInCellCompatibility } from "../layout-engine/anchorLayoutInCellCompatibility";
import { resolveJustificationCompatibility } from "../layout-engine/justificationCompatibility";
import { keepNextOverflowForCompatibility } from "../layout-engine/keepNextCompatibility";
import { resolveLineBreakRules } from "../layout-engine/lineBreakRulesCompatibility";
import { columnBalancingForCompatibility } from "../layout-engine/noColumnBalanceCompatibility";
import { paragraphStartBreakSpacingForCompatibility } from "../layout-engine/paragraphStartBreakCompatibility";
import { tableHeaderGroupStartForCompatibility } from "../layout-engine/tableHeaderCompatibility";
import {
  resolveTableIndentCompatibility,
  resolveTableSideBorderAlignment,
} from "../layout-engine/tableIndentCompatibility";
import type { LayoutOptions } from "../layout-engine/types";
import type { DocumentSettings } from "../types/document";

type SharedStoryFlowOptionKey = keyof ConvertHeaderFooterOptions &
  keyof ConvertFootnoteOptions &
  keyof ToFlowBlocksOptions;

type StoryFlowOptionKey =
  | "clrSchemeMapping"
  | "defaultTabStopTwips"
  | "lineBreakRules"
  | "doNotUseHTMLParagraphAutoSpacing"
  | "noExtraLineSpacing"
  | "justificationCompatibility"
  | "tableIndentCompatibility"
  | "tableSideBorderAlignment"
  | "forceAnchorLayoutInCell"
  | "automaticHyphenation";

type DocumentStoryFlowSettings = Pick<
  Pick<
    ConvertHeaderFooterOptions & ConvertFootnoteOptions & ToFlowBlocksOptions,
    SharedStoryFlowOptionKey
  >,
  StoryFlowOptionKey
> &
  Pick<
    ConvertHeaderFooterOptions & ConvertFootnoteOptions,
    "overrideTableStyleFontSizeAndJustification"
  >;

type DocumentBodyFlowSettings = Pick<
  ToFlowBlocksOptions,
  StoryFlowOptionKey | "splitPageBreakAndParagraphMark" | "gutterAtTop"
>;

type DocumentPaginationLayoutSettings = Required<
  Pick<
    LayoutOptions,
    | "columnBalancing"
    | "tableHeaderGroupStart"
    | "keepNextOverflow"
    | "paragraphStartBreakSpacing"
  >
> &
  Pick<LayoutOptions, "suppressTopSpacing">;

export type DocumentLayoutSettings = {
  readonly bodyFlowOptions: Readonly<DocumentBodyFlowSettings>;
  readonly storyFlowOptions: Readonly<DocumentStoryFlowSettings>;
  readonly layoutOptions: Readonly<DocumentPaginationLayoutSettings>;
};

type ResolveDocumentLayoutSettingsOptions = {
  /**
   * Explicit `w:defaultTabStop` value supplied outside `settings` (for example
   * by an editor adapter dependency). Falls back to `settings?.defaultTabStop`
   * when omitted or `undefined`.
   */
  readonly defaultTabStopTwips?: number | undefined;
};

const resolveAutomaticHyphenation = (
  settings: DocumentSettings | undefined,
): ToFlowBlocksOptions["automaticHyphenation"] => {
  if (settings?.autoHyphenation !== true) {
    return undefined;
  }
  const automaticHyphenation: NonNullable<
    ToFlowBlocksOptions["automaticHyphenation"]
  > = {
    enabled: true,
  };
  if (settings.doNotHyphenateCaps !== undefined) {
    automaticHyphenation.doNotHyphenateCaps = settings.doNotHyphenateCaps;
  }
  if (settings.consecutiveHyphenLimit !== undefined) {
    automaticHyphenation.consecutiveLineLimit = settings.consecutiveHyphenLimit;
  }
  if (settings.hyphenationZoneTwips !== undefined) {
    automaticHyphenation.hyphenationZoneTwips = settings.hyphenationZoneTwips;
  }
  return automaticHyphenation;
};

/**
 * Derive shared body-flow, story-flow, and pagination compatibility options
 * from `word/settings.xml`. Absent or `false` flags remain omitted on optional
 * flow fields so downstream defaults stay intact.
 */
export const resolveDocumentLayoutSettings = (
  settings: DocumentSettings | null | undefined,
  options?: ResolveDocumentLayoutSettingsOptions,
): DocumentLayoutSettings => {
  const normalizedSettings = settings ?? undefined;
  const compatibilityMode = normalizedSettings?.compatibilityMode;
  const defaultTabStopTwips =
    options?.defaultTabStopTwips ?? normalizedSettings?.defaultTabStop;
  const lineBreakRules = resolveLineBreakRules(normalizedSettings);
  const justificationCompatibility =
    resolveJustificationCompatibility(compatibilityMode);
  const tableIndentCompatibility =
    resolveTableIndentCompatibility(compatibilityMode);
  const tableSideBorderAlignment =
    resolveTableSideBorderAlignment(compatibilityMode);
  const forceAnchorLayoutInCell =
    resolveAnchorLayoutInCellCompatibility(compatibilityMode);
  const automaticHyphenation = resolveAutomaticHyphenation(normalizedSettings);

  const storyFlowOptions: DocumentStoryFlowSettings = {};
  if (defaultTabStopTwips !== undefined) {
    storyFlowOptions.defaultTabStopTwips = defaultTabStopTwips;
  }
  if (normalizedSettings?.clrSchemeMapping !== undefined) {
    storyFlowOptions.clrSchemeMapping = normalizedSettings.clrSchemeMapping;
  }
  if (lineBreakRules !== undefined) {
    storyFlowOptions.lineBreakRules = lineBreakRules;
  }
  if (normalizedSettings?.doNotUseHTMLParagraphAutoSpacing === true) {
    storyFlowOptions.doNotUseHTMLParagraphAutoSpacing = true;
  }
  if (normalizedSettings?.noExtraLineSpacing === true) {
    storyFlowOptions.noExtraLineSpacing = true;
  }
  if (justificationCompatibility !== undefined) {
    storyFlowOptions.justificationCompatibility = justificationCompatibility;
  }
  if (tableIndentCompatibility !== undefined) {
    storyFlowOptions.tableIndentCompatibility = tableIndentCompatibility;
  }
  if (tableSideBorderAlignment !== undefined) {
    storyFlowOptions.tableSideBorderAlignment = tableSideBorderAlignment;
  }
  if (forceAnchorLayoutInCell) {
    storyFlowOptions.forceAnchorLayoutInCell = true;
  }
  if (automaticHyphenation !== undefined) {
    storyFlowOptions.automaticHyphenation = automaticHyphenation;
  }

  const bodyFlowOptions: DocumentBodyFlowSettings = {
    ...storyFlowOptions,
  };
  if (normalizedSettings?.splitPageBreakAndParagraphMark === true) {
    bodyFlowOptions.splitPageBreakAndParagraphMark = true;
  }
  if (normalizedSettings?.gutterAtTop === true) {
    bodyFlowOptions.gutterAtTop = true;
  }

  if (normalizedSettings?.overrideTableStyleFontSizeAndJustification === true) {
    storyFlowOptions.overrideTableStyleFontSizeAndJustification = true;
  }
  const layoutOptions: DocumentPaginationLayoutSettings = {
    ...(normalizedSettings?.suppressTopSpacing
      ? { suppressTopSpacing: true }
      : {}),
    columnBalancing: columnBalancingForCompatibility(
      normalizedSettings?.noColumnBalance,
      compatibilityMode,
    ),
    tableHeaderGroupStart:
      tableHeaderGroupStartForCompatibility(compatibilityMode),
    keepNextOverflow: keepNextOverflowForCompatibility(compatibilityMode),
    paragraphStartBreakSpacing:
      paragraphStartBreakSpacingForCompatibility(compatibilityMode),
  };

  return {
    bodyFlowOptions,
    storyFlowOptions,
    layoutOptions,
  };
};
