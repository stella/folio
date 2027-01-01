/**
 * Converts a ProseMirror paragraph node to a ParagraphBlock, including
 * paragraph visibility and payload predicates.
 */

import { panic } from "better-result";
import type { Node as PMNode } from "prosemirror-model";

import { statesNoBorder } from "@stll/docx-core/model";

import { getFontAlternate } from "../../fonts/fontAlternates";
import { setParagraphFrame } from "../../layout-engine/paragraphFrame";
import { isFloatingImageRun } from "../../layout-engine/types";
import type {
  ParagraphAttrs,
  ParagraphBlock,
  Run,
} from "../../layout-engine/types";
import {
  expectParagraphAttrs,
  expectRunPropertyChangeMarkAttrs,
} from "../../prosemirror/attrs";
import { expectBookmarkBoundaryAttrs } from "../../prosemirror/bookmarkBoundaryAttrs";
import { advanceVisibleListMarker } from "../../prosemirror/listMarker";
import type { ParagraphAttrs as PMParagraphAttrs } from "../../prosemirror/schema/nodes";
import { paragraphHoldsOnlySectionMark } from "../../prosemirror/sectionCarrier";
import { expectTextBoxAnchorAttrs } from "../../prosemirror/textBoxAnchorAttrs";
import { nextBlockId, twipsToPixels } from "./flowConversionShared";
import type {
  CounterFreeFlowConversionOptions,
  FlowConversionOptions,
} from "./flowConversionShared";
import {
  paragraphAttrsWithListMarker,
  type ParagraphListMarker,
} from "./paragraphAttrs";
import { resolveParagraphMarkFormatting } from "./paragraphMarkFormatting";
import { paragraphToRuns } from "./paragraphRuns";
import type { FlowBreakRunProjection } from "./paragraphRuns";
import {
  resolveEastAsiaThemeFont,
  resolveWesternThemeFont,
} from "./textFormattingConversion";

const DETACHED_WATERMARK_HOST_ATTR = "_detachedWatermarkHost";

const expectDetachedWatermarkHostAttr = (
  attrs: Readonly<Record<string, unknown>>,
): boolean => {
  const value = Reflect.get(attrs, DETACHED_WATERMARK_HOST_ATTR);
  if (value === null || value === undefined) {
    return false;
  }
  if (typeof value !== "boolean") {
    panic(
      "Invalid ProseMirror detached watermark host attrs:\nparagraph.attrs._detachedWatermarkHost: Expected a boolean.",
    );
  }
  return value;
};

/** An explicit position also anchors drawings with no wrap mode. */
export const isAnchoredImageRun = (run: Run): boolean =>
  run.kind === "image" &&
  (run.position !== undefined || isFloatingImageRun(run));

function hasOnlyHiddenRuns(runs: Run[]): boolean {
  return (
    runs.length > 0 &&
    runs.every(
      (run) =>
        (run.kind === "text" || run.kind === "field") && run.hidden === true,
    )
  );
}

export function hasVisibleParagraphPayload(attrs: ParagraphAttrs): boolean {
  return (
    (attrs.listMarker !== undefined && !attrs.listMarkerHidden) ||
    attrs.borders?.top !== undefined ||
    attrs.borders?.bottom !== undefined ||
    attrs.borders?.left !== undefined ||
    attrs.borders?.right !== undefined ||
    attrs.borders?.between !== undefined ||
    attrs.borders?.bar !== undefined ||
    attrs.shading !== undefined
  );
}

/** Whether any `w:pBdr` side draws a rule (`none`/`nil` sides draw nothing). */
export function drawsParagraphBorder(
  borders: PMParagraphAttrs["borders"],
): boolean {
  if (!borders) {
    return false;
  }
  return [
    borders.top,
    borders.bottom,
    borders.left,
    borders.right,
    borders.between,
    borders.bar,
  ].some(
    (border) => border?.style !== undefined && !statesNoBorder(border.style),
  );
}

/** Convert a paragraph node, advancing the list counters past it. */
export function convertParagraph(
  node: PMNode,
  startPos: number,
  options: FlowConversionOptions,
  flowBreaks?: FlowBreakRunProjection[],
): ParagraphBlock {
  return convertParagraphWithListMarker(
    node,
    startPos,
    options,
    paragraphListMarker(node, options),
    flowBreaks,
  );
}

/**
 * Whether a paragraph holds a pending formatting change: a recorded change of
 * its own properties, or a run whose mark records a change of its run
 * properties, as the review list lists them.
 */
const holdsFormattingRevision = (
  node: PMNode,
  pmAttrs: ReturnType<typeof expectParagraphAttrs>,
): boolean => {
  if ((pmAttrs._propertyChanges?.length ?? 0) > 0) return true;
  const runPropertyChange = node.type.schema.marks["runPropertyChange"];
  if (runPropertyChange === undefined) return false;
  let found = false;
  node.descendants((child) => {
    if (found) return false;
    const mark = runPropertyChange.isInSet(child.marks);
    if (mark && expectRunPropertyChangeMarkAttrs(mark).changes.length > 0)
      found = true;
    return !found;
  });
  return found;
};

/** Advance the list counters past a paragraph and return the marker they give it. */
export function paragraphListMarker(
  node: PMNode,
  options: Pick<FlowConversionOptions, "listCounterStreams">,
): ParagraphListMarker {
  // A paragraph that holds only its section mark is not counted.
  if (expectParagraphAttrs(node)._instructionContinues) return null;
  if (paragraphHoldsOnlySectionMark(node)) return null;
  return advanceVisibleListMarker(
    expectParagraphAttrs(node),
    options.listCounterStreams,
  ).marker;
}

/**
 * The font of the paragraph mark. The block's default font is that of its
 * body runs, which the mark's own properties do not format.
 */
const paragraphMarkFont = (
  pmAttrs: PMParagraphAttrs,
  attrs: ParagraphAttrs,
  { styleResolver, theme, fontAlternates }: CounterFreeFlowConversionOptions,
): NonNullable<ParagraphAttrs["paragraphMarkFont"]> => {
  const mark = resolveParagraphMarkFormatting(pmAttrs, styleResolver);
  const fontSize =
    mark?.fontSize === undefined ? attrs.defaultFontSize : mark.fontSize / 2;
  const markFamily = mark?.fontFamily
    ? resolveWesternThemeFont(mark.fontFamily, theme)
    : undefined;
  const fontFamily = markFamily ?? attrs.defaultFontFamily;
  const alternateFontFamily = markFamily
    ? getFontAlternate(markFamily, fontAlternates)
    : attrs.defaultAlternateFontFamily;
  return {
    ...(fontSize === undefined ? {} : { fontSize }),
    ...(fontFamily === undefined ? {} : { fontFamily }),
    ...(alternateFontFamily ? { alternateFontFamily } : {}),
  };
};

/**
 * Convert a paragraph node given the marker the list counters give it. The
 * options carry no counter state, so the marker is the only input that
 * depends on the paragraphs before it.
 */
export function convertParagraphWithListMarker(
  node: PMNode,
  startPos: number,
  options: CounterFreeFlowConversionOptions,
  listMarker: ParagraphListMarker,
  flowBreaks?: FlowBreakRunProjection[],
): ParagraphBlock {
  const pmAttrs = expectParagraphAttrs(node);
  const runs = paragraphToRuns(node, startPos, options, flowBreaks);
  const attrs = paragraphAttrsWithListMarker(pmAttrs, listMarker, {
    theme: options.theme,
    fontAlternates: options.fontAlternates,
    defaultTabStopTwips: options.defaultTabStopTwips,
    doNotUseHTMLParagraphAutoSpacing:
      options.doNotUseHTMLParagraphAutoSpacing === true,
    noExtraLineSpacing: options.noExtraLineSpacing === true,
    paragraphMarkFormatting: () =>
      resolveParagraphMarkFormatting(pmAttrs, options.styleResolver),
  });
  // A paragraph that holds only its section mark shows no number, not even
  // the one its list rendering states.
  if (paragraphHoldsOnlySectionMark(node)) delete attrs.listMarker;
  if (options.numberingTabIgnoresIndent && attrs.listMarker !== undefined) {
    attrs.listNumberingTabIgnoresIndent = true;
  }
  if (holdsFormattingRevision(node, pmAttrs)) attrs.formattingRevision = true;
  if (options.defaultFont !== undefined) {
    attrs.defaultFontFamily ??= options.defaultFont;
  }
  const defaultFonts = options.styles?.docDefaults?.rPr?.fontFamily;
  const defaultEastAsiaFont = defaultFonts
    ? resolveEastAsiaThemeFont(defaultFonts, options.theme)
    : undefined;
  if (defaultEastAsiaFont !== undefined) {
    attrs.defaultEastAsiaFontFamily = defaultEastAsiaFont;
  }
  if (options.defaultSize !== undefined) {
    attrs.defaultFontSize ??= options.defaultSize;
  }
  if (options.lineBreakRules) {
    attrs.lineBreakRules = options.lineBreakRules;
  }
  if (options.justificationCompatibility) {
    attrs.justificationCompatibility = options.justificationCompatibility;
  }
  if (options.automaticHyphenation) {
    attrs.automaticHyphenation = options.automaticHyphenation;
  }
  attrs.paragraphMarkFont = paragraphMarkFont(pmAttrs, attrs, options);
  if (
    runs.every(
      (run) =>
        (options.storyKind === "headerFooter" && isAnchoredImageRun(run)) ||
        (run.kind === "text" && run.text.trim().length === 0),
    )
  ) {
    const hasDirectParagraphFormatting =
      pmAttrs._originalFormatting &&
      Object.entries(pmAttrs._originalFormatting).some(
        ([key, value]) =>
          key !== "runProperties" && value !== undefined && value !== null,
      );
    if (hasDirectParagraphFormatting) {
      attrs.hasDirectParagraphFormatting = true;
    }
    const directParagraphMarkFormatting =
      pmAttrs._originalFormatting?.runProperties;
    if (
      directParagraphMarkFormatting &&
      Object.values(directParagraphMarkFormatting).some(
        (value) => value !== undefined && value !== null,
      )
    ) {
      attrs.hasDirectParagraphMarkFormatting = true;
    }
  }
  const detachedWatermarkHost =
    runs.length === 0 && expectDetachedWatermarkHostAttr(node.attrs);
  const isFullyHiddenParagraph =
    !detachedWatermarkHost &&
    pmAttrs._sectionProperties === undefined &&
    (runs.length === 0 || hasOnlyHiddenRuns(runs)) &&
    (resolveParagraphMarkFormatting(pmAttrs, options.styleResolver)?.hidden ??
      pmAttrs.defaultTextFormatting?.hidden) === true;
  if (isFullyHiddenParagraph && attrs.listMarker !== undefined) {
    attrs.listMarkerHidden = true;
  }
  if (isFullyHiddenParagraph) {
    attrs.suppressEmptyParagraphHeight = true;
    attrs.collapsedHiddenMark = true;
    delete attrs.spacing;
    delete attrs.borders;
    delete attrs.shading;
    delete attrs.pageBreakBefore;
    // A reference to a vanishing mark follows the next displayed paragraph.
    attrs.keepNext = true;
    delete attrs.keepLines;
  }
  if (detachedWatermarkHost) {
    attrs.suppressEmptyParagraphHeight = false;
  }
  if (
    runs.length === 0 &&
    pmAttrs._pageBreakCarrier === true &&
    !hasVisibleParagraphPayload(attrs)
  ) {
    attrs.suppressEmptyParagraphHeight = true;
  }

  const bookmarkNames = pmAttrs.bookmarks?.map((b) => b.name) ?? [];
  node.descendants((child) => {
    if (child.type.name !== "bookmarkBoundary") return true;
    const marker = expectBookmarkBoundaryAttrs(child);
    if (marker.type === "start") bookmarkNames.push(marker.name);
    return false;
  });

  const block: ParagraphBlock = {
    kind: "paragraph",
    id: nextBlockId(),
    runs,
    attrs,
    ...(pmAttrs.paraId ? { paraId: pmAttrs.paraId } : {}),
    ...(bookmarkNames && bookmarkNames.length > 0
      ? { bookmarks: bookmarkNames }
      : {}),
    pmStart: startPos,
    pmEnd: startPos + node.nodeSize,
  };
  const frame = pmAttrs._originalFormatting?.frame;
  if (
    frame !== undefined &&
    frame.dropCap !== "drop" &&
    frame.dropCap !== "margin"
  ) {
    setParagraphFrame(block, {
      ...(frame.width !== undefined
        ? { width: twipsToPixels(frame.width) }
        : {}),
      ...(frame.height !== undefined
        ? { height: twipsToPixels(frame.height) }
        : {}),
      ...(frame.hSpace !== undefined
        ? { hSpace: twipsToPixels(frame.hSpace) }
        : {}),
      ...(frame.vSpace !== undefined
        ? { vSpace: twipsToPixels(frame.vSpace) }
        : {}),
      ...(frame.hAnchor !== undefined ? { hAnchor: frame.hAnchor } : {}),
      ...(frame.vAnchor !== undefined ? { vAnchor: frame.vAnchor } : {}),
      ...(frame.x !== undefined ? { x: twipsToPixels(frame.x) } : {}),
      ...(frame.y !== undefined ? { y: twipsToPixels(frame.y) } : {}),
      ...(frame.xAlign !== undefined ? { xAlign: frame.xAlign } : {}),
      ...(frame.yAlign !== undefined ? { yAlign: frame.yAlign } : {}),
      ...(frame.wrap !== undefined ? { wrap: frame.wrap } : {}),
    });
  }
  node.descendants((child) => {
    if (child.type.name !== "textBoxAnchor") {
      return true;
    }
    options.textBoxAnchorBlockIds.set(
      expectTextBoxAnchorAttrs(child).anchorId,
      block.id,
    );
    return false;
  });
  return block;
}
