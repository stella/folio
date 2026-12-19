/**
 * The page every body block is measured and laid out on.
 *
 * Each section states its own sheet, margins and columns, and a header or
 * footer taller than its margin moves the body on the pages that show it. The
 * editor and the headless layout both start from this one answer, so a
 * document paginates the same in either.
 */

import { bodyMarginsClearHeaderFooter } from "../layout-bridge/convert/headerFooterBodyClearance";
import { getColumns } from "../layout-bridge/sectionColumns";
import type { SectionLayoutConfig } from "../layout-engine";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import {
  type ResolvedFlowBlock,
  resolveEffectiveParagraphSpacingTree,
} from "../layout-engine/paragraphSpacing";
import type {
  ColumnLayout,
  FlowBlock,
  HeaderFooterContent,
  Layout,
  LayoutOptions,
  Measure,
  PageHeaderFooterRefs,
  PageMargins,
} from "../layout-engine/types";
import type { SectionProperties } from "../types/document";
import { computePerBlockMeasureInputs } from "./sectionBlockWidths";
import {
  getMargins,
  getPageNumbering,
  getPageSize,
  type GutterSettings,
} from "./sectionGeometry";

type HeaderFooterContentByRId = ReadonlyMap<string, HeaderFooterContent>;

type SectionHeaderFooterClearanceOptions = {
  authoredMargins: PageMargins;
  pageHeight: number;
  sectionHeaderFooterRefs: PageHeaderFooterRefs[] | undefined;
  headerContentByRId: HeaderFooterContentByRId | undefined;
  footerContentByRId: HeaderFooterContentByRId | undefined;
};

function bodyBlocksClearSectionHeaderFooter(
  blocks: FlowBlock[],
  {
    authoredMargins,
    pageHeight,
    sectionHeaderFooterRefs,
    headerContentByRId,
    footerContentByRId,
  }: SectionHeaderFooterClearanceOptions,
): FlowBlock[] {
  if (!sectionHeaderFooterRefs) {
    return blocks;
  }

  let sectionIndex = 0;
  let currentAuthoredMargins = authoredMargins;
  let currentPageHeight = pageHeight;
  let changed = false;
  const nextBlocks = blocks.map((block) => {
    if (block.kind !== "sectionBreak") {
      return block;
    }

    currentAuthoredMargins = block.margins ?? currentAuthoredMargins;
    currentPageHeight = block.pageSize?.h ?? currentPageHeight;
    const refs = sectionHeaderFooterRefs[sectionIndex];
    sectionIndex += 1;
    const effectiveMargins = bodyMarginsClearHeaderFooter({
      authoredMargins: currentAuthoredMargins,
      pageHeight: currentPageHeight,
      preparedHeader: refs?.headerDefault
        ? headerContentByRId?.get(refs.headerDefault)
        : undefined,
      preparedFooter: refs?.footerDefault
        ? footerContentByRId?.get(refs.footerDefault)
        : undefined,
    });
    if (
      effectiveMargins === currentAuthoredMargins &&
      block.margins === currentAuthoredMargins
    ) {
      return block;
    }

    changed = true;
    return { ...block, margins: effectiveMargins };
  });

  return changed ? nextBlocks : blocks;
}

const arePageMarginsEqual = (left: PageMargins, right: PageMargins): boolean =>
  left.top === right.top &&
  left.right === right.right &&
  left.bottom === right.bottom &&
  left.left === right.left &&
  left.header === right.header &&
  left.footer === right.footer;

const mirrorPageMarginsIfNeeded = (
  authoredMargins: PageMargins,
  pageNumber: number,
  mirrorMargins: boolean,
): PageMargins =>
  mirrorMargins && pageNumber % 2 === 0
    ? {
        ...authoredMargins,
        left: authoredMargins.right,
        right: authoredMargins.left,
      }
    : authoredMargins;

/** Records each page's authored margins: its header and footer stand on them. */
export function attachAuthoredMarginsToLayoutPages(
  layout: Layout,
  options: {
    authoredMargins: PageMargins;
    mirrorMargins: boolean;
    sectionPropertiesForMargins: readonly (SectionProperties | undefined)[];
    gutterSettings: GutterSettings | undefined;
  },
): Layout {
  let changed = false;
  const pages = layout.pages.map((page) => {
    const sectionProperties =
      options.sectionPropertiesForMargins[page.sectionIndex ?? 0];
    const authoredMargins = mirrorPageMarginsIfNeeded(
      sectionProperties
        ? getMargins(sectionProperties, options.gutterSettings)
        : options.authoredMargins,
      page.number,
      options.mirrorMargins,
    );
    if (
      page.authoredMargins &&
      arePageMarginsEqual(page.authoredMargins, authoredMargins)
    ) {
      return page;
    }
    changed = true;
    return { ...page, authoredMargins };
  });
  return changed ? { ...layout, pages } : layout;
}

type MeasureBlocksArgs = Parameters<typeof measureBlocks>;

export type BodyPageGeometry = {
  /**
   * The blocks, their spacing resolved and their section breaks carrying the
   * margins the body gets.
   */
  readonly blocks: ResolvedFlowBlock[];
  readonly blockWidths: number[];
  /** Measures the body's blocks, each on the page its section states. */
  readonly measure: (
    blocks: ResolvedFlowBlock[],
    fieldValues: MeasureBlocksArgs[2],
    inputs?: MeasureBlocksArgs[5],
  ) => Measure[];
  readonly layoutOptions: Pick<
    LayoutOptions,
    | "pageSize"
    | "margins"
    | "pageNumbering"
    | "columns"
    | "finalPageSize"
    | "finalMargins"
    | "finalColumns"
    | "finalPageNumbering"
    | "sectionHeaderFooterRefs"
    | "sectionFirstPageMargins"
    | "sectionEvenPageMargins"
  >;
};

type ResolveBodyPageGeometryOptions = {
  blocks: FlowBlock[];
  /** The first section's own page, or the caller's when no section states one. */
  pageSize: LayoutOptions["pageSize"];
  margins: PageMargins;
  columns: ColumnLayout | undefined;
  pageNumbering: ReturnType<typeof getPageNumbering>;
  sections: readonly (SectionProperties | undefined)[];
  finalSection: SectionProperties | undefined;
  settings: GutterSettings | undefined;
  sectionHeaderFooterRefs: PageHeaderFooterRefs[] | undefined;
  /** What the first section's pages show, whichever way the caller found it. */
  header: HeaderFooterContent | undefined;
  footer: HeaderFooterContent | undefined;
  headerContentByRId: HeaderFooterContentByRId | undefined;
  footerContentByRId: HeaderFooterContentByRId | undefined;
};

export const resolveBodyPageGeometry = ({
  blocks: authoredBlocks,
  pageSize,
  margins,
  columns,
  pageNumbering,
  sections,
  finalSection,
  settings,
  sectionHeaderFooterRefs,
  header,
  footer,
  headerContentByRId,
  footerContentByRId,
}: ResolveBodyPageGeometryOptions): BodyPageGeometry => {
  const headerOf = (rId: string | undefined) =>
    rId ? headerContentByRId?.get(rId) : undefined;
  const footerOf = (rId: string | undefined) =>
    rId ? footerContentByRId?.get(rId) : undefined;
  const clearedSectionMargins = (
    index: number,
    stories: { header: string | undefined; footer: string | undefined },
  ): PageMargins => {
    const properties = sections[index];
    return bodyMarginsClearHeaderFooter({
      authoredMargins: properties ? getMargins(properties, settings) : margins,
      pageHeight: (properties ? getPageSize(properties) : pageSize).h,
      preparedHeader: headerOf(stories.header),
      preparedFooter: footerOf(stories.footer),
    });
  };
  const sectionEvenPageMargins = sectionHeaderFooterRefs?.map((refs, index) =>
    refs.evenAndOddHeaders === true
      ? clearedSectionMargins(index, {
          header: refs.headerEven,
          footer: refs.footerEven,
        })
      : undefined,
  );
  // Each section's own `w:titlePg` (§17.10.6) decides whether its first page
  // shows first-page parts, so each section clears its own first-page parts.
  const sectionFirstPageMargins = sectionHeaderFooterRefs?.map((refs, index) =>
    refs.titlePg === true
      ? clearedSectionMargins(index, {
          header: refs.headerFirst,
          footer: refs.footerFirst,
        })
      : undefined,
  );

  const blocks = resolveEffectiveParagraphSpacingTree(
    bodyBlocksClearSectionHeaderFooter(authoredBlocks, {
      authoredMargins: margins,
      pageHeight: pageSize.h,
      sectionHeaderFooterRefs,
      headerContentByRId,
      footerContentByRId,
    }),
  );
  const bodyConfig: SectionLayoutConfig = {
    pageSize,
    margins: bodyMarginsClearHeaderFooter({
      authoredMargins: margins,
      pageHeight: pageSize.h,
      preparedHeader: header,
      preparedFooter: footer,
    }),
    pageNumbering,
    ...(columns === undefined ? {} : { columns }),
  };
  const finalRefs = sectionHeaderFooterRefs?.at(-1);
  const finalColumns = getColumns(finalSection);
  const finalConfig: SectionLayoutConfig =
    finalSection === undefined
      ? bodyConfig
      : {
          pageSize: getPageSize(finalSection),
          margins: bodyMarginsClearHeaderFooter({
            authoredMargins: getMargins(finalSection, settings),
            pageHeight: getPageSize(finalSection).h,
            preparedHeader:
              sectionHeaderFooterRefs === undefined
                ? header
                : headerOf(finalRefs?.headerDefault),
            preparedFooter:
              sectionHeaderFooterRefs === undefined
                ? footer
                : footerOf(finalRefs?.footerDefault),
          }),
          pageNumbering: getPageNumbering(finalSection),
          ...(finalColumns === undefined ? {} : { columns: finalColumns }),
        };
  const perBlock = computePerBlockMeasureInputs({
    blocks,
    bodyConfig,
    finalConfig,
  });
  const measureGeometry = {
    pageWidth: perBlock.pageWidths,
    pageHeight: perBlock.pageHeights,
    marginLeft: perBlock.marginLefts,
    marginRight: perBlock.marginRights,
    marginBottom: perBlock.marginBottoms,
    contentLeft: perBlock.contentLefts,
    physicalPage: {
      pageWidth: perBlock.physicalPageGeometry.pageWidths,
      pageHeight: perBlock.physicalPageGeometry.pageHeights,
      marginTop: perBlock.physicalPageGeometry.marginTops,
      marginLeft: perBlock.physicalPageGeometry.marginLefts,
      marginRight: perBlock.physicalPageGeometry.marginRights,
      marginBottom: perBlock.physicalPageGeometry.marginBottoms,
    },
    columnIndex: perBlock.columnIndices,
    columnCount: perBlock.columnCounts,
    sectionAdvances: perBlock.sectionAdvances,
  };

  return {
    blocks,
    blockWidths: perBlock.widths,
    measure: (measured, fieldValues, inputs) =>
      measureBlocks(
        measured,
        perBlock.widths,
        fieldValues,
        perBlock.marginTops,
        measureGeometry,
        inputs,
      ),
    layoutOptions: {
      pageSize,
      margins: bodyConfig.margins,
      pageNumbering,
      ...(columns === undefined ? {} : { columns }),
      ...(finalSection === undefined
        ? {}
        : {
            finalPageSize: finalConfig.pageSize,
            finalMargins: finalConfig.margins,
            finalColumns: finalConfig.columns ?? { count: 1, gap: 0 },
            finalPageNumbering: finalConfig.pageNumbering,
          }),
      ...(sectionHeaderFooterRefs === undefined
        ? {}
        : { sectionHeaderFooterRefs }),
      ...(sectionFirstPageMargins === undefined
        ? {}
        : { sectionFirstPageMargins }),
      ...(sectionEvenPageMargins === undefined
        ? {}
        : { sectionEvenPageMargins }),
    },
  };
};
