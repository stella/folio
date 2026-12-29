/**
 * Lays out blocks whose spacing `resolveEffectiveParagraphSpacingTree`
 * resolved, with the measures taken of them.
 */

import { panic } from "better-result";

import { paragraphBorderAdvances } from "../utils/paragraphGrouping";
import {
  type NotedLayout,
  reflowFootnoteColumns,
} from "./footnoteColumnReflow";
import { footnoteReservationHeights } from "./footnoteContinuation";
import { layoutImage } from "./imageLayout";
import {
  computeKeepNextChains,
  hasPageBreakBefore,
  joinKeepNextChains,
  keepNextTailLineCount,
  planKeepNextGroup,
} from "./keep-together";
import type { KeepNextChain, KeptTableOptions } from "./keep-together";
import {
  projectedFootnoteReserveGrowth,
  RENDERED_BREAK_REFLOW_TOLERANCE_LINES,
} from "./layoutFlowShared";
import { measuredLineAdvance } from "./lineFlow";
import { isInColumn } from "./measure/tablePageEnds";
import { pageStartSourcesOf } from "./measure/textBoxClearancePages";
import {
  annotateNoteAreas,
  continuesNoteArea,
  createNoteAreaContinuation,
  planEndnoteColumns,
} from "./noteAreaFlow";
import { createPaginator } from "./paginator";
import type { FlowRegion, FootnoteReserve } from "./paginator";
import { layoutParagraph } from "./paragraphLayout";
import {
  getParagraphSpacingBefore,
  type ResolvedFlowBlock,
  resolveParagraphGap,
} from "./paragraphSpacing";
import {
  INITIAL_RENDERED_BREAK_STATE,
  PAGE_ADVANCE,
  reconcileAfterBlock,
  reconcileBreakBeforeBlock,
  recordReflowBoundary,
} from "./renderedBreakReconciliation";
import { normalizeSectionBreakType } from "./section-breaks";
import {
  balancedParagraphSectionHeight,
  collectSectionConfigs,
  CONTINUE_PAGE_NUMBERING,
  DEFAULT_COLUMNS,
  handleSectionBreak,
} from "./sectionLayout";
import type { SectionLayoutConfig } from "./sectionLayout";
import { applySectionVerticalAlignment } from "./sectionVerticalAlignment";
import { addedFootnoteHeight, tableKeepNextExtents } from "./tableKeepNext";
import type {
  TableKeepNextExtent,
  TableKeepNextExtents,
} from "./tableKeepNext";
import { layoutFloatingTable, layoutTable } from "./tableLayout";
import { layoutTextBox } from "./textBoxLayout";
import type {
  FlowBlock,
  ImageMeasure,
  Layout,
  LayoutOptions,
  Measure,
  PageMargins,
  ParagraphMeasure,
  SectionBreakBlock,
  TableBlock,
  TableMeasure,
  TextBoxMeasure,
} from "./types";

/**
 * Layout a document: convert blocks + measures into pages with positioned fragments.
 *
 * A reference discovered after the first column has already been placed can shrink the
 * shared body band below earlier-column fragments. Retry those documents with the observed
 * reservations as page floors so every column participates in the same footnote geometry.
 */
export function layoutResolvedDocument(
  blocks: ResolvedFlowBlock[],
  measures: Measure[],
  options: LayoutOptions,
): Layout {
  const initial = layoutDocumentPass(blocks, measures, options);
  const layout = options.footnoteHeightById
    ? reflowFootnoteColumns({
        initial,
        ...(options.footnoteReservedHeights
          ? { initialReserveFloors: options.footnoteReservedHeights }
          : {}),
        runLayout: (reserveFloors) =>
          layoutDocumentPass(blocks, measures, {
            ...options,
            footnoteReservedHeights: reserveFloors,
          }),
      })
    : initial.layout;

  return annotateNoteAreas(
    applySectionVerticalAlignment(layout, options.sectionVerticalAlignments),
    blocks,
    measures,
    options.noteAreas,
  );
}

function layoutDocumentPass(
  blocks: ResolvedFlowBlock[],
  measures: Measure[],
  options: LayoutOptions,
): NotedLayout {
  // Validate input
  if (blocks.length !== measures.length) {
    panic(
      `layoutDocument: expected one measure per block (blocks=${blocks.length}, measures=${measures.length})`,
    );
  }

  // Set up options with defaults
  const pageSize = options.pageSize;
  const baseMargins: PageMargins = {
    top: options.margins.top,
    right: options.margins.right,
    bottom: options.margins.bottom,
    left: options.margins.left,
  };
  if (options.margins.header !== undefined) {
    baseMargins.header = options.margins.header;
  }
  if (options.margins.footer !== undefined) {
    baseMargins.footer = options.margins.footer;
  }

  // Use document margins directly for WYSIWYG fidelity
  // Word uses fixed margins from the document - body content always starts at marginTop
  // If header content extends below marginTop, it overlaps (this matches Word behavior)

  const margins = { ...baseMargins };
  const finalPageSize = options.finalPageSize ?? pageSize;
  const finalMargins = options.finalMargins ?? margins;

  // Calculate content width
  const contentWidth = pageSize.w - margins.left - margins.right;
  if (contentWidth <= 0) {
    panic("layoutDocument: page size and margins yield no content area");
  }

  const bodyConfig: SectionLayoutConfig = {
    pageSize,
    margins,
    pageNumbering: options.pageNumbering ?? CONTINUE_PAGE_NUMBERING,
  };
  if (options.columns !== undefined) {
    bodyConfig.columns = options.columns;
  }
  const finalConfig: SectionLayoutConfig = {
    pageSize: finalPageSize,
    margins: finalMargins,
    pageNumbering: options.finalPageNumbering ?? bodyConfig.pageNumbering,
  };
  const finalColumns = options.finalColumns ?? options.columns;
  if (finalColumns !== undefined) {
    finalConfig.columns = finalColumns;
  }
  const { configs: sectionConfigs, breakIndices } = collectSectionConfigs(
    blocks,
    bodyConfig,
    finalConfig,
  );
  const sectionBreakTypes = breakIndices.map(
    (index) => (blocks[index] as SectionBreakBlock).type,
  );
  const initialConfig = sectionConfigs.at(0) ?? bodyConfig;

  // Create paginator with first section's columns
  const paginator = createPaginator({
    pageSize: initialConfig.pageSize,
    margins: initialConfig.margins,
    ...(options.mirrorMargins === true ? { mirrorMargins: true } : {}),
    ...(options.firstPageMargins !== undefined
      ? { firstPageMargins: options.firstPageMargins }
      : {}),
    ...(options.sectionEvenPageMargins !== undefined
      ? { sectionEvenPageMargins: options.sectionEvenPageMargins }
      : {}),
    ...(options.sectionFirstPageMargins !== undefined
      ? { sectionFirstPageMargins: options.sectionFirstPageMargins }
      : {}),
    columns: initialConfig.columns ?? DEFAULT_COLUMNS,
    pageNumbering: initialConfig.pageNumbering,
    ...(options.footnoteReservedHeights !== undefined
      ? { footnoteReservedHeights: options.footnoteReservedHeights }
      : {}),
    ...(options.footnoteCarriedHeights !== undefined
      ? { footnoteCarriedHeights: options.footnoteCarriedHeights }
      : {}),
    ...(options.footnoteSeparator !== undefined
      ? { footnoteSeparator: options.footnoteSeparator }
      : {}),
    ...(options.sectionHeaderFooterRefs !== undefined
      ? { sectionHeaderFooterRefs: options.sectionHeaderFooterRefs }
      : {}),
  });

  // Pre-compute keepNext chains for pagination decisions
  const keepNextChains = computeKeepNextChains(blocks);
  const joinedKeepNextChains = joinKeepNextChains(blocks, keepNextChains);
  // The joined chain being laid out, once a region was found to hold it.
  let heldJoinedChain: KeepNextChain | undefined;
  const joinedChainByMember = new Map<number, KeepNextChain>();
  for (const chain of joinedKeepNextChains.values()) {
    for (const member of chain.memberIndices) {
      joinedChainByMember.set(member, chain);
    }
  }
  const keepNextChainByMember = new Map<number, KeepNextChain>();
  const keepNextAnchors = new Set<number>();
  for (const chain of keepNextChains.values()) {
    keepNextAnchors.add(chain.anchorIndex);
    for (const member of chain.memberIndices) {
      keepNextChainByMember.set(member, chain);
    }
  }
  const splitNearestKeptMember = options.keepNextOverflow === "split-nearest";
  const blocksById = new Map<string, FlowBlock>();
  for (const block of blocks) {
    blocksById.set(String(block.id), block);
  }

  // Process each block, tracking section break index with a counter (O(1) per break)
  let sectionIdx = 0;
  // Section page geometry for resolving page/margin-pinned topAndBottom bands.
  // The measure pass (extractFloatingZones) uses the section config, not the
  // page's possibly-different first-page margins, so layout must too or the
  // reserved band and painted box desync. eigenpal #694.
  let activeSectionMarginTop = initialConfig.margins.top;
  let activeSectionPageHeight = initialConfig.pageSize.h;
  let activeSectionMarginBottom = initialConfig.margins.bottom;
  const noteHeightsForActiveSection = () =>
    options.footnoteHeightById && options.footnoteContinuation
      ? footnoteReservationHeights(
          options.footnoteHeightById,
          activeSectionPageHeight -
            activeSectionMarginTop -
            activeSectionMarginBottom,
        )
      : options.footnoteHeightById;
  // What of each note must fit below its reference for the line to keep its
  // page, never more than the note reserves there.
  const noteHeadsForActiveSection = () => {
    const authored = options.footnoteContinuation
      ? options.footnoteHeadHeightById
      : undefined;
    if (!authored || !footnoteHeightById) return undefined;
    const heads = new Map<number, number>();
    for (const [id, reserved] of footnoteHeightById) {
      heads.set(id, Math.min(reserved, authored.get(id) ?? reserved));
    }
    return heads;
  };
  let footnoteHeightById = noteHeightsForActiveSection();
  let footnoteHeadHeightById = noteHeadsForActiveSection();
  let renderedBreakState = INITIAL_RENDERED_BREAK_STATE;
  const noteAreaContinuation = createNoteAreaContinuation(
    options.noteAreas,
    paginator,
  );
  let noteColumns: ReturnType<typeof planEndnoteColumns> = undefined;
  const extentsByTable = new Map<TableBlock, TableKeepNextExtents>();
  const extentsOf = (
    block: TableBlock,
    tableMeasure: TableMeasure,
  ): TableKeepNextExtents => {
    const known = extentsByTable.get(block);
    if (known) {
      return known;
    }
    const extents = tableKeepNextExtents(
      block,
      tableMeasure,
      footnoteHeightById,
    );
    extentsByTable.set(block, extents);
    return extents;
  };
  type PriceGroupOptions = {
    chain: KeepNextChain;
    fromIndex: number;
    suppressSpaceBefore: boolean;
    limit?: number;
  };
  // Price a group where the block at `fromIndex` would start.
  const priceGroup = ({
    chain,
    fromIndex,
    suppressSpaceBefore,
    limit,
  }: PriceGroupOptions) => {
    const block = blocks[fromIndex];
    const state = paginator.getCurrentState();
    const room = paginator.getAvailableHeight();
    let lead = 0;
    if (!paginator.isAtFreshColumnRegion() && !suppressSpaceBefore) {
      lead =
        block?.kind === "paragraph"
          ? resolveParagraphGap({
              before: getParagraphSpacingBefore(block),
              adjacent: block.attrs?.spacing?.adjacent,
              after: state.trailingSpacing,
            })
          : state.trailingSpacing;
    }
    /** Counts notes onto a region, each once, and prices what they add. */
    const tallyNotes = (
      region: FootnoteReserve,
      placed: readonly number[] | undefined,
    ) => {
      const counted = new Set(placed);
      let height = 0;
      const heightWith = (ids: readonly number[]): number =>
        height +
        addedFootnoteHeight({ ids, placed: counted, footnoteHeightById });
      return {
        /** Growth with the notes counted so far and `ids`, each named once. */
        growth: (ids: readonly number[] = []): number =>
          projectedFootnoteReserveGrowth(
            region,
            heightWith(ids),
            paginator.footnoteSeparatorHeight,
          ),
        count: (ids: readonly number[]): void => {
          height = heightWith(ids);
          for (const id of ids) counted.add(id);
        },
      };
    };
    const tallyHere = () => tallyNotes(state, state.page.footnoteIds);
    // The notes of the group's tables, and what they add to either region.
    const notesHere = tallyHere();
    const notesByTable: { above: number; ids: readonly number[] }[] = [];
    // Where the group could go on whole instead: the next column or page, and
    // the next page for what columns starting below the page top cannot hold.
    const followingRegion = (region: FlowRegion) => {
      const tally = () => tallyNotes(region, region.footnoteIds);
      return {
        tally,
        notes: tally(),
        holds: (height: number, noteGrowth: number): boolean =>
          height + noteGrowth <= region.height - region.trailingSpacing,
      };
    };
    const next = followingRegion(paginator.getNextFlowRegion());
    const nextPageRegion = paginator.getNextPageRegion();
    const nextPage = nextPageRegion && followingRegion(nextPageRegion);
    const following = nextPage ? [next, nextPage] : [next];
    // A table at the end of the group gives it what the table itself keeps
    // together at its start, the chain its first rows form or its header group,
    // when this region or a following one holds that; otherwise that breaks,
    // and only the table's opening counts.
    const tableHeight = ({
      block: table,
      measure: tableMeasure,
      role,
      above,
    }: KeptTableOptions): number => {
      const { whole, openingChain, headerGroup, opening } = extentsOf(
        table,
        tableMeasure,
      );
      const growthAbove = notesHere.growth();
      const heightHere = (extent: TableKeepNextExtent): number =>
        extent.height + notesHere.growth(extent.footnoteIds) - growthAbove;
      const regionHolds = (extent: TableKeepNextExtent): boolean =>
        above + heightHere(extent) <= room ||
        following.some(({ notes, holds }) =>
          holds(
            above - lead - growthAbove + extent.height,
            notes.growth(extent.footnoteIds),
          ),
        );
      let extent = whole;
      if (role === "end") {
        const starts = [
          openingChain,
          options.tableHeaderGroupStart === "keep-together"
            ? headerGroup(state.rawContentBottom - state.topMargin)
            : undefined,
          opening,
        ]
          .filter((start) => start !== undefined)
          .toSorted((a, b) => b.height - a.height);
        extent = starts.find(regionHolds) ?? opening;
      }
      const height = heightHere(extent);
      const { footnoteIds } = extent;
      notesHere.count(footnoteIds);
      for (const { notes } of following) notes.count(footnoteIds);
      notesByTable.push({ above, ids: footnoteIds });
      return height;
    };
    const plan = planKeepNextGroup({
      chain,
      fromIndex,
      blocks,
      measures,
      lead,
      room,
      limit: limit ?? Math.max(room, state.contentBottom - state.topMargin),
      tableHeight,
    });
    const heightAboveTail = plan.height - plan.heightFromTail;
    const notesAboveTail = tallyHere();
    const notesFromTail = next.tally();
    for (const { above, ids } of notesByTable) {
      (above < heightAboveTail ? notesAboveTail : notesFromTail).count(ids);
    }
    const groupGrowth = notesHere.growth();
    return {
      plan,
      room,
      nextRegionHolds: next.holds(
        plan.height - lead - groupGrowth,
        next.notes.growth(),
      ),
      nextPageHolds:
        nextPage?.holds(
          plan.height - lead - groupGrowth,
          nextPage.notes.growth(),
        ) === true,
      // Whether it holds the last lines of `lastSplittableMember` and the
      // group after them.
      nextRegionHoldsTail:
        plan.lastSplittableMember >= 0 &&
        next.holds(
          plan.heightFromTail - groupGrowth + notesAboveTail.growth(),
          notesFromTail.growth(),
        ),
    };
  };
  for (let i = 0; i < blocks.length; i++) {
    if (
      options.noteAreas &&
      options.columnBalancing !== "natural" &&
      (i === 0 || blocks[i - 1]?.kind === "sectionBreak")
    ) {
      noteColumns = planEndnoteColumns({
        blocks,
        measures,
        startIndex: i,
        endIndex: breakIndices[sectionIdx] ?? blocks.length,
        columns: sectionConfigs[sectionIdx]?.columns,
        noteAreas: options.noteAreas,
        paginator,
      });
    }
    if (
      noteColumns &&
      (i === noteColumns.separatorIndex || i === noteColumns.noteStart)
    ) {
      const { page, columns, noteStart, noteHeight } = noteColumns;
      if (page === paginator.getCurrentState()) {
        paginator.updateColumns(columns);
        if (i === noteStart)
          page.contentBottom = Math.min(
            page.contentBottom,
            page.cursorY + noteHeight,
          );
      }
    }
    const block = blocks[i]!; // SAFETY: i < blocks.length
    const measure = measures[i]!; // SAFETY: measures.length === blocks.length (validated above)
    if (noteAreaContinuation !== undefined) {
      paginator.setPageTopContinuation(
        continuesNoteArea(options.noteAreas, block)
          ? noteAreaContinuation
          : undefined,
      );
    }

    const firstLine =
      measure.kind === "paragraph" ? measure.lines.at(0) : undefined;
    const firstLineAdvance = firstLine ? measuredLineAdvance(firstLine) : 0;
    const page = paginator.getCurrentState().page;
    const availableHeight = paginator.getAvailableHeight();
    const renderedBreakNeedsSnap =
      measure.kind === "paragraph" &&
      (availableHeight < measure.totalHeight ||
        (firstLine !== undefined &&
          firstLineAdvance > 0 &&
          (availableHeight <=
            firstLineAdvance * RENDERED_BREAK_REFLOW_TOLERANCE_LINES ||
            // Note reservation can leave less than a line of spare space
            // even when the paragraph fits. Preserve the cached boundary.
            ((page.footnoteReservedHeight ?? 0) > 0 &&
              availableHeight - measure.totalHeight < firstLine.lineHeight))));
    const hasExplicitPageBreak =
      block.kind === "pageBreak" || hasPageBreakBefore(block);
    const breakDecision = reconcileBreakBeforeBlock({
      state: renderedBreakState,
      block,
      previousBlock: blocks[i - 1],
      page,
      blocksById,
      hasExplicitPageBreak,
      renderedBreakNeedsSnap,
    });
    if (block.kind !== "pageBreak") {
      if (breakDecision.pageAdvance === PAGE_ADVANCE.PHYSICAL) {
        // w:pageBreakBefore puts the paragraph at the top of a page. A page
        // that holds nothing yet but zero-height carriers (such as the mark
        // of a paragraph that ended in a page break) already satisfies that,
        // so the paragraph starts there instead of leaving it blank.
        const pageBreakBefore = hasPageBreakBefore(block);
        paginator.forcePageBreak({
          coalesceBlankPage: pageBreakBefore,
          dropsLeadingSpacing:
            pageBreakBefore && options.paragraphStartBreakSpacing === "drop",
        });
      } else if (breakDecision.pageAdvance === PAGE_ADVANCE.COALESCED) {
        paginator.coalescePageBreak();
      }
    }
    renderedBreakState = breakDecision.state;
    // An earlier pass established that this block moved off the page of a box
    // or away from a table. Keep that boundary when laying out the new measure.
    const pageStartSources = pageStartSourcesOf(measure);
    if (pageStartSources !== undefined) {
      const { page: sourcePage, columnIndex } = paginator.getCurrentState();
      const sources = sourcePage.fragments.filter(({ blockId }) =>
        pageStartSources.includes(blockId),
      );
      if (sources.some(({ kind }) => kind === "textBox")) {
        paginator.forcePageBreak({ dropsLeadingSpacing: true });
      } else if (
        sources.some(
          (fragment) =>
            fragment.kind === "table" && isInColumn(fragment, columnIndex),
        )
      ) {
        paginator.forceColumnBreak();
      }
      if (paginator.getCurrentState().page !== sourcePage) {
        renderedBreakState = recordReflowBoundary(renderedBreakState, true);
      }
    }

    // `w:keepNext` (§17.3.1.15): price the group from this member where it
    // would start. A group that does not fit moves from its first member,
    // unless (compatibility mode 15) a member may give its last lines to the
    // next page instead.
    const joinedChain = joinedKeepNextChains.get(i);
    if (joinedChain) {
      const pricing = {
        chain: joinedChain,
        fromIndex: i,
        suppressSpaceBefore: breakDecision.suppressSpaceBefore,
        limit: Number.POSITIVE_INFINITY,
      };
      const { plan, room, nextRegionHolds, nextPageHolds } =
        priceGroup(pricing);
      heldJoinedChain = plan.height <= room ? joinedChain : undefined;
      if (
        !heldJoinedChain &&
        (nextRegionHolds || nextPageHolds) &&
        !(splitNearestKeptMember && plan.lastSplittableMember >= 0) &&
        !paginator.isAtFlowRegionTop()
      ) {
        const pageBeforeChain = paginator.getCurrentState().page.number;
        if (nextRegionHolds) {
          paginator.forceColumnBreak();
          // Priced where the last column ended, a paragraph that may break
          // counted only its opening; in a column it stays whole.
          const moved = priceGroup(pricing);
          if (
            moved.plan.height > moved.room &&
            moved.nextPageHolds &&
            !(splitNearestKeptMember && moved.plan.lastSplittableMember >= 0)
          ) {
            paginator.advanceToNextPage();
          }
        } else {
          paginator.advanceToNextPage();
        }
        heldJoinedChain = joinedChain;
        if (paginator.getCurrentState().page.number > pageBeforeChain) {
          renderedBreakState = recordReflowBoundary(renderedBreakState, true);
        }
      }
    }
    const keptChain = keepNextChainByMember.get(i);
    let keepNextTailLines = 0;
    if (
      keptChain &&
      block.kind === "paragraph" &&
      (keptChain.startIndex === i || splitNearestKeptMember)
    ) {
      const pricing = {
        chain: keptChain,
        fromIndex: i,
        suppressSpaceBefore: breakDecision.suppressSpaceBefore,
      };
      let group = priceGroup(pricing);
      if (
        keptChain.startIndex === i &&
        group.plan.height > group.room &&
        !(splitNearestKeptMember && group.plan.lastSplittableMember >= 0)
      ) {
        const pageBeforeChainLayout = paginator.getCurrentState().page.number;
        paginator.ensureFits(group.plan.height);
        group = priceGroup(pricing);
        if (
          group.plan.height > group.room &&
          group.nextPageHolds &&
          !(splitNearestKeptMember && group.plan.lastSplittableMember >= 0)
        ) {
          // Priced where the last column ended, a paragraph that may break
          // counted only its opening. Here it stays whole, and the group is
          // too tall for columns starting mid-page.
          paginator.advanceToNextPage();
          group = priceGroup(pricing);
        }
        if (paginator.getCurrentState().page.number > pageBeforeChainLayout) {
          // The chain moved as one unit across the cached boundary. A rendered
          // marker immediately after it describes the page Folio just opened.
          renderedBreakState = recordReflowBoundary(renderedBreakState, true);
        }
      }
      if (splitNearestKeptMember) {
        // Tied tables join this chain to more of the document. The last lines
        // go to the next page with all of that when the page holds it, and
        // with what this chain alone ties to them otherwise.
        const joined = joinedChainByMember.get(i);
        const joinedGroup = joined
          ? priceGroup({
              chain: joined,
              fromIndex: i,
              suppressSpaceBefore: breakDecision.suppressSpaceBefore,
              limit: group.room + paginator.getNextFlowRegion().height,
            })
          : undefined;
        const { plan, room } = joinedGroup?.nextRegionHoldsTail
          ? joinedGroup
          : group;
        keepNextTailLines = keepNextTailLineCount(block, i, plan, room);
      }
    }

    const pageBeforeBlockLayout = paginator.getCurrentState().page.number;
    const stateBeforeBlockLayout = paginator.getCurrentState();
    const suppressDocumentStartAutomaticSpaceBefore =
      i === 0 &&
      block.kind === "paragraph" &&
      block.attrs?.automaticSpacing?.before === true &&
      stateBeforeBlockLayout.page.number === 1 &&
      stateBeforeBlockLayout.topMargin === initialConfig.margins.top &&
      stateBeforeBlockLayout.cursorY === stateBeforeBlockLayout.topMargin;
    switch (block.kind) {
      case "paragraph":
        layoutParagraph({
          borders: paragraphBorderAdvances(blocks, i),
          block,
          measure: measure as ParagraphMeasure,
          paginator,
          contentWidth: paginator.columnWidth,
          footnoteHeightById,
          footnoteHeadHeightById,
          keepNextTailLines,
          suppressTopSpacing: options.suppressTopSpacing === true,
          suppressSpaceBefore:
            breakDecision.suppressSpaceBefore ||
            suppressDocumentStartAutomaticSpaceBefore,
        });
        break;

      case "table":
        if (block.floating) {
          layoutFloatingTable({
            block,
            measure: measure as TableMeasure,
            paginator,
            footnoteHeightById,
            headerGroupStart: options.tableHeaderGroupStart,
            startsWithBlockAbove: false,
          });
        } else {
          layoutTable({
            block,
            measure: measure as TableMeasure,
            paginator,
            footnoteHeightById,
            headerGroupStart: options.tableHeaderGroupStart,
            startsWithBlockAbove:
              keepNextAnchors.has(i) ||
              (heldJoinedChain !== undefined &&
                i > heldJoinedChain.startIndex &&
                (i <= heldJoinedChain.endIndex ||
                  i === heldJoinedChain.anchorIndex)),
          });
        }
        break;

      case "image":
        layoutImage(block, measure as ImageMeasure, paginator);
        break;

      case "textBox":
        layoutTextBox(block, measure as TextBoxMeasure, {
          paginator,
          sectionMarginTop: activeSectionMarginTop,
          sectionPageHeight: activeSectionPageHeight,
          sectionMarginBottom: activeSectionMarginBottom,
        });
        break;

      case "pageBreak":
        if (breakDecision.pageAdvance === PAGE_ADVANCE.PHYSICAL) {
          // A break inside the flow drops the next page's leading spacing; one
          // that starts its paragraph follows w:pageBreakBefore.
          paginator.forcePageBreak({
            dropsLeadingSpacing:
              block.startsParagraph !== true ||
              options.paragraphStartBreakSpacing === "drop",
          });
        } else if (breakDecision.pageAdvance === PAGE_ADVANCE.COALESCED) {
          paginator.coalescePageBreak();
        }
        break;

      case "columnBreak":
        paginator.forceColumnBreak();
        break;

      case "sectionBreak": {
        const nextSectionConfig =
          sectionConfigs[sectionIdx + 1] ?? initialConfig;
        const nextType = normalizeSectionBreakType(
          sectionBreakTypes[sectionIdx],
        );
        handleSectionBreak(
          block,
          paginator,
          nextSectionConfig,
          nextType,
          sectionIdx + 1,
        );
        const nextColumns = nextSectionConfig.columns;
        const nextBreakIndex = breakIndices[sectionIdx + 1] ?? blocks.length;
        const nextBreak = blocks[nextBreakIndex];
        const sectionEndsContinuously =
          nextBreakIndex === blocks.length ||
          (nextBreak?.kind === "sectionBreak" &&
            nextBreak.type === "continuous");
        if (
          nextColumns &&
          sectionEndsContinuously &&
          options.columnBalancing !== "natural"
        ) {
          const state = paginator.getCurrentState();
          const balancedHeight = balancedParagraphSectionHeight({
            blocks,
            measures,
            startIndex: i + 1,
            endIndex: nextBreakIndex,
            incomingSpacing: state.trailingSpacing,
            columnCount: nextColumns.count,
            availableHeight: paginator.getAvailableHeight(),
          });
          if (balancedHeight !== undefined) {
            state.contentBottom = Math.min(
              state.contentBottom,
              state.cursorY + balancedHeight,
            );
          }
        }
        activeSectionMarginTop = nextSectionConfig.margins.top;
        activeSectionPageHeight = nextSectionConfig.pageSize.h;
        activeSectionMarginBottom = nextSectionConfig.margins.bottom;
        footnoteHeightById = noteHeightsForActiveSection();
        footnoteHeadHeightById = noteHeadsForActiveSection();
        sectionIdx++;
        break;
      }
      default:
        break;
    }

    renderedBreakState = reconcileAfterBlock({
      state: renderedBreakState,
      block,
      pageNumberBefore: pageBeforeBlockLayout,
      pageNumberAfter: paginator.getCurrentState().page.number,
      previousPage: paginator.states[pageBeforeBlockLayout - 1]?.page,
    });
  }

  paginator.setPageTopContinuation(undefined);

  // Ensure at least one page exists
  if (paginator.states.length === 0) {
    paginator.getCurrentState();
  }

  for (
    let added = 0;
    added < (options.footnoteContinuation?.trailingPages ?? 0);
    added += 1
  ) {
    paginator.forcePageBreak();
  }

  return {
    layout: {
      pageSize,
      pages: paginator.pages,
      ...(options.columns !== undefined ? { columns: options.columns } : {}),
      ...(options.pageGap !== undefined ? { pageGap: options.pageGap } : {}),
    },
    noteDemands: new Map(
      paginator.states.map(({ page, footnoteDemandHeight }) => [
        page.number,
        footnoteDemandHeight,
      ]),
    ),
  };
}
