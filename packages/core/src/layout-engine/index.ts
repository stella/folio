/**
 * Layout Engine - Main Entry Point
 *
 * Converts blocks + measures into positioned fragments on pages.
 */

import { panic } from "better-result";

import { paragraphBorderAdvances } from "../utils/paragraphGrouping";
import { reflowFootnoteColumns } from "./footnoteColumnReflow";
import { footnoteReservationHeights } from "./footnoteContinuation";
import { layoutImage } from "./imageLayout";
import {
  computeKeepNextChains,
  hasPageBreakBefore,
  keepNextTailLineCount,
  planKeepNextGroup,
} from "./keep-together";
import type { KeepNextChain } from "./keep-together";
import { RENDERED_BREAK_REFLOW_TOLERANCE_LINES } from "./layoutFlowShared";
import { measuredLineAdvance } from "./lineFlow";
import { textBoxClearancePageSources } from "./measure/textBoxClearancePages";
import {
  annotateNoteAreas,
  continuesNoteArea,
  createNoteAreaContinuation,
} from "./noteAreaFlow";
import { createPaginator } from "./paginator";
import { layoutParagraph } from "./paragraphLayout";
import {
  collapseParagraphSpacing,
  getParagraphSpacingBefore,
  paragraphsShareStyle,
  resolveEffectiveParagraphSpacingTree,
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
import { layoutFloatingTable, layoutTable } from "./tableLayout";
import { tableKeepNextOpeningHeight } from "./tableRowBreak";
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
  TableMeasure,
  TextBoxBlock,
  TextBoxMeasure,
} from "./types";

export * from "./types";
export { createPaginator } from "./paginator";
export type { PageState, PaginatorOptions, Paginator } from "./paginator";
export {
  computeKeepNextChains,
  planKeepNextGroup,
  hasKeepLines,
  hasPageBreakBefore,
} from "./keep-together";
export type {
  KeepNextChain,
  KeepNextGroupInput,
  KeepNextGroupPlan,
} from "./keep-together";
export { resolveSectionHeaderFooterRefs } from "./headerFooterRefs";
export {
  scheduleSectionBreak,
  applyPendingToActive,
  createInitialSectionState,
  getEffectiveMargins,
  getEffectivePageSize,
  getEffectiveColumns,
} from "./section-breaks";
export type { SectionState, BreakDecision } from "./section-breaks";
export {
  assertExhaustiveFlowBlock,
  findPageIndexContainingPmPos,
} from "./pmPageIndex";
export { collectSectionConfigs } from "./sectionLayout";
export type { SectionLayoutConfig } from "./sectionLayout";
export { getHeaderRowsHeight } from "./tableLayout";

/**
 * Apply contextual spacing suppression (OOXML §17.3.1.9).
 *
 * Contextual spacing applies independently to each paragraph: suppress the
 * current paragraph's spaceAfter when it opts in, and the next paragraph's
 * spaceBefore when it opts in, provided both paragraphs share a style. Two
 * absent style ids both refer to the document's default paragraph style.
 *
 * This mutates the block attrs in-place before layout runs.
 */
export function applyContextualSpacing(blocks: FlowBlock[]): void {
  for (let i = 0; i < blocks.length - 1; i++) {
    const curr = blocks[i]!; // SAFETY: i < blocks.length - 1
    const next = blocks[i + 1]!; // SAFETY: i + 1 < blocks.length

    if (curr.kind !== "paragraph" || next.kind !== "paragraph") {
      continue;
    }

    const currAttrs = curr.attrs;
    const nextAttrs = next.attrs;

    if (!paragraphsShareStyle(curr, next)) {
      continue;
    }
    if (currAttrs?.contextualSpacing && currAttrs.spacing) {
      currAttrs.spacing = { ...currAttrs.spacing, after: 0 };
    }
    if (nextAttrs?.contextualSpacing && nextAttrs.spacing) {
      nextAttrs.spacing = { ...nextAttrs.spacing, before: 0 };
    }
  }

  // Recurse into nested block containers (table cells and text boxes) so
  // contextual spacing is suppressed there too — measure, pagination, and the
  // painter all read the (mutated) paragraph spacing, so they stay consistent.
  // eigenpal/docx-editor#699.
  for (const block of blocks) {
    if (block.kind === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          applyContextualSpacing(cell.blocks);
        }
      }
    } else if (block.kind === "textBox") {
      applyContextualSpacing(block.content);
    }
  }
}

/**
 * Layout a document: convert blocks + measures into pages with positioned fragments.
 *
 * A reference discovered after the first column has already been placed can shrink the
 * shared body band below earlier-column fragments. Retry those documents with the observed
 * reservations as page floors so every column participates in the same footnote geometry.
 */
export function layoutDocument(
  blocks: FlowBlock[],
  measures: Measure[],
  options: LayoutOptions,
): Layout {
  const initialLayout = layoutDocumentPass(blocks, measures, options);
  const layout = options.footnoteHeightById
    ? reflowFootnoteColumns({
        initialLayout,
        ...(options.footnoteReservedHeights
          ? { initialReserveFloors: options.footnoteReservedHeights }
          : {}),
        runLayout: (reserveFloors) =>
          layoutDocumentPass(blocks, measures, {
            ...options,
            footnoteReservedHeights: reserveFloors,
          }),
      })
    : initialLayout;

  return annotateNoteAreas(
    applySectionVerticalAlignment(layout, options.sectionVerticalAlignments),
    blocks,
    measures,
    options.noteAreas,
  );
}

function layoutDocumentPass(
  blocks: FlowBlock[],
  measures: Measure[],
  options: LayoutOptions,
): Layout {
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

  // Resolve contextual and automatic-list spacing without mutating the input
  // flow tree. Re-resolution is idempotent for pipeline-prepared blocks.
  blocks = resolveEffectiveParagraphSpacingTree(blocks);

  // Pre-compute keepNext chains for pagination decisions
  const keepNextChains = computeKeepNextChains(blocks);
  const keepNextChainByMember = new Map<number, KeepNextChain>();
  for (const chain of keepNextChains.values()) {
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
  for (let i = 0; i < blocks.length; i++) {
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
    // The first pass established that the clearance pushed this paragraph
    // off the box's page. Keep that boundary when laying out the new measure.
    const clearanceSources = textBoxClearancePageSources(measure);
    if (
      clearanceSources !== undefined &&
      paginator
        .getCurrentState()
        .page.fragments.some(
          (fragment) =>
            fragment.kind === "textBox" &&
            clearanceSources.includes(fragment.blockId),
        )
    ) {
      paginator.forcePageBreak({ dropsLeadingSpacing: true });
      renderedBreakState = recordReflowBoundary(renderedBreakState, true);
    }

    // `w:keepNext` (§17.3.1.15): price the group from this member where it
    // would start. A group that does not fit moves from its first member,
    // unless (compatibility mode 15) a member may give its last lines to the
    // next page instead.
    const keptChain = keepNextChainByMember.get(i);
    let keepNextTailLines = 0;
    if (
      keptChain &&
      block.kind === "paragraph" &&
      (keptChain.startIndex === i || splitNearestKeptMember)
    ) {
      const priceGroup = () => {
        const state = paginator.getCurrentState();
        const room = paginator.getAvailableHeight();
        const lead =
          paginator.isAtFreshColumnRegion() || breakDecision.suppressSpaceBefore
            ? 0
            : collapseParagraphSpacing({
                before: getParagraphSpacingBefore(block),
                after: state.trailingSpacing,
              });
        const plan = planKeepNextGroup({
          chain: keptChain,
          fromIndex: i,
          blocks,
          measures,
          lead,
          room,
          limit: Math.max(room, state.contentBottom - state.topMargin),
          tableOpeningHeight: tableKeepNextOpeningHeight,
        });
        return { plan, room };
      };
      let group = priceGroup();
      if (
        keptChain.startIndex === i &&
        group.plan.height > group.room &&
        !(splitNearestKeptMember && group.plan.lastSplittableMember >= 0)
      ) {
        const pageBeforeChainLayout = paginator.getCurrentState().page.number;
        paginator.ensureFits(group.plan.height);
        if (paginator.getCurrentState().page.number > pageBeforeChainLayout) {
          // The chain moved as one unit across the cached boundary. A rendered
          // marker immediately after it describes the page Folio just opened.
          renderedBreakState = recordReflowBoundary(renderedBreakState, true);
        }
        group = priceGroup();
      }
      if (splitNearestKeptMember) {
        keepNextTailLines = keepNextTailLineCount(
          block,
          i,
          group.plan,
          group.room,
        );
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
          suppressSpaceBefore:
            breakDecision.suppressSpaceBefore ||
            suppressDocumentStartAutomaticSpaceBefore,
        });
        break;

      case "table":
        if (block.floating) {
          layoutFloatingTable(block, measure as TableMeasure, paginator);
        } else {
          layoutTable({
            block,
            measure: measure as TableMeasure,
            paginator,
            footnoteHeightById,
            headerGroupStart: options.tableHeaderGroupStart,
          });
        }
        break;

      case "image":
        layoutImage(block, measure as ImageMeasure, paginator);
        break;

      case "textBox":
        layoutTextBox(block as TextBoxBlock, measure as TextBoxMeasure, {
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
          block as SectionBreakBlock,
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
    pageSize,
    pages: paginator.pages,
    ...(options.columns !== undefined ? { columns: options.columns } : {}),
    ...(options.pageGap !== undefined ? { pageGap: options.pageGap } : {}),
  };
}
