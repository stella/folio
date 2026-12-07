import {
  mergeParagraphNumbering,
  resolveParagraphNumbering,
} from "@stll/docx-core/model";

import type { FlowBlock, ParagraphBlock } from "./types";

/** The list a paragraph belongs to: its stated `w:numPr` over its style's (§17.3.1.19). */
const effectiveNumbering = (block: ParagraphBlock) =>
  resolveParagraphNumbering(
    mergeParagraphNumbering(block.attrs?.numPrFromStyle, block.attrs?.numPr),
  );

export const continuesNumberedSequence = (
  previous: FlowBlock | undefined,
  current: FlowBlock,
): boolean => {
  if (previous?.kind !== "paragraph" || current.kind !== "paragraph") {
    return false;
  }
  const previousNumbering = effectiveNumbering(previous);
  const currentNumbering = effectiveNumbering(current);
  return (
    previousNumbering.kind === "reference" &&
    currentNumbering.kind === "reference" &&
    previousNumbering.numId === currentNumbering.numId &&
    previousNumbering.ilvl === currentNumbering.ilvl
  );
};

export const continuesTabbedParagraphSequence = (
  previous: FlowBlock | undefined,
  current: FlowBlock,
): boolean => {
  if (previous?.kind !== "paragraph" || current.kind !== "paragraph") {
    return false;
  }
  if (
    !previous.attrs?.styleId ||
    previous.attrs.styleId !== current.attrs?.styleId
  ) {
    return false;
  }
  if (
    !previous.runs.some((run) => run.kind === "tab") ||
    !current.runs.some((run) => run.kind === "tab")
  ) {
    return false;
  }
  const previousIndent = previous.attrs.indent;
  const currentIndent = current.attrs.indent;
  if (
    previousIndent?.left !== currentIndent?.left ||
    previousIndent?.right !== currentIndent?.right ||
    previousIndent?.firstLine !== currentIndent?.firstLine ||
    previousIndent?.hanging !== currentIndent?.hanging
  ) {
    return false;
  }
  const previousTabs = previous.attrs.tabs ?? [];
  const currentTabs = current.attrs.tabs ?? [];
  return (
    previousTabs.length === currentTabs.length &&
    previousTabs.every((tab, index) => {
      const currentTab = currentTabs[index];
      if (!currentTab) {
        return false;
      }
      return (
        tab.val === currentTab.val &&
        tab.pos === currentTab.pos &&
        tab.leader === currentTab.leader
      );
    })
  );
};
