import { panic } from "better-result";

import type {
  EditorMode,
  SelectionPlacement,
} from "../packages/core/src/__tests__/editorHarness";
import { CANONICAL_RULE } from "../packages/core/src/types/canonicalCapabilities";
import type { HarnessRefusalRow } from "./canonical-refusal-rows";

type RefusalCase = {
  shape: string;
  operation: string;
  placement: SelectionPlacement;
  mode: EditorMode;
};

export const canonicalRefusalCaseId = ({
  shape,
  operation,
  placement,
  mode,
}: RefusalCase) => `${shape} › ${operation} @ ${placement} [${mode}]`;

// The fixture source/heading collector assertion binds this applicability set.
export const TOC_HEADING_SHAPES = [
  "style-numbered-headings",
  "outline-level-numbered",
] as const;

/**
 * A `w:sectPrChange` stands inside the `w:sectPr` it changes (CT_SectPr,
 * ECMA-376 Part 1, §17.13.5.32), so nothing records that a section break is
 * gone, and suggesting its removal is refused.
 */
const REMOVED_SECTION_BREAK = {
  id: "suggested-section-break-removal",
  rule: CANONICAL_RULE.revisionContentShape,
  message: "No revision records a removed section break.",
} as const satisfies HarnessRefusalRow;

/** Every declared case has an explicit expectation, including supported cases with no rows. */
export const canonicalConformanceRefusalRows = ({
  shape,
  operation,
  mode,
}: RefusalCase): readonly HarnessRefusalRow[] =>
  // The one shape whose focused paragraph ends a section.
  shape === "sections" &&
  operation === "command:removeSectionBreak" &&
  mode === "suggesting"
    ? [REMOVED_SECTION_BREAK]
    : [];

/** Build the total case table from declarations, never from observed controller errors. */
export const declareCanonicalRefusalCases = (cases: readonly RefusalCase[]) => {
  const rows = new Map<string, readonly HarnessRefusalRow[]>();
  for (const key of cases) {
    const id = canonicalRefusalCaseId(key);
    if (rows.has(id)) panic(`Duplicate canonical refusal case: ${id}`);
    rows.set(id, canonicalConformanceRefusalRows(key));
  }
  return rows;
};
