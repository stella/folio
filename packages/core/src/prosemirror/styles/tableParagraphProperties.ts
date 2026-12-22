import type { DeclaredChild } from "../../docx/containerChildren.gen";
import type { ParagraphFormatting } from "../../types/document";
import type { DeepReadonly, OwnRecord } from "../../types/documentModel";

type StyleChild = Exclude<
  DeclaredChild<"paragraph-properties">,
  "rPr" | "sectPr"
>;
type Field = keyof ParagraphFormatting & string;

// CT_PPrGeneral. Captured XML and style metadata belong to the style alone.
const properties = {
  pStyle: "reference",
  keepNext: ["keepNext"],
  keepLines: ["keepLines"],
  pageBreakBefore: ["pageBreakBefore"],
  framePr: ["frame"],
  widowControl: ["widowControl"],
  // Numbering and outline readers operate on the model without table context.
  numPr: { context: "numPr" },
  suppressLineNumbers: ["suppressLineNumbers"],
  pBdr: ["borders"],
  shd: ["shading"],
  tabs: ["tabs"],
  suppressAutoHyphens: ["suppressAutoHyphens"],
  kinsoku: ["kinsoku"],
  wordWrap: "capture",
  overflowPunct: ["overflowPunctuation"],
  topLinePunct: "capture",
  autoSpaceDE: ["autoSpaceDE"],
  autoSpaceDN: ["autoSpaceDN"],
  bidi: ["bidi"],
  adjustRightInd: "capture",
  snapToGrid: ["snapToGrid"],
  spacing: [
    "spaceBefore",
    "spaceAfter",
    "lineSpacing",
    "lineSpacingRule",
    "beforeAutospacing",
    "afterAutospacing",
  ],
  ind: ["indentLeft", "indentRight", "indentFirstLine", "hangingIndent"],
  contextualSpacing: ["contextualSpacing"],
  mirrorIndents: "capture",
  suppressOverlap: "capture",
  jc: ["alignment"],
  textDirection: "capture",
  textAlignment: "capture",
  textboxTightWrap: "capture",
  outlineLvl: { context: "outlineLevel" },
  divId: "capture",
  cnfStyle: "capture",
  pPrChange: "revision",
} as const satisfies Record<
  StyleChild,
  readonly Field[] | { context: Field } | "capture" | "reference" | "revision"
>;

type Disposition = (typeof properties)[StyleChild];
type Projected = Extract<Disposition, readonly Field[]>[number];
type ContextField = Extract<Disposition, { context: Field }>["context"];
type Metadata =
  | "styleId"
  | "preserved"
  | "spacingExplicit"
  | "spacingPreservedAttributes"
  | "indentPreservedAttributes"
  | "numPrFromStyle"
  | "numberingStyleIndentOverrides"
  | "numberingChangeXml"
  | "numberingInsertionXml"
  | "runProperties"
  | "runInWithNext";
// A new model field must have a disposition above or be metadata.
type ProjectedFields<Key extends Projected> = Pick<ParagraphFormatting, Key>;
type Overlay = ProjectedFields<Exclude<Field, Metadata | ContextField>>;
export type TableParagraphOverlay = DeepReadonly<Overlay>;

const fields = Object.values(properties).flatMap<Projected>((value) =>
  typeof value === "string" || "context" in value ? [] : value,
);

export function extractTableParagraphOverlay(
  pPr: DeepReadonly<ParagraphFormatting> | undefined,
): TableParagraphOverlay | undefined {
  if (!pPr) return undefined;
  const overlay: OwnRecord<Overlay> = {};
  const copy = <Key extends Projected>(key: Key) => {
    const value = pPr[key];
    if (value !== undefined) overlay[key] = value;
  };
  for (const key of fields) copy(key);
  return Object.keys(overlay).length === 0 ? undefined : overlay;
}

// Alignment is meaningful only together with the document's compatibility
// rule. Spacing-only callers need no information about that rule.
export type CellParagraphOverlay = TableParagraphOverlay &
  (
    | { alignment?: never; alignmentPrecedence?: never }
    | {
        alignment: NonNullable<Overlay["alignment"]>;
        alignmentPrecedence: "paragraph" | "tableOverDefaultLeft";
      }
  );

export function cellParagraphOverlay(
  overlay: TableParagraphOverlay | undefined,
  override: boolean,
): CellParagraphOverlay | undefined {
  if (!overlay) return undefined;
  const { alignment, ...rest } = overlay;
  if (alignment === undefined) return rest;
  return {
    ...rest,
    alignment,
    alignmentPrecedence: override ? "paragraph" : "tableOverDefaultLeft",
  };
}
