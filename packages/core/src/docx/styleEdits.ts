import type { Style } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import {
  paragraphNumberingFromSlots,
  type ParagraphNumberingOverride,
  paragraphNumberingSlots,
} from "./numberingReference";

/** Compare like-shaped records cheaply, ignoring key order when hosts rebuilt them. */
export const definitionDiffers = (before: unknown, after: unknown) =>
  JSON.stringify(before) !== JSON.stringify(after) &&
  canonicalJson(before) !== canonicalJson(after);

type Edit<T> = {
  own: T | undefined;
  before: T | undefined;
  after: T | undefined;
};

/**
 * The model exposes resolved values. Only their differences are edits to the
 * source tier. Absence means inherit: clear a local declaration, never invent
 * an off value for a property supplied by an ancestor. Explicit false and
 * numbering cancellation are declarations like any other.
 */
function editedFields<T extends object>({
  own,
  before,
  after,
}: Edit<T>): Partial<T> | undefined {
  if (!definitionDiffers(before, after)) return own;
  if (!after) return undefined;
  if (!before) return { ...after };
  const result: Partial<T> = {};
  for (const key in own) {
    if (!definitionDiffers(before[key], after[key])) result[key] = own[key];
  }
  for (const key in after) {
    if (after[key] !== undefined && definitionDiffers(before[key], after[key]))
      result[key] = after[key];
  }
  return Object.keys(result).length ? result : undefined;
}

function field<T, K extends keyof T>({ own, before, after }: Edit<T>, key: K) {
  return { own: own?.[key], before: before?.[key], after: after?.[key] };
}

const slots = (value: ParagraphNumberingOverride | undefined) =>
  value && paragraphNumberingSlots(value);
const editedNumbering = ({
  own,
  before,
  after,
}: Edit<ParagraphNumberingOverride>) => {
  const stated = editedFields({
    own: slots(own),
    before: slots(before),
    after: slots(after),
  });
  return stated && paragraphNumberingFromSlots(stated);
};

const editedRun = (edit: Edit<NonNullable<Style["rPr"]>>) => {
  const run = editedFields(edit);
  if (!run || run === edit.own) return run;
  if (run.fontFamily) run.fontFamily = editedFields(field(edit, "fontFamily"));
  return run;
};

type Conditional = NonNullable<Style["tblStylePr"]>[number];
type Properties = Pick<Style, "pPr" | "rPr" | "tblPr" | "trPr" | "tcPr">;
function editedProperties<T extends Properties>(
  edit: Edit<Properties> & { after: T },
): T {
  const paragraph = field(edit, "pPr");
  const pPr = editedFields(paragraph);
  if (pPr && pPr !== paragraph.own) {
    if (pPr.borders) pPr.borders = editedFields(field(paragraph, "borders"));
    if (pPr.frame) pPr.frame = editedFields(field(paragraph, "frame"));
    if (pPr.runProperties)
      pPr.runProperties = editedRun(field(paragraph, "runProperties"));
    if (pPr.numPr) pPr.numPr = editedNumbering(field(paragraph, "numPr"));
    if (pPr.tabs) {
      const prior = paragraph.before?.tabs;
      pPr.tabs = pPr.tabs.filter(
        (stop) =>
          paragraph.own?.tabs?.some(
            (local) => local.position === stop.position,
          ) ||
          definitionDiffers(
            prior?.find((old) => old.position === stop.position),
            stop,
          ),
      );
    }
  }
  const table = field(edit, "tblPr");
  const tblPr = editedFields(table);
  if (tblPr && tblPr !== table.own) {
    const borders = editedFields(field(table, "borders"));
    const margins = editedFields(field(table, "cellMargins"));
    if (borders) tblPr.borders = borders;
    else delete tblPr.borders;
    if (margins) tblPr.cellMargins = margins;
    else delete tblPr.cellMargins;
  }
  const cell = field(edit, "tcPr");
  const tcPr = editedFields(cell);
  if (tcPr && tcPr !== cell.own) {
    const borders = editedFields(field(cell, "borders"));
    const margins = editedFields(field(cell, "margins"));
    if (borders) tcPr.borders = borders;
    else delete tcPr.borders;
    if (margins) tcPr.margins = margins;
    else delete tcPr.margins;
  }
  const result = { ...edit.after };
  const rPr = editedRun(field(edit, "rPr"));
  const trPr = editedFields(field(edit, "trPr"));
  if (pPr) result.pPr = pPr;
  else delete result.pPr;
  if (rPr) result.rPr = rPr;
  else delete result.rPr;
  if (tblPr) result.tblPr = tblPr;
  else delete result.tblPr;
  if (trPr) result.trPr = trPr;
  else delete result.trPr;
  if (tcPr) result.tcPr = tcPr;
  else delete result.tcPr;
  return result;
}

const editedConditions = ({ own, before, after }: Edit<Conditional[]>) => {
  if (!definitionDiffers(before, after)) return own;
  return after?.flatMap((condition) => {
    const source = own?.find((item) => item.type === condition.type);
    const original = before?.find((item) => item.type === condition.type);
    if (!definitionDiffers(original, condition)) return source ? [source] : [];
    return [
      editedProperties({ own: source, before: original, after: condition }),
    ];
  });
};

export const editedStyle = (edit: {
  own: Style;
  before: Style;
  after: Style;
}): Style => {
  const result = editedProperties(edit);
  const conditions = editedConditions(field(edit, "tblStylePr"));
  if (conditions) result.tblStylePr = conditions;
  else delete result.tblStylePr;
  return result;
};
