/**
 * Which `w:pPr` fields the editor carries as an EFFECTIVE value, and therefore
 * needs a resolved companion to save correctly.
 *
 * `toProseDoc` seeds a paragraph's formatting attrs with the value the style
 * cascade resolves to, because that is what the editor renders with. A save
 * must write only what the paragraph states itself: an inherited value written
 * back as direct `w:pPr` outranks the style it was read from, and a later edit
 * to that style stops reaching the paragraph. `TableCellAttrs._resolvedBorders`
 * is the same device for the same reason.
 */

import type { ParagraphFormatting, RecordField } from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import {
  type MergedParagraphFormatting,
  paragraphIndentGroups,
} from "../utils/paragraphFormattingMerge";
import type { ParagraphAttrs } from "./schema/nodes";

/**
 * How each `w:pPr` field reaches the saved model from paragraph attrs.
 *
 * - `style-resolved-attr`: the named attr holds the effective value, so the
 *   write-back filters it against `ParagraphAttrs._resolvedFormatting`.
 * - `direct-provenance`: the field has its own provenance channel and reader
 *   (`alignmentFromStyle`, `spacingFromDocDefaults`, `numPrFromStyle`, …).
 * - `derived`: not authored; recomputed from another field on load and save.
 * - `original-only`: no editor attr writes it back; it survives through
 *   `ParagraphAttrs._originalFormatting`.
 */
export type ParagraphFieldWriteBack =
  | { kind: "style-resolved-attr"; attr: keyof ParagraphAttrs }
  | { kind: "direct-provenance" }
  | { kind: "derived" }
  | { kind: "original-only" };

/**
 * Total over `ParagraphFormatting`, so a new `w:pPr` field cannot land without
 * a decision about how a save tells its authored value from its inherited one.
 */
export const PARAGRAPH_FORMATTING_WRITE_BACK: {
  readonly alignment: {
    readonly kind: "direct-provenance";
  };
  readonly bidi: {
    readonly kind: "style-resolved-attr";
    readonly attr: "direction";
  };
  readonly kinsoku: {
    readonly kind: "style-resolved-attr";
    readonly attr: "kinsoku";
  };
  readonly autoSpaceDE: {
    readonly kind: "style-resolved-attr";
    readonly attr: "autoSpaceDE";
  };
  readonly autoSpaceDN: {
    readonly kind: "style-resolved-attr";
    readonly attr: "autoSpaceDN";
  };
  readonly overflowPunctuation: {
    readonly kind: "style-resolved-attr";
    readonly attr: "overflowPunctuation";
  };
  readonly spaceBefore: {
    readonly kind: "direct-provenance";
  };
  readonly spaceAfter: {
    readonly kind: "direct-provenance";
  };
  readonly lineSpacing: {
    readonly kind: "direct-provenance";
  };
  readonly lineSpacingRule: {
    readonly kind: "direct-provenance";
  };
  readonly snapToGrid: {
    readonly kind: "style-resolved-attr";
    readonly attr: "snapToGrid";
  };
  readonly beforeAutospacing: {
    readonly kind: "direct-provenance";
  };
  readonly afterAutospacing: {
    readonly kind: "direct-provenance";
  };
  readonly spacingExplicit: {
    readonly kind: "derived";
  };
  // The `w:spacing` and `w:ind` attributes the model has no field for. They
  // are bytes the author wrote, not values a command sets, so they ride
  // `_originalFormatting` exactly as `preserved` does — the remainder follows
  // the record, and a record the editor creates has none.
  readonly spacingPreservedAttributes: {
    readonly kind: "original-only";
  };
  readonly indentLeft: {
    readonly kind: "style-resolved-attr";
    readonly attr: "indentLeft";
  };
  readonly indentRight: {
    readonly kind: "style-resolved-attr";
    readonly attr: "indentRight";
  };
  readonly indentFirstLine: {
    readonly kind: "style-resolved-attr";
    readonly attr: "indentFirstLine";
  };
  // Reads as the sign of `indentFirstLine`; its node-spec default is `false`
  // rather than `null`, so the attr carries no absent state of its own.
  readonly hangingIndent: {
    readonly kind: "direct-provenance";
  };
  readonly indentPreservedAttributes: {
    readonly kind: "original-only";
  };
  // `borders`, `shading` and `tabs` need no entry of their own: their
  // remainder is a field of the record the attr carries whole, so it travels
  // with the value the command sets rather than beside it.
  readonly borders: {
    readonly kind: "style-resolved-attr";
    readonly attr: "borders";
  };
  readonly shading: {
    readonly kind: "style-resolved-attr";
    readonly attr: "shading";
  };
  readonly tabs: {
    readonly kind: "style-resolved-attr";
    readonly attr: "tabs";
  };
  readonly keepNext: {
    readonly kind: "style-resolved-attr";
    readonly attr: "keepNext";
  };
  readonly keepLines: {
    readonly kind: "style-resolved-attr";
    readonly attr: "keepLines";
  };
  readonly widowControl: {
    readonly kind: "style-resolved-attr";
    readonly attr: "widowControl";
  };
  readonly pageBreakBefore: {
    readonly kind: "style-resolved-attr";
    readonly attr: "pageBreakBefore";
  };
  readonly contextualSpacing: {
    readonly kind: "style-resolved-attr";
    readonly attr: "contextualSpacing";
  };
  readonly numPr: {
    readonly kind: "direct-provenance";
  };
  readonly numPrFromStyle: {
    readonly kind: "derived";
  };
  readonly numberingStyleIndentOverrides: {
    readonly kind: "derived";
  };
  // A historical `w:numberingChange` snapshot, carried as markup. No editor
  // attr states it, so it survives through `_originalFormatting` like the
  // other captured-markup fields.
  readonly numberingChangeXml: {
    readonly kind: "original-only";
  };
  // The `w:ins` record attached to numbering properties has the same ownership:
  // it is revision metadata, not an editable paragraph-formatting value.
  readonly numberingInsertionXml: {
    readonly kind: "original-only";
  };
  readonly outlineLevel: {
    readonly kind: "style-resolved-attr";
    readonly attr: "outlineLevel";
  };
  readonly styleId: {
    readonly kind: "direct-provenance";
  };
  readonly frame: {
    readonly kind: "original-only";
  };
  // `w:suppressLineNumbers` reaches layout through the resolved style, not
  // through a paragraph attr, so no command can state it and there is nothing
  // for a save to read back. Give it an attr and it becomes
  // `style-resolved-attr` like the toggles above.
  readonly suppressLineNumbers: {
    readonly kind: "original-only";
  };
  readonly suppressAutoHyphens: {
    readonly kind: "style-resolved-attr";
    readonly attr: "suppressAutoHyphens";
  };
  readonly runProperties: {
    readonly kind: "original-only";
  };
  // `<w:specVanish/>` on the paragraph mark, not a `w:pPr` child, but the attr
  // carries the style-resolved value the same way the toggles above do.
  readonly runInWithNext: {
    readonly kind: "style-resolved-attr";
    readonly attr: "runInWithNext";
  };
  // The `w:pPr` children folio does not model, as bytes. No editor attr states
  // them, and none should: they are markup the author wrote, not a value a
  // command sets. They ride `_originalFormatting` and go back where the
  // element they were read from goes.
  readonly preserved: {
    readonly kind: "original-only";
  };
} = {
  alignment: { kind: "direct-provenance" },
  bidi: { kind: "style-resolved-attr", attr: "direction" },
  kinsoku: { kind: "style-resolved-attr", attr: "kinsoku" },
  autoSpaceDE: { kind: "style-resolved-attr", attr: "autoSpaceDE" },
  autoSpaceDN: { kind: "style-resolved-attr", attr: "autoSpaceDN" },
  overflowPunctuation: {
    kind: "style-resolved-attr",
    attr: "overflowPunctuation",
  },
  spaceBefore: { kind: "direct-provenance" },
  spaceAfter: { kind: "direct-provenance" },
  lineSpacing: { kind: "direct-provenance" },
  lineSpacingRule: { kind: "direct-provenance" },
  snapToGrid: { kind: "style-resolved-attr", attr: "snapToGrid" },
  beforeAutospacing: { kind: "direct-provenance" },
  afterAutospacing: { kind: "direct-provenance" },
  spacingExplicit: { kind: "derived" },
  // The `w:spacing` and `w:ind` attributes the model has no field for. They
  // are bytes the author wrote, not values a command sets, so they ride
  // `_originalFormatting` exactly as `preserved` does — the remainder follows
  // the record, and a record the editor creates has none.
  spacingPreservedAttributes: { kind: "original-only" },
  indentLeft: { kind: "style-resolved-attr", attr: "indentLeft" },
  indentRight: { kind: "style-resolved-attr", attr: "indentRight" },
  indentFirstLine: { kind: "style-resolved-attr", attr: "indentFirstLine" },
  // Reads as the sign of `indentFirstLine`; its node-spec default is `false`
  // rather than `null`, so the attr carries no absent state of its own.
  hangingIndent: { kind: "direct-provenance" },
  indentPreservedAttributes: { kind: "original-only" },
  // `borders`, `shading` and `tabs` need no entry of their own: their
  // remainder is a field of the record the attr carries whole, so it travels
  // with the value the command sets rather than beside it.
  borders: { kind: "style-resolved-attr", attr: "borders" },
  shading: { kind: "style-resolved-attr", attr: "shading" },
  tabs: { kind: "style-resolved-attr", attr: "tabs" },
  keepNext: { kind: "style-resolved-attr", attr: "keepNext" },
  keepLines: { kind: "style-resolved-attr", attr: "keepLines" },
  widowControl: { kind: "style-resolved-attr", attr: "widowControl" },
  pageBreakBefore: { kind: "style-resolved-attr", attr: "pageBreakBefore" },
  contextualSpacing: { kind: "style-resolved-attr", attr: "contextualSpacing" },
  numPr: { kind: "direct-provenance" },
  numPrFromStyle: { kind: "derived" },
  numberingStyleIndentOverrides: { kind: "derived" },
  // A historical `w:numberingChange` snapshot, carried as markup. No editor
  // attr states it, so it survives through `_originalFormatting` like the
  // other captured-markup fields.
  numberingChangeXml: { kind: "original-only" },
  // The `w:ins` record attached to numbering properties has the same ownership:
  // it is revision metadata, not an editable paragraph-formatting value.
  numberingInsertionXml: { kind: "original-only" },
  outlineLevel: { kind: "style-resolved-attr", attr: "outlineLevel" },
  styleId: { kind: "direct-provenance" },
  frame: { kind: "original-only" },
  // `w:suppressLineNumbers` reaches layout through the resolved style, not
  // through a paragraph attr, so no command can state it and there is nothing
  // for a save to read back. Give it an attr and it becomes
  // `style-resolved-attr` like the toggles above.
  suppressLineNumbers: { kind: "original-only" },
  suppressAutoHyphens: {
    kind: "style-resolved-attr",
    attr: "suppressAutoHyphens",
  },
  runProperties: { kind: "original-only" },
  // `<w:specVanish/>` on the paragraph mark, not a `w:pPr` child, but the attr
  // carries the style-resolved value the same way the toggles above do.
  runInWithNext: { kind: "style-resolved-attr", attr: "runInWithNext" },
  // The `w:pPr` children folio does not model, as bytes. No editor attr states
  // them, and none should: they are markup the author wrote, not a value a
  // command sets. They ride `_originalFormatting` and go back where the
  // element they were read from goes.
  preserved: { kind: "original-only" },
} as const satisfies Record<
  RecordField<ParagraphFormatting>,
  ParagraphFieldWriteBack
>;

export type StyleResolvedParagraphField = {
  [
    Field in keyof typeof PARAGRAPH_FORMATTING_WRITE_BACK
  ]: (typeof PARAGRAPH_FORMATTING_WRITE_BACK)[Field] extends {
    kind: "style-resolved-attr";
  }
    ? Field
    : never;
}[keyof typeof PARAGRAPH_FORMATTING_WRITE_BACK];

export const STYLE_RESOLVED_PARAGRAPH_FIELDS = Object.keys(
  PARAGRAPH_FORMATTING_WRITE_BACK,
).filter(
  (field) =>
    PARAGRAPH_FORMATTING_WRITE_BACK[
      field as keyof typeof PARAGRAPH_FORMATTING_WRITE_BACK
    ].kind === "style-resolved-attr",
) as StyleResolvedParagraphField[];

/**
 * The part of a resolved style cascade a save needs to keep out of direct
 * `w:pPr`. Narrowed to the governed fields so an ordinary paragraph, whose
 * cascade supplies only spacing, stores nothing at all.
 */
export const styleResolvedParagraphFormatting = (
  resolved: DeepReadonly<ParagraphFormatting> | undefined,
): DeepReadonly<ParagraphFormatting> | undefined => {
  if (!resolved) {
    return undefined;
  }
  const governed: MergedParagraphFormatting = {};
  let found = false;
  for (const field of STYLE_RESOLVED_PARAGRAPH_FIELDS) {
    const value = resolved[field];
    if (value === undefined) {
      continue;
    }
    Reflect.set(governed, field, value);
    found = true;
  }
  // First-line distance and its hanging interpretation travel as one value.
  // List removal must restore the style's interpretation, not a default.
  if (
    resolved.indentFirstLine !== undefined &&
    resolved.hangingIndent !== undefined
  ) {
    governed.hangingIndent = resolved.hangingIndent;
  }
  const overrides = resolved.numberingStyleIndentOverrides;
  const groups = paragraphIndentGroups(resolved);
  // Keep the binding tier only when it changes the effect of a resolved indent.
  if (
    overrides &&
    ((!overrides.left && groups.left) ||
      (!overrides.firstLine && groups.firstLine))
  ) {
    governed.numberingStyleIndentOverrides = overrides;
    found = true;
  }
  return found ? governed : undefined;
};
