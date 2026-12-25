/**
 * Shared mark utility functions
 *
 * setMark, removeMark, isMarkActive, getMarkAttr, marksToTextFormatting,
 * textFormattingToMarks, clearFormatting
 */

import { toggleMark } from "prosemirror-commands";
import type { Attrs, Mark, MarkType, Schema } from "prosemirror-model";
import type { Command, EditorState, Transaction } from "prosemirror-state";

import { readThemeColor } from "@stll/docx-core/model";
import type { FormattingPatch, RunPropsPatch } from "@stll/docx-core/ops";

import { isContentLocked } from "../../../content-controls/mutateContentControls";
import type {
  ColorValue,
  EmphasisMark,
  PreservedMarkup,
  ShadingProperties,
  TextEffect,
  TextFormatting,
  UnderlineStyle,
} from "../../../types/document";
import { FONT_THEME_VALUES } from "../../../types/documentEnumValues";
import type { DeepReadonly } from "../../../types/documentModel";
import { mergeFontFamily } from "../../../utils/fontFamilyMerge";
import { normalizeHorizontalScalePercent } from "../../../utils/horizontalScale";
import {
  expectCharacterSpacingMarkAttrs,
  expectCharacterStyleMarkAttrs,
  expectEmphasisMarkAttrs,
  expectFontFamilyMarkAttrs,
  expectParagraphAttrs,
  expectRunFormattingOverrideMarkAttrs,
  expectRunShadingMarkAttrs,
  expectStrikeMarkAttrs,
  expectTextEffectMarkAttrs,
} from "../../attrs";
import {
  type CanonicalCommandIntent,
  canonicalRunFormatting,
  withCanonicalCommand,
} from "../../canonicalCommands";
import { canonicalSelectionRanges } from "../../canonicalSelectionRange";
import { caretWordAround } from "../../caretWord";
import {
  runShadingAttrsToShading,
  shadingToRunShadingAttrs,
} from "../../conversion/runShadingMark";
import { documentMarkType } from "../../documentSchema";
import { getDocumentStyleResolver } from "../../plugins/documentStyleState";
import { selectRunFormattingCarrierRepresentations } from "../../runFormattingInlineCarriers";
import { RUN_FORMATTING_MARK_NAMES } from "../../runFormattingMarkNames";
import { hasRunFormattingOverrideAttrs } from "../../runFormattingProvenance";
import {
  COMPLEX_SCRIPT_RUN_PROPERTY_KEYS,
  type ComplexScriptRunPropertyKey,
  type FontFamilyAttrs,
  type RunFormattingOverrideAttrs,
} from "../../schema/marks";
import {
  applyRunFormattingOverrideMark,
  buildRunFormattingOverrideAttrs,
} from "./RunFormattingOverrideExtension";

type MarkAttrs = Record<string, unknown>;
type FontFamilyFormatting = NonNullable<TextFormatting["fontFamily"]>;
type FontTheme = NonNullable<FontFamilyFormatting["asciiTheme"]>;

const isContentLockedControl = (node: {
  type: { name: string };
  attrs: Attrs;
}) =>
  (node.type.name === "sdt" || node.type.name === "blockSdt") &&
  isContentLocked(node.attrs["lock"]);

const selectionTouchesContentLockedControl = (state: EditorState): boolean => {
  const { $from, $to } = state.selection;
  const hasLockedAncestor = (position: typeof $from): boolean => {
    for (let depth = 1; depth <= position.depth; depth += 1) {
      if (isContentLockedControl(position.node(depth))) return true;
    }
    return false;
  };
  if (hasLockedAncestor($from) || hasLockedAncestor($to)) return true;
  if (state.selection.empty) return false;

  let touchesLockedControl = false;
  canonicalSelectionRanges(state).forEach(({ from, to }) => {
    state.doc.nodesBetween(from, to, (node) => {
      if (isContentLockedControl(node)) {
        touchesLockedControl = true;
        return false;
      }
      return true;
    });
  });
  return touchesLockedControl;
};

export const withRunFormattingLock = (
  command: Command,
  describe: (
    state: EditorState,
  ) => readonly CanonicalCommandIntent[] | undefined,
): Command => {
  const guarded: Command = (state, dispatch, view) =>
    selectionTouchesContentLockedControl(state)
      ? false
      : command(state, dispatch, view);
  return withCanonicalCommand(guarded, (state) =>
    selectionTouchesContentLockedControl(state) ? [] : describe(state),
  );
};

const isFontTheme = (value: string | undefined): value is FontTheme =>
  value !== undefined && FONT_THEME_VALUES.some((theme) => theme === value);

const fontFamilyAttrsToFormatting = ({
  ascii,
  hAnsi,
  eastAsia,
  cs,
  hint,
  asciiTheme,
  hAnsiTheme,
  eastAsiaTheme,
  csTheme,
}: FontFamilyAttrs): FontFamilyFormatting => ({
  ...(ascii !== undefined ? { ascii } : {}),
  ...(hAnsi !== undefined ? { hAnsi } : {}),
  ...(eastAsia !== undefined ? { eastAsia } : {}),
  ...(cs !== undefined ? { cs } : {}),
  ...(hint !== undefined ? { hint } : {}),
  ...(isFontTheme(asciiTheme) ? { asciiTheme } : {}),
  ...(hAnsiTheme !== undefined ? { hAnsiTheme } : {}),
  ...(eastAsiaTheme !== undefined ? { eastAsiaTheme } : {}),
  ...(csTheme !== undefined ? { csTheme } : {}),
});

// ============================================================================
// PARAGRAPH DEFAULT FORMATTING HELPERS
// ============================================================================

export function marksToTextFormatting(marks: readonly Mark[]): TextFormatting {
  const formatting: TextFormatting = {};

  for (const mark of marks) {
    switch (mark.type.name) {
      case "bold":
        formatting.bold = true;
        break;
      case "italic":
        formatting.italic = true;
        break;
      case "underline": {
        // SAFETY: underline mark always has style attr per schema; value is a valid UnderlineStyle
        const underlineStyle = (
          typeof mark.attrs["style"] === "string"
            ? mark.attrs["style"]
            : "single"
        ) as UnderlineStyle;
        formatting.underline = {
          style: underlineStyle,
          ...(mark.attrs["color"] !== null && mark.attrs["color"] !== undefined
            ? { color: mark.attrs["color"] }
            : {}),
        };
        break;
      }
      case "strike":
        if (expectStrikeMarkAttrs(mark).double) {
          formatting.doubleStrike = true;
        } else {
          formatting.strike = true;
        }
        break;
      case "textColor": {
        // SAFETY: textColor mark attrs always match ColorValue shape — extracted
        // individually. `themeColor` goes through the model's own reader, so a
        // stored attr outside `ST_ThemeColor` is captured rather than asserted.
        const colorRgb =
          mark.attrs["rgb"] !== null && mark.attrs["rgb"] !== undefined
            ? String(mark.attrs["rgb"])
            : undefined;
        const colorTheme =
          mark.attrs["themeColor"] !== null &&
          mark.attrs["themeColor"] !== undefined
            ? readThemeColor(String(mark.attrs["themeColor"]))
            : undefined;
        const colorTint =
          mark.attrs["themeTint"] !== null &&
          mark.attrs["themeTint"] !== undefined
            ? String(mark.attrs["themeTint"])
            : undefined;
        const colorShade =
          mark.attrs["themeShade"] !== null &&
          mark.attrs["themeShade"] !== undefined
            ? String(mark.attrs["themeShade"])
            : undefined;
        formatting.color = {
          ...(colorRgb !== undefined ? { rgb: colorRgb } : {}),
          ...(colorTheme !== undefined ? { themeColor: colorTheme } : {}),
          ...(colorTint !== undefined ? { themeTint: colorTint } : {}),
          ...(colorShade !== undefined ? { themeShade: colorShade } : {}),
        };
        break;
      }
      case "highlight":
        // SAFETY: highlight mark always has color attr per schema; value is a valid highlight union member
        formatting.highlight = String(mark.attrs["color"]) as NonNullable<
          TextFormatting["highlight"]
        >;
        break;
      case "runShading":
        formatting.shading = runShadingAttrsToShading(
          expectRunShadingMarkAttrs(mark),
        );
        break;
      case "fontSize":
        // SAFETY: fontSize mark always has size attr per schema
        formatting.fontSize = Number(mark.attrs["size"]);
        break;
      case "fontFamily": {
        formatting.fontFamily = fontFamilyAttrsToFormatting(
          expectFontFamilyMarkAttrs(mark),
        );
        break;
      }
      case "language": {
        const val = mark.attrs["val"];
        const eastAsia = mark.attrs["eastAsia"];
        const bidi = mark.attrs["bidi"];
        formatting.language = {
          ...(typeof val === "string" ? { val } : {}),
          ...(typeof eastAsia === "string" ? { eastAsia } : {}),
          ...(typeof bidi === "string" ? { bidi } : {}),
        };
        break;
      }
      case "superscript":
        formatting.vertAlign = "superscript";
        break;
      case "subscript":
        formatting.vertAlign = "subscript";
        break;
      case "allCaps":
        formatting.allCaps = true;
        break;
      case "smallCaps":
        formatting.smallCaps = true;
        break;
      case "characterSpacing": {
        const attrs = expectCharacterSpacingMarkAttrs(mark);
        if (attrs.spacing !== undefined) {
          formatting.spacing = attrs.spacing;
        }
        if (attrs.position !== undefined) {
          formatting.position = attrs.position;
        }
        const scale = normalizeHorizontalScalePercent(attrs.scale);
        if (scale !== undefined) {
          formatting.scale = scale;
        }
        if (attrs.kerning !== undefined) {
          formatting.kerning = attrs.kerning;
        }
        break;
      }
      case "emboss":
        formatting.emboss = true;
        break;
      case "imprint":
        formatting.imprint = true;
        break;
      case "hidden":
        formatting.hidden = true;
        break;
      case "textShadow":
        formatting.shadow = true;
        break;
      case "emphasisMark":
        formatting.emphasisMark = expectEmphasisMarkAttrs(mark).type || "dot";
        break;
      case "textOutline":
        formatting.outline = true;
        break;
      case "rtl":
        // eigenpal/docx-editor#806 — keep per-run RTL direction through the
        // live-edit/clipboard/keymap mark paths (the `rtl=false` negative
        // override rides `runFormattingOverride`, so only the `true` case
        // needs an explicit branch here).
        formatting.rtl = true;
        break;
      case "textEffect":
        formatting.effect = expectTextEffectMarkAttrs(mark).effect;
        break;
      case "runFormattingOverride":
        applyRunFormattingOverrideMark(formatting, mark);
        break;
      case "characterStyle":
        formatting.styleId = expectCharacterStyleMarkAttrs(mark).styleId;
        break;
      default:
        break;
    }
  }

  return formatting;
}

function saveStoredMarksToParagraph(
  state: EditorState,
  tr: Transaction,
  marks: readonly Mark[],
): Transaction {
  const { $from } = state.selection;
  const paragraph = $from.parent;

  if (paragraph.type.name !== "paragraph") {
    return tr;
  }
  if (paragraph.textContent.length > 0) {
    return tr;
  }

  const attrs = expectParagraphAttrs(paragraph);
  const authored = marks.length === 0 ? null : marksToTextFormatting(marks);
  // A mark that states no language inherits its style's, which the paragraph's
  // list number is written in.
  const language =
    authored?.language ??
    getDocumentStyleResolver(state)?.resolveParagraphStyle(attrs.styleId)
      .runFormatting?.language;
  return tr.setNodeMarkup($from.before(), undefined, {
    ...paragraph.attrs,
    defaultTextFormatting:
      language === undefined ? authored : { ...authored, language },
    // This command authors the paragraph default, which the save path treats as inherited.
    _originalFormatting: {
      ...attrs._originalFormatting,
      runProperties: authored ?? undefined,
    },
  });
}

// ============================================================================
// CORE MARK COMMANDS
// ============================================================================

function dispatchStoredMarks(
  state: EditorState,
  dispatch: (tr: Transaction) => void,
  marks: readonly Mark[],
): void {
  let tr = state.tr;
  tr = saveStoredMarksToParagraph(state, tr, marks);
  tr.setStoredMarks(marks);
  dispatch(tr);
}

function compactAttrs(attrs: MarkAttrs | undefined): MarkAttrs {
  if (!attrs) {
    return {};
  }

  const result: MarkAttrs = {};

  for (const [key, value] of Object.entries(attrs)) {
    if (value !== null && value !== undefined) {
      result[key] = value;
    }
  }

  return result;
}

function mergeMarkAttrs(
  markType: MarkType,
  currentMark: Mark | undefined,
  nextAttrs: MarkAttrs,
): MarkAttrs {
  const next = compactAttrs(nextAttrs);

  switch (markType.name) {
    case "fontFamily": {
      const current = currentMark
        ? fontFamilyAttrsToFormatting(expectFontFamilyMarkAttrs(currentMark))
        : undefined;
      const incoming = fontFamilyAttrsToFormatting(
        expectFontFamilyMarkAttrs(markType.create(next)),
      );
      return mergeFontFamily(current, incoming);
    }
    case "underline":
      return {
        ...compactAttrs(currentMark?.attrs),
        ...next,
      };
    default:
      return nextAttrs;
  }
}

function markRequiresAttrMerge(markType: MarkType): boolean {
  return markType.name === "fontFamily" || markType.name === "underline";
}

function createMarkWithMergedAttrs(
  markType: MarkType,
  currentMark: Mark | undefined,
  nextAttrs: MarkAttrs,
): Mark {
  if (!markRequiresAttrMerge(markType)) {
    return markType.create(nextAttrs);
  }

  return markType.create(mergeMarkAttrs(markType, currentMark, nextAttrs));
}

type CanonicalSetMarkFormattingOptions = {
  state: EditorState;
  type: MarkType;
  attrs: MarkAttrs;
};
export const canonicalSetMarkFormatting = ({
  state,
  type,
  attrs,
}: CanonicalSetMarkFormattingOptions): {
  type: "formatRun";
  from: number;
  to: number;
  patch: FormattingPatch<{
    bold?: boolean | undefined;
    boldCs?: boolean | undefined;
    italic?: boolean | undefined;
    italicCs?: boolean | undefined;
    underline?:
      | {
          style: UnderlineStyle;
          color?: ColorValue;
        }
      | undefined;
    strike?: boolean | undefined;
    doubleStrike?: boolean | undefined;
    vertAlign?: "baseline" | "superscript" | "subscript" | undefined;
    smallCaps?: boolean | undefined;
    allCaps?: boolean | undefined;
    hidden?: boolean | undefined;
    noProof?: boolean | undefined;
    color?: ColorValue | undefined;
    highlight?:
      | "black"
      | "blue"
      | "cyan"
      | "darkBlue"
      | "darkCyan"
      | "darkGray"
      | "darkGreen"
      | "darkMagenta"
      | "darkRed"
      | "darkYellow"
      | "green"
      | "lightGray"
      | "magenta"
      | "none"
      | "red"
      | "white"
      | "yellow"
      | undefined;
    shading?: ShadingProperties | undefined;
    fontSize?: number | undefined;
    fontSizeCs?: number | undefined;
    fontFamily?:
      | {
          ascii?: string;
          hAnsi?: string;
          eastAsia?: string;
          cs?: string;
          hint?: "default" | "eastAsia" | "cs";
          asciiTheme?:
            | "majorAscii"
            | "majorHAnsi"
            | "majorEastAsia"
            | "majorBidi"
            | "minorAscii"
            | "minorHAnsi"
            | "minorEastAsia"
            | "minorBidi";
          hAnsiTheme?: string;
          eastAsiaTheme?: string;
          csTheme?: string;
        }
      | undefined;
    language?:
      | {
          val?: string;
          eastAsia?: string;
          bidi?: string;
        }
      | undefined;
    spacing?: number | undefined;
    position?: number | undefined;
    scale?: number | undefined;
    kerning?: number | undefined;
    effect?: TextEffect | undefined;
    emphasisMark?: EmphasisMark | undefined;
    emboss?: boolean | undefined;
    imprint?: boolean | undefined;
    outline?: boolean | undefined;
    shadow?: boolean | undefined;
    rtl?: boolean | undefined;
    cs?: boolean | undefined;
    styleId?: string | undefined;
    preserved?: PreservedMarkup | undefined;
  }>;
}[] => {
  const markType = documentMarkType(state, type);
  const { empty } = state.selection;
  if (empty) {
    const current = markType.isInSet(
      state.storedMarks ?? state.selection.$from.marks(),
    );
    return canonicalRunFormatting(
      state,
      marksToTextFormatting([
        createMarkWithMergedAttrs(markType, current, attrs),
      ]),
    );
  }
  return canonicalSelectionRanges(state).flatMap(({ from, to }) =>
    selectRunFormattingCarrierRepresentations({ doc: state.doc, from, to }).map(
      (representation) => ({
        type: "formatRun" as const,
        from: representation.from,
        to: representation.to,
        patch: marksToTextFormatting([
          createMarkWithMergedAttrs(
            markType,
            markType.isInSet(representation.node.marks),
            attrs,
          ),
        ]),
      }),
    ),
  );
};

export function setMark(type: MarkType, attrs: MarkAttrs): Command {
  const command: Command = (state, dispatch) => {
    const markType = documentMarkType(state, type);
    const { empty } = state.selection;

    if (empty) {
      if (dispatch) {
        const current = state.storedMarks ?? state.selection.$from.marks();
        const currentMark = markType.isInSet(current);
        const marks = markType.isInSet(current)
          ? current.filter((m) => m.type !== markType)
          : current;
        const mark = createMarkWithMergedAttrs(markType, currentMark, attrs);

        dispatchStoredMarks(state, dispatch, [...marks, mark]);
      }
      return true;
    }

    if (dispatch) {
      if (!markRequiresAttrMerge(markType)) {
        let tr = state.tr;
        canonicalSelectionRanges(state).forEach(({ from, to }) => {
          tr = tr.addMark(from, to, markType.create(attrs));
        });
        dispatch(tr.scrollIntoView());
        return true;
      }

      let tr = state.tr;
      canonicalSelectionRanges(state).forEach(({ from, to }) => {
        state.doc.nodesBetween(from, to, (node, pos) => {
          if (!node.isText) {
            return;
          }

          const start = Math.max(from, pos);
          const end = Math.min(to, pos + node.nodeSize);
          const currentMark = markType.isInSet(node.marks);
          const mark = createMarkWithMergedAttrs(markType, currentMark, attrs);
          tr = tr.addMark(start, end, mark);
        });
      });

      dispatch(tr.scrollIntoView());
    }

    return true;
  };
  if (!RUN_FORMATTING_MARK_NAMES.has(type.name)) return command;
  return withRunFormattingLock(command, (state) =>
    canonicalSetMarkFormatting({ state, type, attrs }),
  );
}

type PairedToggleProperty = "bold" | "italic";
const DIRECT_FONT_PROPERTIES = ["color", "fontFamily", "fontSize"] as const;

const updatePairedToggleAttrs = (
  attrs: RunFormattingOverrideAttrs,
  property: PairedToggleProperty,
  enabled: boolean,
): RunFormattingOverrideAttrs => {
  const next = { ...attrs };
  const complexProperty = property === "bold" ? "boldCs" : "italicCs";
  if (property === "bold") {
    next.bold = enabled;
    next.boldCs = enabled;
  } else {
    next.italic = enabled;
    next.italicCs = enabled;
  }
  const absences = next.complexScriptPropertyAbsences?.filter(
    (candidate) => candidate !== complexProperty,
  );
  if (absences && absences.length > 0) {
    next.complexScriptPropertyAbsences = absences;
  } else {
    delete next.complexScriptPropertyAbsences;
  }
  return next;
};

const updateFontSizeCompanionAttrs = (
  attrs: RunFormattingOverrideAttrs,
  size: number | undefined,
): RunFormattingOverrideAttrs => {
  const next = { ...attrs };
  const directFontProperties = new Set(next.directFontProperties ?? []);
  if (size === undefined) {
    delete next.fontSizeCs;
    directFontProperties.delete("fontSize");
  } else {
    next.fontSizeCs = size;
    directFontProperties.add("fontSize");
  }
  if (directFontProperties.size > 0) {
    next.directFontProperties = DIRECT_FONT_PROPERTIES.filter((property) =>
      directFontProperties.has(property),
    );
  } else {
    delete next.directFontProperties;
  }
  const absences = next.complexScriptPropertyAbsences?.filter(
    (candidate) => candidate !== "fontSizeCs",
  );
  if (absences && absences.length > 0) {
    next.complexScriptPropertyAbsences = absences;
  } else {
    delete next.complexScriptPropertyAbsences;
  }
  return next;
};

type UpdateRunFormattingOverride = (
  attrs: RunFormattingOverrideAttrs,
) => RunFormattingOverrideAttrs;

const updateRunFormattingOverrideMarks = (
  marks: readonly Mark[],
  overrideType: MarkType,
  update: UpdateRunFormattingOverride,
): readonly Mark[] => {
  const existing = overrideType.isInSet(marks);
  const attrs = update(
    existing ? expectRunFormattingOverrideMarkAttrs(existing) : {},
  );
  const withoutExisting = marks.filter((mark) => mark.type !== overrideType);
  return hasRunFormattingOverrideAttrs(attrs)
    ? overrideType.create(attrs).addToSet(withoutExisting)
    : withoutExisting;
};

const updateRunFormattingOverride = (
  state: EditorState,
  tr: Transaction,
  update: UpdateRunFormattingOverride,
): Transaction => {
  const overrideType = state.schema.marks["runFormattingOverride"];
  if (!overrideType) {
    return tr;
  }
  const { empty } = state.selection;
  if (empty) {
    const marks = updateRunFormattingOverrideMarks(
      tr.storedMarks ?? state.storedMarks ?? state.selection.$from.marks(),
      overrideType,
      update,
    );
    saveStoredMarksToParagraph(state, tr, marks);
    tr.setStoredMarks(marks);
    return tr;
  }

  const representations = canonicalSelectionRanges(state).flatMap(
    ({ from, to }) =>
      selectRunFormattingCarrierRepresentations({ doc: tr.doc, from, to }),
  );
  for (const representation of representations) {
    const { node, position } = representation;
    const nextMarks = updateRunFormattingOverrideMarks(
      node.marks,
      overrideType,
      update,
    );
    if (node.isText) {
      tr.removeMark(representation.from, representation.to, overrideType);
      const nextOverride = overrideType.isInSet(nextMarks);
      if (nextOverride) {
        tr.addMark(representation.from, representation.to, nextOverride);
      }
      continue;
    }
    tr.setNodeMarkup(position, undefined, node.attrs, nextMarks);
  }
  return tr;
};

const withRunFormattingOverride =
  (command: Command, update: UpdateRunFormattingOverride): Command =>
  (state, dispatch) =>
    command(
      state,
      dispatch
        ? (tr) => {
            dispatch(updateRunFormattingOverride(state, tr, update));
          }
        : undefined,
    );

/** `toggleMark` for the document's own counterpart of `type`. */
export const toggleDocumentMark = (type: MarkType): Command => {
  const command: Command = (state, dispatch, view) => {
    const markType = documentMarkType(state, type);
    const nextCommand = isMarkActive(state, markType)
      ? removeMark(markType)
      : setMark(markType, {});
    return nextCommand(state, dispatch, view);
  };
  if (!RUN_FORMATTING_MARK_NAMES.has(type.name)) return command;
  return withRunFormattingLock(command, (state) => {
    const markType = documentMarkType(state, type);
    const formatting = marksToTextFormatting([markType.create()]);
    if (!isMarkActive(state, markType))
      return canonicalRunFormatting(state, formatting);
    const keys =
      markType.name === "strike"
        ? ["strike", "doubleStrike"]
        : Object.keys(formatting);
    return canonicalRunFormatting(
      state,
      Object.fromEntries(keys.map((key) => [key, null])),
    );
  });
};

/** UI toggle whose direct-formatting contract explicitly targets both script families. */
export const toggleMarkForAllScripts = (
  type: MarkType,
  property: PairedToggleProperty,
): Command =>
  withRunFormattingLock(
    (state, dispatch) => {
      const markType = documentMarkType(state, type);
      const enabled = !isMarkActive(state, markType);
      return withRunFormattingOverride(toggleMark(markType), (attrs) =>
        updatePairedToggleAttrs(attrs, property, enabled),
      )(state, dispatch);
    },
    (state) => {
      const enabled = !isMarkActive(state, documentMarkType(state, type));
      const patch: RunPropsPatch =
        property === "bold"
          ? { bold: enabled, boldCs: enabled }
          : { italic: enabled, italicCs: enabled };
      return canonicalRunFormatting(state, patch);
    },
  );

/** UI size command whose direct-formatting contract explicitly targets both script families. */
export const setFontSizeForAllScripts = (
  markType: MarkType,
  size: number,
): Command =>
  withRunFormattingLock(
    withRunFormattingOverride(setMark(markType, { size }), (attrs) =>
      updateFontSizeCompanionAttrs(attrs, size),
    ),
    (state) =>
      canonicalRunFormatting(state, { fontSize: size, fontSizeCs: size }),
  );

/** Clears both ordinary and complex-script direct size through the UI command boundary. */
export const clearFontSizeForAllScripts = (markType: MarkType): Command =>
  withRunFormattingLock(
    withRunFormattingOverride(removeMark(markType), (attrs) =>
      updateFontSizeCompanionAttrs(attrs, undefined),
    ),
    (state) =>
      canonicalRunFormatting(state, { fontSize: null, fontSizeCs: null }),
  );

function selectionHasVisibleUnderline(
  state: EditorState,
  markType: MarkType,
): boolean {
  const { empty, $from } = state.selection;

  if (empty) {
    const mark = markType.isInSet(state.storedMarks ?? $from.marks());
    return mark !== undefined && mark.attrs["style"] !== "none";
  }

  let hasVisibleUnderline = false;
  canonicalSelectionRanges(state).forEach(({ from, to }) => {
    state.doc.nodesBetween(from, to, (node) => {
      if (!node.isText) {
        return true;
      }

      const mark = markType.isInSet(node.marks);
      if (mark && mark.attrs["style"] !== "none") {
        hasVisibleUnderline = true;
        return false;
      }

      return true;
    });
  });

  return hasVisibleUnderline;
}

export function toggleUnderlineMark(markType: MarkType): Command {
  return withRunFormattingLock(
    (state, dispatch) =>
      setMark(markType, {
        style: selectionHasVisibleUnderline(
          state,
          documentMarkType(state, markType),
        )
          ? "none"
          : "single",
      })(state, dispatch),
    (state) =>
      canonicalSetMarkFormatting({
        state,
        type: markType,
        attrs: {
          style: selectionHasVisibleUnderline(
            state,
            documentMarkType(state, markType),
          )
            ? "none"
            : "single",
        },
      }),
  );
}

export function removeMark(type: MarkType): Command {
  const command: Command = (state, dispatch) => {
    const markType = documentMarkType(state, type);
    const { empty } = state.selection;

    if (empty) {
      if (dispatch) {
        const marks = (
          state.storedMarks ?? state.selection.$from.marks()
        ).filter((m) => m.type !== markType);
        dispatchStoredMarks(state, dispatch, marks);
      }
      return true;
    }

    if (dispatch) {
      let tr = state.tr;
      canonicalSelectionRanges(state).forEach(({ from, to }) => {
        tr = tr.removeMark(from, to, markType);
      });
      dispatch(tr.scrollIntoView());
    }

    return true;
  };
  if (!RUN_FORMATTING_MARK_NAMES.has(type.name)) return command;
  return withRunFormattingLock(command, (state) => {
    const formatting = marksToTextFormatting([
      documentMarkType(state, type).create(),
    ]);
    const patch = Object.fromEntries(
      Object.keys(formatting).map((key) => [key, null]),
    );
    return canonicalRunFormatting(state, patch);
  });
}

/**
 * Check if a mark is active in the current selection
 */
export function isMarkActive(
  state: EditorState,
  type: MarkType,
  attrs?: Record<string, unknown>,
): boolean {
  const markType = documentMarkType(state, type);
  const { empty } = state.selection;

  if (empty) {
    const marks = state.storedMarks ?? state.selection.$from.marks();
    return marks.some((mark) => {
      if (mark.type !== markType) {
        return false;
      }
      if (!attrs) {
        return true;
      }
      return Object.entries(attrs).every(
        ([key, value]) => mark.attrs[key] === value,
      );
    });
  }

  let hasMark = false;
  canonicalSelectionRanges(state).forEach(({ from, to }) => {
    state.doc.nodesBetween(from, to, (node) => {
      if (
        node.isText &&
        !(
          RUN_FORMATTING_MARK_NAMES.has(markType.name) &&
          node.marks.some((mark) => mark.type.name === "footnoteRef")
        )
      ) {
        const mark = markType.isInSet(node.marks);
        if (mark) {
          if (!attrs) {
            hasMark = true;
            return false;
          }
          const attrsMatch = Object.entries(attrs).every(
            ([key, value]) => mark.attrs[key] === value,
          );
          if (attrsMatch) {
            hasMark = true;
            return false;
          }
        }
      }
      return true;
    });
  });

  return hasMark;
}

/**
 * Get the current value of a mark attribute
 */
export function getMarkAttr(
  state: EditorState,
  type: MarkType,
  attr: string,
): unknown {
  const markType = documentMarkType(state, type);
  const { empty, $from } = state.selection;

  if (empty) {
    const marks = state.storedMarks ?? $from.marks();
    for (const mark of marks) {
      if (mark.type === markType) {
        return mark.attrs[attr];
      }
    }
    return null;
  }

  let value: unknown = null;
  canonicalSelectionRanges(state).forEach(({ from, to }) => {
    state.doc.nodesBetween(from, to, (node) => {
      if (node.isText && value === null) {
        const mark = markType.isInSet(node.marks);
        if (mark) {
          value = mark.attrs[attr];
          return false;
        }
      }
      return value === null;
    });
  });

  return value;
}

const withDirectFontProvenance = (
  attrs: RunFormattingOverrideAttrs | undefined,
  directFormatting: DeepReadonly<TextFormatting> | undefined,
): RunFormattingOverrideAttrs | undefined => {
  const directFontProperties: ("fontFamily" | "fontSize" | "color")[] = [];
  if (directFormatting?.fontFamily !== undefined) {
    directFontProperties.push("fontFamily");
  }
  if (directFormatting?.fontSize !== undefined) {
    directFontProperties.push("fontSize");
  }
  if (directFormatting?.color !== undefined) {
    directFontProperties.push("color");
  }
  if (directFontProperties.length === 0) {
    return attrs;
  }
  return { ...attrs, directFontProperties };
};

const COMPLEX_SCRIPT_MIRRORS = [
  { ordinary: "bold", complex: "boldCs" },
  { ordinary: "italic", complex: "italicCs" },
  { ordinary: "fontSize", complex: "fontSizeCs" },
] as const satisfies readonly {
  ordinary: keyof TextFormatting;
  complex: ComplexScriptRunPropertyKey;
}[];

const withComplexScriptAbsenceProvenance = (
  attrs: RunFormattingOverrideAttrs | undefined,
  directFormatting: DeepReadonly<TextFormatting> | undefined,
): RunFormattingOverrideAttrs | undefined => {
  const absent = COMPLEX_SCRIPT_MIRRORS.filter(
    ({ ordinary, complex }) =>
      directFormatting?.[ordinary] !== undefined &&
      directFormatting[complex] === undefined,
  ).map(({ complex }) => complex);
  if (absent.length === 0) {
    return attrs;
  }

  const existingAbsences = new Set(attrs?.complexScriptPropertyAbsences ?? []);
  for (const property of absent) {
    existingAbsences.add(property);
  }
  return {
    ...attrs,
    complexScriptPropertyAbsences: COMPLEX_SCRIPT_RUN_PROPERTY_KEYS.filter(
      (property) => existingAbsences.has(property),
    ),
  };
};

export type AuthoredRunFormattingCarrier = "preserve" | "reconstruct";

/** Builds a mark by type name; a conversion passes one that shares equal marks. */
export type MarkFactory = (type: string, attrs?: Attrs | null) => Mark;

/**
 * Convert TextFormatting to ProseMirror marks
 */
type TextFormattingToMarksOptions = {
  overrideFormatting: DeepReadonly<TextFormatting> | undefined;
  /** Direct standard font properties whose authored provenance must survive. */
  directFormatting?: DeepReadonly<TextFormatting> | undefined;
  /** Whether direct authorship is reconstructible from structural marks and the style context. */
  authoredCarrier?: AuthoredRunFormattingCarrier;
  /** Builds each mark; defaults to `schema.mark`. */
  createMark?: MarkFactory;
};

export function textFormattingToMarks(
  formatting: DeepReadonly<TextFormatting> | undefined,
  schema: Schema,
  options?: TextFormattingToMarksOptions,
): Mark[] {
  if (!formatting) {
    return [];
  }

  const createMark =
    options?.createMark ??
    ((type: string, attrs?: Attrs | null) => schema.mark(type, attrs));
  const marks: Mark[] = [];
  const overrideFormatting = options ? options.overrideFormatting : formatting;
  let overrideAttrs: ReturnType<typeof buildRunFormattingOverrideAttrs>;
  if (options?.authoredCarrier === "reconstruct") {
    overrideAttrs = buildRunFormattingOverrideAttrs(overrideFormatting, {
      type: "structural-only",
    });
  } else if (options) {
    overrideAttrs = buildRunFormattingOverrideAttrs(overrideFormatting, {
      type: "authored-baseline",
      formatting: options.directFormatting,
    });
  } else {
    overrideAttrs = buildRunFormattingOverrideAttrs(overrideFormatting);
  }

  // Bold
  if (formatting.bold) {
    marks.push(createMark("bold"));
  }

  // Italic
  if (formatting.italic) {
    marks.push(createMark("italic"));
  }

  // Underline
  if (formatting.underline && formatting.underline.style !== "none") {
    marks.push(
      createMark("underline", {
        style: formatting.underline.style,
        color: formatting.underline.color,
      }),
    );
  }

  // Strikethrough
  if (formatting.strike || formatting.doubleStrike) {
    marks.push(
      createMark("strike", {
        double: formatting.doubleStrike || false,
      }),
    );
  }

  // Text color
  if (formatting.color && !formatting.color.auto) {
    marks.push(
      createMark("textColor", {
        rgb: formatting.color.rgb,
        themeColor: formatting.color.themeColor,
        themeTint: formatting.color.themeTint,
        themeShade: formatting.color.themeShade,
      }),
    );
  }

  // Highlight
  if (formatting.highlight && formatting.highlight !== "none") {
    marks.push(
      createMark("highlight", {
        color: formatting.highlight,
      }),
    );
  }

  // Run shading (w:shd) used as a run background. Folio models highlight as a
  // strict OOXML named-palette union, so an arbitrary fill (e.g. a Word/Google
  // Docs run background) round-trips as a dedicated runShading mark instead of
  // silently disappearing at PM conversion. eigenpal #722 (#712).
  const runShadingMarkAttrs = shadingToRunShadingAttrs(formatting.shading);
  if (runShadingMarkAttrs) {
    marks.push(createMark("runShading", runShadingMarkAttrs));
  }

  // Font size
  if (formatting.fontSize) {
    marks.push(
      createMark("fontSize", {
        size: formatting.fontSize,
      }),
    );
  }

  // Font family
  if (formatting.fontFamily) {
    marks.push(
      createMark("fontFamily", {
        ascii: formatting.fontFamily.ascii,
        hAnsi: formatting.fontFamily.hAnsi,
        eastAsia: formatting.fontFamily.eastAsia,
        cs: formatting.fontFamily.cs,
        hint: formatting.fontFamily.hint,
        asciiTheme: formatting.fontFamily.asciiTheme,
        hAnsiTheme: formatting.fontFamily.hAnsiTheme,
        eastAsiaTheme: formatting.fontFamily.eastAsiaTheme,
        csTheme: formatting.fontFamily.csTheme,
      }),
    );
  }

  if (formatting.language) {
    marks.push(createMark("language", formatting.language));
  }

  // Superscript/Subscript
  if (formatting.vertAlign === "superscript") {
    marks.push(createMark("superscript"));
  } else if (formatting.vertAlign === "subscript") {
    marks.push(createMark("subscript"));
  }

  // All caps (w:caps)
  if (formatting.allCaps) {
    marks.push(createMark("allCaps"));
  }

  // Small caps (w:smallCaps)
  if (formatting.smallCaps) {
    marks.push(createMark("smallCaps"));
  }

  // Character spacing (spacing, position, scale, kerning)
  const spacing =
    typeof formatting.spacing === "number" ? formatting.spacing : null;
  const position =
    typeof formatting.position === "number" ? formatting.position : null;
  const scale = normalizeHorizontalScalePercent(formatting.scale) ?? null;
  const kerning =
    typeof formatting.kerning === "number" ? formatting.kerning : null;
  if (
    spacing !== null ||
    position !== null ||
    scale !== null ||
    kerning !== null
  ) {
    marks.push(
      createMark("characterSpacing", {
        spacing,
        position,
        scale,
        kerning,
      }),
    );
  }

  // Hidden text (w:vanish). eigenpal #424 (gap 9).
  if (formatting.hidden === true) {
    marks.push(createMark("hidden"));
  }

  // Emboss (w:emboss)
  if (formatting.emboss) {
    marks.push(createMark("emboss"));
  }

  // Imprint/Engrave (w:imprint)
  if (formatting.imprint) {
    marks.push(createMark("imprint"));
  }

  // Text shadow (w:shadow)
  if (formatting.shadow) {
    marks.push(createMark("textShadow"));
  }

  // Emphasis mark (w:em)
  if (formatting.emphasisMark && formatting.emphasisMark !== "none") {
    marks.push(createMark("emphasisMark", { type: formatting.emphasisMark }));
  }

  // Text outline (w:outline)
  if (formatting.outline) {
    marks.push(createMark("textOutline"));
  }

  // eigenpal #424 (gap 10) — per-run RTL direction (w:rtl)
  if (formatting.rtl) {
    marks.push(createMark("rtl"));
  }

  // eigenpal #424 (gap 11) — text effect animation (w:effect)
  if (formatting.effect && formatting.effect !== "none") {
    marks.push(createMark("textEffect", { effect: formatting.effect }));
  }

  // The override leads the marks when the formatting has one; provenance alone
  // appends it. Built once, after provenance, so each run creates one override.
  let provenanceAttrs = withDirectFontProvenance(
    overrideAttrs,
    options?.directFormatting,
  );
  if (options?.authoredCarrier === "preserve") {
    provenanceAttrs = withComplexScriptAbsenceProvenance(
      provenanceAttrs,
      options.directFormatting,
    );
  }
  if (overrideAttrs) {
    marks.unshift(createMark("runFormattingOverride", provenanceAttrs));
  } else if (provenanceAttrs) {
    marks.push(createMark("runFormattingOverride", provenanceAttrs));
  }

  return marks;
}

/**
 * The ranges a clear reaches, from the canonical selection ranges: a range
 * as it is, or at a collapsed caret strictly inside a word the whole word
 * around that caret, as a run format there formats the word.
 */
const withCaretWord = (
  doc: EditorState["doc"],
  ranges: { from: number; to: number }[],
): { from: number; to: number }[] => {
  const [caret] = ranges;
  if (ranges.length !== 1 || caret === undefined || caret.from !== caret.to)
    return ranges;
  const word = caretWordAround(doc, caret.from);
  return word === null ? ranges : [word];
};

/**
 * Clear character formatting from the selection.
 *
 * Only the marks that carry run formatting go. A comment anchor, a hyperlink,
 * a note reference, a tracked insertion or deletion and a run's identity are
 * not formatting, and removing them deleted the comment's range, unlinked the
 * text, orphaned the note and silently resolved the revision.
 *
 * At a caret the format armed for the next typed text goes as well, and
 * inside a word the word's character formatting goes with it.
 */
const clearFormattingCommand: Command = (state, dispatch) => {
  if (!dispatch) return true;

  let tr = state.tr;
  withCaretWord(state.doc, canonicalSelectionRanges(state)).forEach(
    ({ from, to }) => {
      state.doc.nodesBetween(from, to, (node, pos) => {
        if (node.isText && node.marks.length > 0) {
          const start = Math.max(from, pos);
          const end = Math.min(to, pos + node.nodeSize);
          for (const mark of node.marks) {
            if (RUN_FORMATTING_MARK_NAMES.has(mark.type.name)) {
              tr = tr.removeMark(start, end, mark.type);
            }
          }
        }
      });
    },
  );

  if (!state.selection.empty) {
    dispatch(tr.scrollIntoView());
    return true;
  }
  // Last, as a document step resets the stored marks: clear the paragraph's
  // run defaults too, so EmptyParagraphFormatExtension doesn't re-derive
  // stored marks from them right after the clear.
  tr = saveStoredMarksToParagraph(state, tr, []);
  tr.setStoredMarks([]);
  dispatch(tr);
  return true;
};

/** Clear character formatting from the selection. */
export const clearFormatting: Command = withRunFormattingLock(
  clearFormattingCommand,
  (state) =>
    withCaretWord(state.doc, canonicalSelectionRanges(state)).flatMap(
      ({ from, to }) =>
        selectRunFormattingCarrierRepresentations({
          doc: state.doc,
          from,
          to,
        }).map((representation) => ({
          type: "formatRun" as const,
          from: representation.from,
          to: representation.to,
          patch: Object.fromEntries(
            Object.keys(marksToTextFormatting(representation.node.marks)).map(
              (key) => [key, null],
            ),
          ),
        })),
    ),
);

/**
 * Create a command that sets a mark on the selection
 */
export function createSetMarkCommand(
  markType: MarkType,
  attrs?: Record<string, unknown>,
): Command {
  return setMark(markType, attrs ?? {});
}

/**
 * Create a command that removes a mark from the selection
 */
export function createRemoveMarkCommand(markType: MarkType): Command {
  return removeMark(markType);
}
