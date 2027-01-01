/**
 * Converts a paragraph's inline content (text, tabs, breaks, fields, symbols,
 * images, note references) to layout runs, projecting page breaks and
 * inline marks.
 */

import type { Mark, Node as PMNode } from "prosemirror-model";

import {
  projectMathLayout,
  sharedMathRunFontSize,
} from "../../docx/mathToMathml";
import { fieldFormulaFromCode } from "../../fields/formulaField";
import { getFontAlternate } from "../../fonts/fontAlternates";
import { hasAutomaticTextSpacingCandidates } from "../../layout-engine/measure/automaticTextSpacing";
import type {
  FieldRun,
  Run,
  RunFormatting,
  TabRun,
  TextRun,
} from "../../layout-engine/types";
import {
  expectFieldAttrs,
  expectHardBreakAttrs,
  expectMathAttrs,
  expectParagraphAttrs,
  expectPreservedXmlAttrs,
  expectSymbolAttrs,
} from "../../prosemirror/attrs";
import { getInlineDisplayToken } from "../../prosemirror/inlineDisplayText";
import { directionIsRtl } from "../../prosemirror/paragraphDirection";
import {
  displayOoxmlSymbolCharacter,
  displayOoxmlSymbolText,
} from "../../utils/ooxmlSymbol";
import { isInlinePictureRun } from "../../utils/paragraphInlineLayout";
import { tableOfContentsStyleLevel } from "../../utils/tableOfContentsStyle";
import { halfPointsToPixels } from "../../utils/units";
import type { CounterFreeFlowConversionOptions } from "./flowConversionShared";
import {
  buildImageRun,
  constrainImageToPage,
  hasPaintableImageSource,
  hasRelationshipBackedImageBox,
} from "./imageConversion";
import {
  applyCharacterStyleToggleFormatting,
  markDefaultBlackTextColorSource,
  mergeRunFormatting,
} from "./runFormattingMerge";
import { extractRunFormatting } from "./runMarkFormatting";
import { laidOutImageAttrs } from "./straightLine";
import { paragraphRunDefaults } from "./textFormattingConversion";

/**
 * In TOC paragraphs, strip the resolved Hyperlink character-style colour and
 * underline so the painter's link fallback doesn't fire. The PM doc keeps the
 * original marks so copy/paste out of a TOC still carries the Hyperlink
 * styling like Word does. Applies to both text and field runs — a TOC entry's
 * page number is a PAGEREF field inside the entry's hyperlink.
 *
 * Mutates `formatting` in place; cheaper than re-cloning per run.
 */
function stripTocHyperlinkStyle(formatting: RunFormatting): void {
  if (!formatting.hyperlink) {
    return;
  }
  formatting.hyperlink.noDefaultStyle = true;
  delete formatting.color;
  delete formatting.underline;
}

/** A `w:br w:type="page"` the projection lifts out of the paragraph's runs. */
export type PageBreakRunProjection = {
  kind: "page";
  pmStart: number;
  pmEnd: number;
  trackedChange?: Pick<
    RunFormatting,
    | "isInsertion"
    | "changeAuthor"
    | "changeDate"
    | "changeRevisionId"
    | "isSuggestion"
    | "suggestionId"
  >;
};

/**
 * A `w:br w:type="column"` (§17.18.3) the projection lifts out of the
 * paragraph's runs: the text after it restarts in the next column.
 */
export type ColumnBreakRunProjection = {
  kind: "column";
  pmStart: number;
  pmEnd: number;
};

/** A break that ends the paragraph's flow where it stands. */
export type FlowBreakRunProjection =
  PageBreakRunProjection | ColumnBreakRunProjection;

const isTrackedRunMark = ({ type }: Mark): boolean =>
  type.name === "insertion" || type.name === "deletion";

type FieldResultVisibility =
  { type: "shown" } | { type: "hidden" } | { type: "partly"; visible: string };

type PushInlineChildOptions = {
  child: PMNode;
  childPos: number;
  inheritedMarks?: readonly Mark[];
  source: "literal" | "field-result";
};

/**
 * Inline wrappers own marks that apply to every projected descendant. A
 * descendant's mark of the same type is more specific, and any descendant
 * revision replaces (rather than combines with) an inherited revision.
 */
const mergeProjectedInlineMarks = (
  inheritedMarks: readonly Mark[],
  ownMarks: readonly Mark[],
): readonly Mark[] => {
  if (inheritedMarks.length === 0) {
    return ownMarks;
  }

  const ownMarkTypes = new Set(ownMarks.map(({ type }) => type));
  const hasOwnTrackedMark = ownMarks.some(isTrackedRunMark);
  return [
    ...inheritedMarks.filter(
      (mark) =>
        !ownMarkTypes.has(mark.type) &&
        !(hasOwnTrackedMark && isTrackedRunMark(mark)),
    ),
    ...ownMarks,
  ];
};

/**
 * Convert a paragraph node to runs. With `flowBreaks`, page and column breaks
 * are lifted out of the runs into that list for the caller to split at.
 */
export function paragraphToRuns(
  node: PMNode,
  startPos: number,
  _options: CounterFreeFlowConversionOptions,
  flowBreaks?: FlowBreakRunProjection[],
): Run[] {
  const runs: Run[] = [];
  const offset = startPos + 1; // +1 for opening tag
  const theme = _options.theme;
  const fontAlternates = _options.fontAlternates;
  const pmAttrs = expectParagraphAttrs(node);
  const hasAutomaticSpacingCandidates = hasAutomaticTextSpacingCandidates(
    node.textContent,
  );
  const paraDefaults = paragraphRunDefaults(pmAttrs, theme, fontAlternates);
  const paragraphStyleId = pmAttrs.styleId;
  const inTocParagraph =
    pmAttrs._tableOfContentsLevel !== undefined ||
    tableOfContentsStyleLevel({ styleId: paragraphStyleId }) !== undefined;
  let leadingRenderedPageBreakPending =
    pmAttrs.renderedPageBreakBefore === true;

  const isHiddenText = (marks: readonly Mark[]): boolean => {
    const formatting = extractRunFormatting(marks, theme, fontAlternates);
    applyCharacterStyleToggleFormatting({
      formatting,
      marks,
      paragraphFormatting: pmAttrs.defaultTextFormatting,
      styleResolver: _options.styleResolver,
    });
    return mergeRunFormatting(paraDefaults, formatting).hidden === true;
  };

  /** What shows of a field's saved result, when it holds runs of its own. */
  const fieldResultVisibility = (field: PMNode): FieldResultVisibility => {
    const shown: string[] = [];
    const hidden: string[] = [];
    field.descendants((child) => {
      const token = getInlineDisplayToken(child);
      if (token === null) return true;
      if (token !== "")
        (isHiddenText(child.marks) ? hidden : shown).push(token);
      return false;
    });
    if (hidden.length === 0) return { type: "shown" };
    const visible = shown.join("");
    return visible === "" ? { type: "hidden" } : { type: "partly", visible };
  };

  // Single dispatcher for one inline PM child. Recurses on `sdt` so nested
  // content controls keep contributing runs at the right pmStart/pmEnd.
  // Used for both the top-level paragraph iteration and the descent into
  // SDT children — the previous SDT branch only handled text/hardBreak/
  // tab/image and silently dropped fields, math, and nested SDTs even
  // when the parser preserved them (see eigenpal #482).
  function pushRunsForChild({
    child,
    childPos,
    inheritedMarks = [],
    source,
  }: PushInlineChildOptions): void {
    if (child.type.name === "bookmarkBoundary") {
      return;
    }
    if (child.type.name === "renderedPageBreak") {
      if (leadingRenderedPageBreakPending) {
        leadingRenderedPageBreakPending = false;
        return;
      }
      runs.push({
        kind: "renderedPageBreak",
        pmStart: childPos,
        pmEnd: childPos + child.nodeSize,
      });
      return;
    }
    const projectedMarks = mergeProjectedInlineMarks(
      inheritedMarks,
      child.marks,
    );
    const effectiveMarks =
      _options.showCommentHighlights === false
        ? projectedMarks.filter((mark) => mark.type.name !== "comment")
        : projectedMarks;
    if (child.type.name === "pageBreakRun") {
      const trackedChange = extractRunFormatting(
        effectiveMarks,
        theme,
        fontAlternates,
      );
      if (trackedChange.isDeletion) {
        runs.push({
          kind: "text",
          text: "",
          isDeletion: true,
          ...(trackedChange.changeAuthor !== undefined
            ? { changeAuthor: trackedChange.changeAuthor }
            : {}),
          ...(trackedChange.changeDate !== undefined
            ? { changeDate: trackedChange.changeDate }
            : {}),
          ...(trackedChange.changeRevisionId !== undefined
            ? { changeRevisionId: trackedChange.changeRevisionId }
            : {}),
          ...(trackedChange.isSuggestion === true
            ? { isSuggestion: true }
            : {}),
          ...(trackedChange.suggestionId !== undefined
            ? { suggestionId: trackedChange.suggestionId }
            : {}),
          pmStart: childPos,
          pmEnd: childPos + child.nodeSize,
        });
        return;
      }
      if (trackedChange.hidden) return;
      flowBreaks?.push({
        kind: "page",
        pmStart: childPos,
        pmEnd: childPos + child.nodeSize,
        ...(trackedChange.isInsertion
          ? {
              trackedChange: {
                isInsertion: true,
                ...(trackedChange.changeAuthor !== undefined
                  ? { changeAuthor: trackedChange.changeAuthor }
                  : {}),
                ...(trackedChange.changeDate !== undefined
                  ? { changeDate: trackedChange.changeDate }
                  : {}),
                ...(trackedChange.changeRevisionId !== undefined
                  ? { changeRevisionId: trackedChange.changeRevisionId }
                  : {}),
                ...(trackedChange.isSuggestion === true
                  ? { isSuggestion: true }
                  : {}),
                ...(trackedChange.suggestionId !== undefined
                  ? { suggestionId: trackedChange.suggestionId }
                  : {}),
              },
            }
          : {}),
      });
      return;
    }
    if (child.type.name !== "sdt") {
      leadingRenderedPageBreakPending = false;
    }
    if (child.isText && child.text) {
      const formatting = extractRunFormatting(
        effectiveMarks,
        theme,
        fontAlternates,
      );
      applyCharacterStyleToggleFormatting({
        formatting,
        marks: effectiveMarks,
        paragraphFormatting: pmAttrs.defaultTextFormatting,
        styleResolver: _options.styleResolver,
      });
      if (inTocParagraph) {
        stripTocHyperlinkStyle(formatting);
      }
      const mergedFormatting = mergeRunFormatting(paraDefaults, formatting);
      const run: TextRun = {
        kind: "text",
        text: displayOoxmlSymbolText(mergedFormatting.fontFamily, child.text),
        ...mergedFormatting,
        ...(source === "literal" &&
        !directionIsRtl(pmAttrs.direction) &&
        hasAutomaticSpacingCandidates
          ? {
              automaticTextSpacing: {
                latin: pmAttrs.autoSpaceDE !== false,
                numbers: pmAttrs.autoSpaceDN !== false,
              },
            }
          : {}),
        pmStart: childPos,
        pmEnd: childPos + child.nodeSize,
      };
      runs.push(run);
      return;
    }
    if (child.type.name === "symbol") {
      const attrs = expectSymbolAttrs(child);
      const text = displayOoxmlSymbolCharacter(attrs.font, attrs.char);
      if (text === null) {
        return;
      }
      const formatting = extractRunFormatting(
        effectiveMarks,
        theme,
        fontAlternates,
      );
      applyCharacterStyleToggleFormatting({
        formatting,
        marks: effectiveMarks,
        paragraphFormatting: pmAttrs.defaultTextFormatting,
        styleResolver: _options.styleResolver,
      });
      if (inTocParagraph) {
        stripTocHyperlinkStyle(formatting);
      }
      const alternateFontFamily = getFontAlternate(attrs.font, fontAlternates);
      formatting.fontFamily = attrs.font;
      if (alternateFontFamily) {
        formatting.alternateFontFamily = alternateFontFamily;
      }
      runs.push({
        kind: "text",
        text,
        ...mergeRunFormatting(paraDefaults, formatting),
        pmStart: childPos,
        pmEnd: childPos + child.nodeSize,
      });
      return;
    }
    if (
      child.type.name === "preservedXml" ||
      child.type.name === "noteMarker"
    ) {
      // Typed note markers display the story number at their authored position;
      // opaque atoms display only their captured text.
      const text =
        child.type.name === "noteMarker"
          ? (_options.noteReferenceMarkText ?? "")
          : expectPreservedXmlAttrs(child).text;
      if (text === "") {
        return;
      }
      const formatting = extractRunFormatting(
        effectiveMarks,
        theme,
        fontAlternates,
      );
      applyCharacterStyleToggleFormatting({
        formatting,
        marks: effectiveMarks,
        paragraphFormatting: pmAttrs.defaultTextFormatting,
        styleResolver: _options.styleResolver,
      });
      runs.push({
        kind: "text",
        text,
        ...mergeRunFormatting(paraDefaults, formatting),
        pmStart: childPos,
        pmEnd: childPos + child.nodeSize,
      });
      return;
    }
    if (child.type.name === "hardBreak") {
      const breakAttrs = expectHardBreakAttrs(child);
      if (breakAttrs.breakType === "column") {
        if (_options.paragraphContext === "tableCell") {
          return;
        }
        if (
          flowBreaks &&
          !extractRunFormatting(effectiveMarks, theme, fontAlternates)
            .isDeletion
        ) {
          flowBreaks.push({
            kind: "column",
            pmStart: childPos,
            pmEnd: childPos + child.nodeSize,
          });
          return;
        }
      }
      runs.push({
        kind: "lineBreak",
        ...mergeRunFormatting(
          paraDefaults,
          extractRunFormatting(effectiveMarks, theme, fontAlternates),
        ),
        ...(breakAttrs.clear !== undefined ? { clear: breakAttrs.clear } : {}),
        pmStart: childPos,
        pmEnd: childPos + child.nodeSize,
      });
      return;
    }
    if (child.type.name === "tab") {
      const formatting = extractRunFormatting(
        effectiveMarks,
        theme,
        fontAlternates,
      );
      applyCharacterStyleToggleFormatting({
        formatting,
        marks: effectiveMarks,
        paragraphFormatting: pmAttrs.defaultTextFormatting,
        styleResolver: _options.styleResolver,
      });
      const run: TabRun = {
        kind: "tab",
        ...mergeRunFormatting(paraDefaults, formatting),
        pmStart: childPos,
        pmEnd: childPos + child.nodeSize,
      };
      runs.push(run);
      return;
    }
    if (child.type.name === "image" || child.type.name === "shape") {
      const attrs = laidOutImageAttrs(child, _options);
      if (
        attrs === undefined ||
        (!hasPaintableImageSource(attrs) &&
          !hasRelationshipBackedImageBox(attrs))
      ) {
        // Unsupported DrawingML shapes can survive the parser as image nodes
        // without a relationship target or authored extent. They have no
        // paintable payload; a 100x100 fallback box would incorrectly consume
        // paragraph flow. Relationship-backed package images keep their real
        // line box even when the browser cannot paint that image format.
        return;
      }
      const constrained = constrainImageToPage(
        attrs.width ?? 100,
        attrs.height ?? 100,
        _options.pageContentHeight,
      );
      // Lift tracked-change marks off the image node so an inserted/deleted
      // picture paints in the revision colour and resolves with the rest of
      // the change. eigenpal #641.
      const imageRunFormatting = extractRunFormatting(
        effectiveMarks,
        theme,
        fontAlternates,
      );
      if (attrs._docxRunFormatting?.hidden ?? imageRunFormatting.hidden) return;
      const run = buildImageRun(
        attrs,
        constrained,
        childPos,
        childPos + child.nodeSize,
        imageRunFormatting,
        _options.forceAnchorLayoutInCell,
      );
      if (!isInlinePictureRun(run)) {
        runs.push(run);
        return;
      }
      // A picture without run boundary marks carries its authored rPr on
      // the node. Keep reading live marks when the run has those too.
      const authored = attrs._docxRunFormatting;
      const positionHalfPoints =
        authored?.position ??
        _options.styleResolver.getRunStyleOwnProperties(authored?.styleId)
          ?.position;
      const baselineOffsetPx =
        imageRunFormatting.positionPx ??
        (positionHalfPoints === undefined
          ? paraDefaults.positionPx
          : halfPointsToPixels(positionHalfPoints));
      const layoutImage = baselineOffsetPx ? { ...run, baselineOffsetPx } : run;
      runs.push(layoutImage);
      return;
    }
    if (child.type.name === "structuredField") {
      let containsLayoutBreak = false;
      child.descendants((descendant) => {
        if (
          descendant.type.name === "pageBreakRun" ||
          descendant.type.name === "hardBreak"
        ) {
          containsLayoutBreak = true;
          return false;
        }
        return true;
      });
      if (containsLayoutBreak) {
        const fieldContentStart = childPos + 1;
        // The field carries the formatting of its first run: hidden there, it
        // hides nothing in the runs after it.
        const inheritedByResult = isHiddenText(effectiveMarks)
          ? effectiveMarks.filter(
              ({ type }) =>
                type.name !== "hidden" && type.name !== "characterStyle",
            )
          : effectiveMarks;
        // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
        child.forEach((fieldChild, fieldChildOffset) => {
          pushRunsForChild({
            child: fieldChild,
            childPos: fieldContentStart + fieldChildOffset,
            inheritedMarks: inheritedByResult,
            source: "field-result",
          });
        });
        return;
      }
    }
    if (child.type.name === "field" || child.type.name === "structuredField") {
      // Marks on the field node (bold/italic/underline applied to the
      // field result inside `<w:fldChar separate>...</w:fldChar end>`)
      // must propagate to the run formatting, otherwise complex REF
      // fields whose visible text was authored as underlined (e.g.
      // cross-references like "Exhibit A" / "Section 1.3" in NVCA-style
      // templates) render with no underline. Reuse the same extractor
      // text runs use.
      const attrs = expectFieldAttrs(child);
      const ft = attrs.fieldType;
      let mappedType: FieldRun["fieldType"] = "OTHER";
      if (ft === "PAGE") {
        mappedType = "PAGE";
      } else if (ft === "NUMPAGES") {
        mappedType = "NUMPAGES";
      } else if (ft === "DATE") {
        mappedType = "DATE";
      } else if (ft === "TIME") {
        mappedType = "TIME";
      }
      const extractedFieldFormatting = extractRunFormatting(
        effectiveMarks,
        theme,
        fontAlternates,
      );
      applyCharacterStyleToggleFormatting({
        formatting: extractedFieldFormatting,
        marks: effectiveMarks,
        paragraphFormatting: pmAttrs.defaultTextFormatting,
        styleResolver: _options.styleResolver,
      });
      if (inTocParagraph) {
        stripTocHyperlinkStyle(extractedFieldFormatting);
      }
      const fieldFormatting = markDefaultBlackTextColorSource(
        extractedFieldFormatting,
        paraDefaults,
      );
      // An `=` formula's nested operand fields are only told apart from its
      // own text by the source code runs, valid while the instruction is.
      const formula =
        attrs.instruction.trimStart().startsWith("=") &&
        attrs._docxFieldCode?.instruction === attrs.instruction
          ? fieldFormulaFromCode(attrs._docxFieldCode.runs)
          : undefined;
      const visibility: FieldResultVisibility =
        child.type.name === "structuredField"
          ? fieldResultVisibility(child)
          : { type: fieldFormatting.hidden ? "hidden" : "shown" };
      const result =
        _options.numberedRefResults?.get(child) ?? attrs.displayText;
      const partlyHidden =
        visibility.type === "partly" && result === attrs.displayText;
      const run: FieldRun = {
        kind: "field",
        fieldType: mappedType,
        instruction: attrs.instruction,
        ...(formula === undefined ? {} : { formula }),
        fallback: partlyHidden ? visibility.visible : result,
        ...(partlyHidden ? { partlyHiddenResult: result } : {}),
        ...(attrs.fieldResultIsFallback === true
          ? { resultShape: "checkbox" }
          : {}),
        ...(attrs.fldLock ? { fldLock: true } : {}),
        pmStart: childPos,
        pmEnd: childPos + child.nodeSize,
        ...fieldFormatting,
      };
      if (visibility.type === "hidden") run.hidden = true;
      else delete run.hidden;
      runs.push(run);
      return;
    }
    if (child.type.name === "math") {
      const attrs = expectMathAttrs(child);
      const plainText = attrs.plainText || "[equation]";
      const mathFormatting = extractRunFormatting(
        effectiveMarks,
        theme,
        fontAlternates,
      );
      const fontSize =
        sharedMathRunFontSize(attrs.ommlXml) ??
        mathFormatting.fontSize ??
        paraDefaults.fontSize;
      runs.push({
        kind: "math",
        display: attrs.display ?? "inline",
        ommlXml: attrs.ommlXml,
        plainText,
        mathLayout:
          _options.mathPresentation === "plain-text"
            ? undefined
            : projectMathLayout(attrs.ommlXml),
        italic: true,
        fontFamily: mathFormatting.fontFamily ?? "Cambria Math",
        ...(fontSize === undefined ? {} : { fontSize }),
        pmStart: childPos,
        pmEnd: childPos + child.nodeSize,
      });
      return;
    }
    if (child.type.name === "sdt") {
      const sdtInnerOffset = childPos + 1; // +1 for opening tag
      // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
      child.forEach((sdtChild, sdtChildOffset) => {
        pushRunsForChild({
          child: sdtChild,
          childPos: sdtInnerOffset + sdtChildOffset,
          inheritedMarks: effectiveMarks,
          source,
        });
      });
    }
  }

  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  node.forEach((child, childOffset) => {
    pushRunsForChild({
      child,
      childPos: offset + childOffset,
      source: "literal",
    });
  });

  const { defaultFont, defaultSize } = _options;
  if (defaultFont !== undefined || defaultSize !== undefined) {
    for (const run of runs) {
      switch (run.kind) {
        case "text":
        case "tab":
        case "renderedPageBreak":
        case "field":
        case "math":
        case "lineBreak":
          if (defaultFont !== undefined) {
            run.fontFamily ??= defaultFont;
          }
          if (defaultSize !== undefined) {
            run.fontSize ??= defaultSize;
          }
          break;
        case "image":
          break;
        default:
          run satisfies never;
      }
    }
  }

  return runs;
}
