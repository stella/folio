/**
 * Paragraph Parser - Parse paragraphs (w:p) with complete formatting
 *
 * A paragraph is the fundamental block-level element containing text runs,
 * hyperlinks, bookmarks, and fields.
 *
 * OOXML Reference:
 * - Paragraph: w:p
 * - Paragraph properties: w:pPr
 * - Content: runs, hyperlinks, bookmarks, fields
 */

import { panic } from "better-result";

import {
  PARAGRAPH_MARK_CHANGE_KINDS,
  paragraphMarkOf,
  REVIEW_CARRIERS,
} from "@stll/docx-core/model";
import { paragraphKeptCutsFromChanges } from "@stll/docx-core/ops";

import type {
  BookmarkEnd,
  BookmarkStart,
  ComplexField,
  Hyperlink,
  InlineSdt,
  InlineWrapper,
  MathEquation,
  MediaFile,
  Paragraph,
  ParagraphContent,
  ParagraphFormatting,
  ParagraphMarkChange,
  ParagraphMarkPropertyChange,
  ParagraphMarkRecord,
  ParagraphPropertyChange,
  RelationshipMap,
  Run,
  RunContent,
  SdtProperties,
  SimpleField,
  TextFormatting,
  Theme,
  TrackedChangeInfo,
  TrackedRunChange,
} from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import { isValidHexId } from "../utils/hexId";
import { attributeRemainder } from "./attributeRemainder";
import {
  parseBookmarkEnd as parseBookmarkEndFromModule,
  parseBookmarkStart as parseBookmarkStartFromModule,
} from "./bookmarkParser";
import {
  CAPTURE,
  type ChildHandlers,
  type ChildReader,
  dispatchChildrenWithContext,
  ownedElsewhere,
  transitionalNamespaceOf,
  withPreservedChildren,
} from "./containerChildren";
import { resolveDefaultParagraphStyle } from "./defaultParagraphStyle";
import { parseFieldType } from "./fieldParser";
import { type FieldState, fieldStateOf, parseFieldState } from "./fieldState";
import {
  foldListNumberFields,
  isListNumberField,
  isListNumberGapMarker,
  isTabOnlyRun,
} from "./foldedListNumberFields";
import {
  HYPERLINK_CHILD_HANDLERS,
  type HyperlinkChildContext,
  parseHyperlink as parseHyperlinkFromModule,
  parseHyperlinkShell,
} from "./hyperlinkParser";
import {
  EVERY_PARAGRAPH_CONTENT_IS_TRACKED_CHILD,
  holdsUnlinkableContent,
  isHyperlinkContent,
  isInlineSdtContent,
  isSimpleFieldContent,
  isTrackedChangeWrapperChild,
  linkedPieces,
  misplacedContentCount,
} from "./inlineWrapperContent";
import {
  INLINE_WRAPPER_ELEMENTS,
  inlineWrapperOf,
} from "./inlineWrapperParser";
import type { InlineWrapperElement } from "./inlineWrapperParser";
import {
  parseCopyOriginMarker,
  parseKeptCutMarker,
  parseMarkupRangeMarker,
  parseMoveBookmarkMarker,
} from "./markupRangeMarker";
import {
  computeListRendering,
  numberingLevelHasMarkerSlot,
} from "./numberingParser";
import type { NumberingMap } from "./numberingParser";
import {
  mergeParagraphNumbering,
  paragraphNumberingReferenceId,
  resolveParagraphNumbering,
} from "./numberingReference";
import {
  EMPTY_MARK_PROPERTIES_ATTRIBUTE,
  restoreEmptyMarkProperties,
} from "./paragraphMarkPropertyPresence";
import { parseParagraphProperties } from "./paragraphProperties";
import { assignParagraphPropertySource } from "./paragraphPropertySource";
import {
  commentParaIdAttribute,
  commentTextIdAttribute,
  isParagraphIdentityAttribute,
  paraIdAttribute,
  textIdAttribute,
} from "./paraIdAttribute";
import { paraIdInRange } from "./paraIdRangeNormalization";
import {
  preservedInlineCapture,
  preserveInlineChild,
  preserveRunChild,
  withLooseFieldMarkupPreserved,
} from "./preservedRunContent";
import { type PreviewLedger, standalonePreviewLedger } from "./previewBudget";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import {
  legacyKeptCutPiece,
  parseParagraphMarkResolutionJoin,
  parseParagraphPropertyChangeOwner,
  parseResolutionJoins,
  parseSplitResolutionPiece,
  splitPieceAttribute,
  type SplitResolutionPiece,
  versionOneKeptMarkers,
} from "./reviewResolutionProvenance";
import { consolidateParagraphContent } from "./runConsolidator";
import { parseRun, parseRunProperties, RUN_PROPERTY_OWNERS } from "./runParser";
import { runHoldsPayload } from "./runPayload";
import { omitsPreviousRunProperties } from "./runPropertyPresence";
import { captureSdtSiblingMarkers, parseSdtProperties } from "./sdtProperties";
import { parseSectionProperties } from "./sectionParser";
import { respelledElement } from "./serializer/capturedTextSpelling";
import {
  holdsSplitPiece,
  splitPieces,
  tagSplitPiece,
  withoutSplitPieces,
} from "./splitRevisionPieces";
import { hasAttributeAnySpelling } from "./strictNames";
import type { StyleMap } from "./styleParser";
import { scanRunForTextBoxDrawings } from "./textBoxParser";
import {
  parsePropertyChangeInfo,
  parseTrackedChangeInfo,
} from "./trackedChangeInfo";
import { readUnnamedParagraphId } from "./unnamedParagraphIds";
import { captureVerbatimXml } from "./verbatimCapture";
import { isVmlPictParsedByRunParser } from "./vmlImageParser";
import {
  cloneElement,
  findChild,
  findChildByNamespaceUri,
  findChildrenByNamespaceUri,
  findWordprocessingChild,
  getAttribute,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  mergeXmlnsDeclarations,
  parseBooleanElement,
  parseNumericAttribute,
  parseOnOffChild,
  selectAlternateContentBranch,
  WORDPROCESSINGML_NAMESPACE_URIS,
} from "./xmlParser";
import type { XmlElement } from "./xmlParser";

const FOLIO_REVIEW_HISTORY_NAMESPACES: ReadonlySet<string> = new Set([
  FOLIO_REVIEW_HISTORY_NAMESPACE,
]);

/**
 * Extract plain text from a math element (recursive text content extraction)
 */
function extractMathText(el: XmlElement): string {
  let text = "";
  if (el.type === "text" && typeof el.text === "string") {
    return el.text;
  }
  if (el.elements) {
    for (const child of el.elements) {
      // m:t elements contain the actual math text
      const childName = child.name?.replace(/^.*:/u, "") ?? "";
      if (childName === "t" && child.elements) {
        for (const t of child.elements) {
          if (t.type === "text" && typeof t.text === "string") {
            text += t.text;
          }
        }
      } else {
        text += extractMathText(child);
      }
    }
  }
  return text;
}
/**
 * Capture the authored paragraph properties separately from structural and
 * revision children, which have their own model fields and lifecycles.
 */
const captureParagraphPropertySource = (
  pPr: XmlElement,
  paragraph: Paragraph,
): string =>
  captureVerbatimXml(
    cloneElement(pPr, {
      elements: (pPr.elements ?? []).flatMap((child) => {
        if (child.type !== "element") {
          return [child];
        }
        const localName = getLocalName(child.name);
        if (
          WORDPROCESSINGML_NAMESPACE_URIS.has(child.namespaceUri ?? "") &&
          (localName === "sectPr" || localName === "pPrChange")
        ) {
          return [];
        }
        if (
          localName !== "rPr" ||
          !WORDPROCESSINGML_NAMESPACE_URIS.has(child.namespaceUri ?? "")
        ) {
          return [child];
        }
        const elements = (child.elements ?? []).filter((runProperty) => {
          if (runProperty.type !== "element") return true;
          const runPropertyName = getLocalName(runProperty.name);
          return (
            !WORDPROCESSINGML_NAMESPACE_URIS.has(
              runProperty.namespaceUri ?? "",
            ) ||
            (runPropertyName !== "rPrChange" &&
              !PARAGRAPH_MARK_CHANGE_KINDS.some(
                (kind) => kind === runPropertyName,
              ))
          );
        });
        // Removing sibling-owned revisions must not author an empty property set.
        if (
          paragraph.formatting?.runProperties === undefined &&
          elements.every(
            (element) =>
              element.type === "text" &&
              (element.text === undefined ||
                (typeof element.text === "string" &&
                  element.text.trim() === "")),
          )
        )
          return [];
        return [cloneElement(child, { elements })];
      }),
    }),
  );

// ============================================================================
// PARAGRAPH CONTENT PARSERS
// ============================================================================

const RENDERED_BREAK_INLINE_WRAPPERS = new Set([
  "hyperlink",
  "smartTag",
  "sdt",
  "sdtContent",
  "fldSimple",
  "customXml",
  "ins",
  "del",
  "moveFrom",
  "moveTo",
]);

const RENDERED_BREAK_NON_CONTENT_MARKERS = new Set([
  "pPr",
  "proofErr",
  "bookmarkStart",
  "bookmarkEnd",
  "commentRangeStart",
  "commentRangeEnd",
  "commentReference",
  "permStart",
  "permEnd",
  "rsidR",
  "sdtPr",
  "sdtEndPr",
  "smartTagPr",
]);

const RENDERED_BREAK_VISIBLE_RUN_CONTENT = new Set([
  "AlternateContent",
  "t",
  "tab",
  "br",
  "cr",
  "sym",
  "drawing",
  "pict",
  "object",
  "softHyphen",
  "noBreakHyphen",
  "fldChar",
  "instrText",
  "pgNum",
  "separator",
  "continuationSeparator",
  "footnoteRef",
  "endnoteRef",
  "footnoteReference",
  "endnoteReference",
  "ptab",
  "monthShort",
  "monthLong",
  "yearShort",
  "yearLong",
  "dayShort",
  "dayLong",
]);

function paragraphStartsWithRenderedPageBreak(node: XmlElement): boolean {
  type VisitResult = "forced" | "visible" | "continue";
  let sawRenderedPageBreak = false;

  const visit = (element: XmlElement): VisitResult => {
    for (const child of getChildElements(element)) {
      const childName = getLocalName(child.name);
      if (RENDERED_BREAK_NON_CONTENT_MARKERS.has(childName)) {
        continue;
      }
      if (childName === "lastRenderedPageBreak") {
        sawRenderedPageBreak = true;
        continue;
      }
      if (childName === "r") {
        for (const runChild of getChildElements(child)) {
          const runChildName = getLocalName(runChild.name);
          if (runChildName === "rPr") {
            continue;
          }
          if (runChildName === "lastRenderedPageBreak") {
            sawRenderedPageBreak = true;
            continue;
          }
          if (
            runChildName === "br" &&
            getAttribute(runChild, "w", "type") === "page"
          ) {
            return "forced";
          }
          if (RENDERED_BREAK_VISIBLE_RUN_CONTENT.has(runChildName)) {
            return "visible";
          }
        }
        continue;
      }
      if (RENDERED_BREAK_INLINE_WRAPPERS.has(childName)) {
        const result = visit(child);
        if (result !== "continue") {
          return result;
        }
        continue;
      }
      return "continue";
    }
    return "continue";
  };

  const outcome = visit(node);
  if (outcome === "forced") {
    // A hard break is structural content, not Word's cached pagination metadata.
    // Treating it as both makes a following w:lastRenderedPageBreak advance the
    // advisory page target twice.
    return sawRenderedPageBreak;
  }
  return outcome === "visible" && sawRenderedPageBreak;
}

type TrackedChangeParseContext = "default" | "deletion";
type TrackedChangeWrapperType =
  "insertion" | "deletion" | "moveFrom" | "moveTo";

/**
 * How each revision's content is read. A deletion's runs spell their text
 * `w:delText` (ISO/IEC 29500-1 §17.3.3.7), read here as the text it stands
 * for. A move source's runs spell it `w:t` (§17.13.5.22), which that reading
 * leaves as it is; it also accepts the `w:delText` some writers put there, so
 * both spellings give the same model, which the serializer writes as `w:t`.
 */
const TRACKED_CHANGE_PARSE_CONTEXT = {
  insertion: "default",
  deletion: "deletion",
  moveFrom: "deletion",
  moveTo: "default",
} as const satisfies Record<
  TrackedChangeWrapperType,
  TrackedChangeParseContext
>;

function replaceLocalName(name: string | undefined, localName: string): string {
  if (!name) {
    return `w:${localName}`;
  }
  const colonIndex = name.indexOf(":");
  if (colonIndex === -1) {
    return localName;
  }
  return `${name.slice(0, colonIndex + 1)}${localName}`;
}

function normalizeDeletionContentElement(node: XmlElement): XmlElement {
  if (node.type !== "element") {
    return node;
  }

  const localName = getLocalName(node.name);
  let mappedName = node.name;

  if (localName === "delText") {
    mappedName = replaceLocalName(node.name, "t");
  } else if (localName === "delInstrText") {
    mappedName = replaceLocalName(node.name, "instrText");
  }

  return cloneElement(node, {
    ...(mappedName !== undefined ? { name: mappedName } : {}),
    ...(node.elements
      ? { elements: node.elements.map(normalizeDeletionContentElement) }
      : {}),
  });
}

export function parseParagraphPropertyChanges(
  pPr: XmlElement | null,
  theme: DeepReadonly<Theme> | null,
  currentFormatting: ParagraphFormatting | undefined,
): ParagraphPropertyChange[] | undefined {
  if (!pPr) {
    return undefined;
  }

  const changes = findChildrenByNamespaceUri(
    pPr,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "pPrChange",
  ).map((changeElement): ParagraphPropertyChange => {
    const previousPPr = findChildByNamespaceUri(
      changeElement,
      WORDPROCESSINGML_NAMESPACE_URIS,
      "pPr",
    );
    const previousFormatting = parseParagraphProperties(previousPPr, theme);
    const change: ParagraphPropertyChange = {
      type: "paragraphPropertyChange",
      info: parsePropertyChangeInfo(changeElement),
    };
    const { resolvesWith } = parseParagraphPropertyChangeOwner(changeElement);
    if (resolvesWith !== undefined) change.resolvesWith = resolvesWith;
    if (previousFormatting !== undefined) {
      change.previousFormatting = previousFormatting;
    }
    if (currentFormatting !== undefined) {
      change.currentFormatting = currentFormatting;
    }
    return change;
  });

  return changes.length > 0 ? changes : undefined;
}

/**
 * Parse `<w:pPr><w:rPr><w:ins/>` or `<w:del/>` — the OOXML paragraph-mark
 * tracked-change marker (ECMA-376 §17.13.5). Returns undefined when none is
 * present.
 *
 * An added mark (`w:ins` or `w:moveTo`) is the mark's own record, and a
 * `w:del` or `w:moveFrom` beside it is a later removal of that break. Every
 * record stands on the mark, those saying the same thing twice included.
 */
function parseParagraphMarkChange(
  pPr: XmlElement | null,
): ParagraphMarkChange | undefined {
  if (!pPr) {
    return undefined;
  }
  const rPr = findChildByNamespaceUri(
    pPr,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "rPr",
  );
  if (!rPr) {
    return undefined;
  }
  const records = markRecordElements(rPr).map((element) => ({
    element,
    record: parseMarkRecord(element),
  }));
  const mark = paragraphMarkOf(records.map(({ record }) => record));
  const own = records.find(({ record }) => record.info === mark?.info);
  return mark === undefined || own === undefined
    ? undefined
    : { ...mark, ...parseParagraphMarkResolutionJoin(own.element.source) };
}

const isMarkChangeKind = (name: string): name is ParagraphMarkRecord["kind"] =>
  PARAGRAPH_MARK_CHANGE_KINDS.some((kind) => kind === name);

type MarkRecordElement = {
  kind: ParagraphMarkRecord["kind"];
  source: XmlElement;
};

/**
 * Every mark revision run properties state, repeats included, in source order.
 * Driven by the kinds themselves, so a kind the model gains cannot be one the
 * parser silently drops.
 */
const markRecordElements = (
  properties: XmlElement | null,
): MarkRecordElement[] =>
  getChildElements(properties).flatMap((source) => {
    const kind = getLocalName(source.name);
    const namespace = getNamespaceUri(source);
    return isMarkChangeKind(kind) &&
      (namespace === undefined ||
        WORDPROCESSINGML_NAMESPACE_URIS.has(namespace))
      ? [{ kind, source }]
      : [];
  });

const parseMarkRecord = ({
  kind,
  source,
}: MarkRecordElement): ParagraphMarkRecord => ({
  kind,
  info: parseTrackedChangeInfo(source),
});

export const parseParagraphMarkPropertyChange = (
  pPr: XmlElement,
  theme: DeepReadonly<Theme> | null,
): ParagraphMarkPropertyChange | undefined => {
  const change = findChild(findChild(pPr, "w", "rPr"), "w", "rPrChange");
  if (change === null) return undefined;
  const previous = findChild(change, "w", "rPr");
  const oldRun = parseRunProperties(
    previous,
    theme,
    RUN_PROPERTY_OWNERS.paragraphMarkOriginal,
  );
  let runProperties = previous === null ? undefined : (oldRun ?? {});
  if (
    omitsPreviousRunProperties(change) &&
    (oldRun === undefined || Object.keys(oldRun).length === 0)
  )
    runProperties = undefined;
  const runInWithNext = parseOnOffChild(previous, "w", "specVanish");
  const info = parsePropertyChangeInfo(change);
  const type = "paragraphMarkPropertyChange";
  const records = markRecordElements(previous).map(parseMarkRecord);
  const earlier = records.length === 0 ? {} : { previousMarkRecords: records };
  if (runProperties === undefined && runInWithNext === undefined)
    return { type, info, ...earlier };
  return {
    type,
    info,
    ...earlier,
    previousFormatting: {
      ...(runProperties === undefined ? {} : { runProperties }),
      ...(runInWithNext === undefined ? {} : { runInWithNext }),
    },
  };
};

type PushTrackedChangeWrapperParams = {
  contents: ParagraphContent[];
  type: TrackedChangeWrapperType;
  info: TrackedChangeInfo;
  resolutionJoins?: TrackedRunChange["resolutionJoins"];
  content: readonly TrackedRunChange["content"][number][];
  preserveEmpty?: boolean;
  /** Which piece of a change written as several elements this one is. */
  split?: SplitResolutionPiece | undefined;
};

function pushTrackedChangeWrapper(
  params: PushTrackedChangeWrapperParams,
): void {
  const before = params.contents.length;
  pushTrackedChangeWrapperRecord(params);
  const pushed = params.contents.at(-1);
  if (
    params.split !== undefined &&
    params.contents.length > before &&
    pushed !== undefined
  )
    splitPieces.set(pushed, params.split);
}

function pushTrackedChangeWrapperRecord({
  contents,
  type,
  info,
  resolutionJoins,
  content,
  preserveEmpty = false,
}: PushTrackedChangeWrapperParams): void {
  if (content.length === 0 && !preserveEmpty) {
    return;
  }
  const provenance = resolutionJoins === undefined ? {} : { resolutionJoins };

  if (type === "insertion") {
    contents.push({
      type: "insertion",
      info,
      content: [...content],
      ...provenance,
    });
    return;
  }

  if (type === "deletion") {
    contents.push({
      type: "deletion",
      info,
      content: [...content],
      ...provenance,
    });
    return;
  }

  if (type === "moveFrom") {
    contents.push({
      type: "moveFrom",
      info,
      content: [...content],
      ...provenance,
    });
    return;
  }

  contents.push({ type: "moveTo", info, content: [...content], ...provenance });
}

type PushTrackedChangeSegmentsParams = {
  contents: ParagraphContent[];
  type: TrackedChangeWrapperType;
  info: TrackedChangeInfo;
  resolutionJoins?: TrackedRunChange["resolutionJoins"];
  parsedContent: readonly ParagraphContent[];
  split?: SplitResolutionPiece | undefined;
};

function pushTrackedChangeSegments({
  contents,
  type,
  info,
  resolutionJoins,
  parsedContent,
  split,
}: PushTrackedChangeSegmentsParams): void {
  // A tracked change is read whole: every paragraph content kind is a tracked
  // change child, which the build asserts, so its joins always have the one
  // wrapper they describe.
  const content: TrackedRunChange["content"] = [];
  for (const item of parsedContent) {
    if (
      !EVERY_PARAGRAPH_CONTENT_IS_TRACKED_CHILD ||
      !isTrackedChangeWrapperChild(item)
    )
      panic(
        `A ${item.type} is not a tracked change child; the invariant that every paragraph content kind is one broke.`,
      );
    content.push(item);
  }
  pushTrackedChangeWrapper({
    contents,
    type,
    info,
    resolutionJoins,
    content,
    preserveEmpty: true,
    ...(split === undefined ? {} : { split }),
  });
}

type PushInlineSdtSegmentsParams = {
  contents: ParagraphContent[];
  properties: SdtProperties;
  parsedContent: readonly ParagraphContent[];
};

function pushInlineSdtSegments({
  contents,
  properties,
  parsedContent,
}: PushInlineSdtSegmentsParams): void {
  if (!parsedContent.some(isInlineSdtContent)) {
    contents.push({
      type: "inlineSdt",
      properties,
      content: [],
    });
    contents.push(...parsedContent);
    return;
  }

  const segment: InlineSdt["content"] = [];

  const pushSegment = (): void => {
    if (segment.length === 0) {
      return;
    }

    contents.push({
      type: "inlineSdt",
      properties,
      content: [...segment],
    });
    segment.length = 0;
  };

  for (const content of parsedContent) {
    if (isInlineSdtContent(content)) {
      segment.push(content);
      continue;
    }

    pushSegment();
    contents.push(content);
  }

  pushSegment();
}

/**
 * Parse hyperlink element (w:hyperlink)
 *
 * Delegates to hyperlinkParser module which resolves URLs via relationships.
 */
function parseHyperlink(
  node: XmlElement,
  rels: RelationshipMap | null,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  media: Map<string, MediaFile> | null,
  rootXmlns: Record<string, string>,
  previews: PreviewLedger,
): Hyperlink {
  return parseHyperlinkFromModule(
    node,
    rels,
    styles,
    theme,
    media,
    rootXmlns,
    previews,
  );
}

/**
 * The four `CT_RunTrackChange` wrappers a `w:hyperlink` may hold.
 *
 * What to *do* with each is the dispatcher's handler map; this set only
 * answers whether the link needs segmenting at all, which decides between one
 * link and a sequence of links and revisions.
 */
const HYPERLINK_REVISION_WRAPPERS: ReadonlySet<string> = new Set([
  "del",
  "ins",
  "moveFrom",
  "moveTo",
]);

const OMML_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/math";

/**
 * An OMML element as an equation, or nothing when the child is not one.
 *
 * `m:oMathPara` is the display form and `m:oMath` the inline one. The rest of
 * `m:EG_OMathMathElements` — `m:f`, `m:acc`, `m:rad` and their siblings — the
 * schema admits wherever `m:oMath` is admitted, so `<w:ins><m:f/></w:ins>` is
 * a tracked insertion of a fraction with no `m:oMath` around it. None of them
 * carries structure the editable model holds, so all travel as the markup
 * they arrived as.
 */
const mathContentOf = (child: XmlElement): MathEquation | undefined => {
  const namespace = getNamespaceUri(child);
  // A Strict package spells the maths namespace under `purl.oclc.org`, and an
  // equation is an equation in either class.
  if (
    namespace === undefined ||
    transitionalNamespaceOf(namespace) !== OMML_NAMESPACE
  ) {
    return undefined;
  }
  const equation: MathEquation = {
    type: "mathEquation",
    display: getLocalName(child.name) === "oMathPara" ? "block" : "inline",
    ommlXml: captureVerbatimXml(child),
  };
  const plainText = extractMathText(child);
  if (plainText) {
    equation.plainText = plainText;
  }
  return equation;
};

/** The link's revision-segmenting walk: the link's own, plus where it records a revision. */
type HyperlinkRevisionWalk = HyperlinkChildContext & {
  items: (Hyperlink["children"][number] | HoistedRevision)[];
  linkOver: (
    linkChildren: readonly Hyperlink["children"][number][],
  ) => Hyperlink;
};

/**
 * Whether a transparent wrapper read inside a link's revision holds content
 * the link cannot hold. The walk under the revision reads the paragraph's
 * map, so a `w:dir` there may hold an equation or a nested revision; kept in
 * the link, the editor would have nowhere to put it. A piece the serializer
 * split around a lifted link is put back below the link by its tag instead.
 */
const holdsUnlinkable = (item: ParagraphContent): boolean =>
  !splitPieces.has(item) && holdsUnlinkableContent(item);

/** Preserve a link across nested revision owners, rather than dropping its shell. */
const linkedRevisionContent = (
  wrapped: readonly ParagraphContent[],
  linkOver: (children: readonly Hyperlink["children"][number][]) => Hyperlink,
): TrackedRunChange["content"] => {
  const content: TrackedRunChange["content"] = [];
  let linked: Hyperlink["children"][number][] = [];
  const flushLinked = (): void => {
    if (linked.length === 0) return;
    // Reattaching the link completes this ownership boundary. Restore any
    // lifted ancestors now, before a surrounding revision consumes them.
    const restored = sinkLiftedLink(linkOver(linked));
    if (!isTrackedChangeWrapperChild(restored))
      return panic("A restored hyperlink must remain tracked inline content");
    content.push(restored);
    linked = [];
  };
  for (const item of wrapped) {
    if (isHyperlinkContent(item) && !holdsUnlinkable(item)) {
      linked.push(item);
      continue;
    }
    flushLinked();
    switch (item.type) {
      // The wrapper owns the link's pieces, as a revision does: the link is
      // put back around what it can hold inside the wrapper, and the rest
      // stays in the wrapper beside it.
      case "inlineWrapper":
        content.push({
          ...item,
          content: linkedRevisionContent(item.content, linkOver),
        });
        break;
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo": {
        const relinked = {
          ...item,
          content: linkedRevisionContent(item.content, linkOver),
        };
        // The rebuilt wrapper is still the piece the element said it was.
        const split = splitPieces.get(item);
        if (split !== undefined) {
          splitPieces.set(relinked, split);
          if (split.pieces === 1) joinedOwners.add(relinked);
        }
        content.push(relinked);
        break;
      }
      case "inlineSdt":
        return panic(
          "An SDT under a hyperlink must retain its opaque source span",
        );
      default:
        if (isTrackedChangeWrapperChild(item)) content.push(item);
        break;
    }
  }
  flushLinked();
  return content;
};

const hoistRevision =
  (wrapper: TrackedChangeWrapperType): ChildReader<HyperlinkRevisionWalk> =>
  (
    child,
    { styles, theme, rels, media, previews, inScopeXmlns, items, linkOver },
  ) => {
    const wrapped = parseParagraphContents(
      child,
      styles,
      theme,
      null,
      rels,
      media,
      previews,
      TRACKED_CHANGE_PARSE_CONTEXT[wrapper],
      inScopeXmlns,
      "hyperlink",
    );
    const split = parseSplitResolutionPiece(child);
    // A lifted piece still owns its link when that link has no children.
    const content =
      wrapped.length === 0 && split !== undefined
        ? [linkOver([])]
        : linkedRevisionContent(wrapped, linkOver);
    // A change written whole inside the link carries its joins itself.
    const resolutionJoins = parseResolutionJoins(child);
    items.push({
      type: "hoistedRevision",
      wrapper,
      info: parseTrackedChangeInfo(child),
      content,
      ...(split === undefined ? {} : { split }),
      ...(resolutionJoins === undefined ? {} : { resolutionJoins }),
    });
  };

const HYPERLINK_REVISION_HOISTING_HANDLERS = {
  ...HYPERLINK_CHILD_HANDLERS,
  ins: hoistRevision("insertion"),
  del: hoistRevision("deletion"),
  moveFrom: hoistRevision("moveFrom"),
  moveTo: hoistRevision("moveTo"),
} as const satisfies ChildHandlers<"w:hyperlink", HyperlinkRevisionWalk>;

/**
 * Whether a link holds a tracked change inside one of `containers`, at any
 * depth in the same paragraph.
 */
const holdsRevisionIn = (
  element: XmlElement,
  containers: ReadonlySet<string>,
  isContained = false,
): boolean =>
  getChildElements(element).some((child) => {
    const name = wordprocessingNameOf(child);
    if (name === "p") return false;
    return (
      (isContained && HYPERLINK_REVISION_WRAPPERS.has(name)) ||
      holdsRevisionIn(child, containers, isContained || containers.has(name))
    );
  });

const wordprocessingNameOf = (element: XmlElement): string =>
  WORDPROCESSINGML_NAMESPACE_URIS.has(element.namespaceUri ?? "")
    ? getLocalName(element.name)
    : "";

const LINKED_CONTROL_ELEMENTS: ReadonlySet<string> = new Set(["sdt"]);

const LINKED_WRAPPER_ELEMENTS: ReadonlySet<string> = new Set(
  INLINE_WRAPPER_ELEMENTS,
);

/** Whether a link's runs, directly or inside its transparent wrappers, hold a field character. */
const holdsFieldCharacter = (children: readonly XmlElement[]): boolean =>
  children.some((child) => {
    const name = getLocalName(child.name);
    if (name === "r") return findWordprocessingChild(child, "fldChar") !== null;
    return (
      LINKED_WRAPPER_ELEMENTS.has(name) &&
      holdsFieldCharacter(getChildElements(child))
    );
  });

/** Whether link content holds a complex field, directly or inside its wrappers. */
const holdsComplexField = (items: readonly ParagraphContent[]): boolean =>
  items.some(
    (item) =>
      item.type === "complexField" ||
      (item.type === "inlineWrapper" && holdsComplexField(item.content)),
  );

/**
 * A link holding a complex field, read with the paragraph's field scan so a
 * field whose `begin` and `end` are both inside the link is one child.
 *
 * A table of contents entry is one link over the heading text,
 * a tab and the `PAGEREF` page number. The link reads its runs one at a time,
 * which would leave the page number's field characters as loose runs. A field
 * the link does not close stays as the loose runs it was read as, and so does
 * the whole link when the scan returns anything a link cannot hold. A field
 * inside one of the link's transparent wrappers reads as a field too, as it
 * does when a revision inside the link holds that wrapper.
 */
const linkWithFields = (
  node: XmlElement,
  children: readonly XmlElement[],
  rels: RelationshipMap | null,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  media: Map<string, MediaFile> | null,
  rootXmlns: Record<string, string>,
  previews: PreviewLedger,
): Hyperlink | undefined => {
  if (!holdsFieldCharacter(children)) return undefined;
  const contents = parseParagraphContents(
    node,
    styles,
    theme,
    null,
    rels,
    media,
    previews,
    "default",
    rootXmlns,
    "hyperlink",
  );
  const linked: Hyperlink["children"][number][] = [];
  for (const item of contents) if (isHyperlinkContent(item)) linked.push(item);
  if (
    linked.length !== contents.length ||
    linked.some(holdsUnlinkableContent) ||
    !holdsComplexField(linked)
  ) {
    // The link is read the plain way instead: what this read built spends no
    // preview allowance.
    previews.release(contents);
    return undefined;
  }
  return { ...parseHyperlinkShell(node, rels), children: linked };
};

/**
 * A `w:hyperlink` as paragraph content, with any revision wrapper it holds
 * hoisted around it.
 *
 * OOXML nests `w:ins`/`w:del` INSIDE `w:hyperlink`; the model nests the
 * hyperlink inside the revision, because a revision is the unit a redline
 * reads and a link that is half deleted is two links to it. This is the exact
 * inverse of what the serializer writes, so a package survives the round trip.
 */
function parseHyperlinkParagraphContents(
  node: XmlElement,
  rels: RelationshipMap | null,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  media: Map<string, MediaFile> | null,
  rootXmlns: Record<string, string>,
  previews: PreviewLedger,
): ParagraphContent[] {
  if (parseSplitResolutionPiece(node)?.pieces === 1) {
    const inner = parseParagraphContents(
      node,
      styles,
      theme,
      null,
      rels,
      media,
      previews,
      "default",
      rootXmlns,
      "hyperlink",
    );
    const shell = parseHyperlinkShell(node, rels);
    const restored = restoreLiftedShell(inner, (content) =>
      content.every(isHyperlinkContent)
        ? { ...shell, children: content }
        : undefined,
    );
    if (restored) return [restored];
    previews.release(inner);
  }
  const children = getChildElements(node);
  // Wrappers folio split around the link are put back by their marks.
  const isSplit =
    splitPieceAttribute(node) !== undefined || holdsSplitPiece(node);
  if (
    holdsRevisionIn(node, LINKED_CONTROL_ELEMENTS) ||
    (!isSplit && holdsRevisionIn(node, LINKED_WRAPPER_ELEMENTS))
  ) {
    // A link keeps a control, and a change in a wrapper, as markup: the change
    // would be out of the review. They are read as the paragraph reads them
    // and hold the link's pieces instead.
    return linkedPieces(
      parseHyperlinkShell(node, rels),
      parseParagraphContents(
        node,
        styles,
        theme,
        null,
        rels,
        media,
        previews,
        "default",
        rootXmlns,
      ),
    );
  }
  if (
    !children.some((child) =>
      HYPERLINK_REVISION_WRAPPERS.has(getLocalName(child.name)),
    )
  ) {
    const linkedFields = linkWithFields(
      node,
      children,
      rels,
      styles,
      theme,
      media,
      rootXmlns,
      previews,
    );
    if (linkedFields !== undefined) return [linkedFields];
    return [
      parseHyperlink(node, rels, styles, theme, media, rootXmlns, previews),
    ];
  }

  const inScopeXmlns = mergeXmlnsDeclarations(rootXmlns, node);
  const shell = parseHyperlinkShell(node, rels);
  const linkOver = (
    linkChildren: readonly Hyperlink["children"][number][],
  ): Hyperlink => ({
    ...shell,
    children: [...linkChildren],
  });

  // The walk is flat and the segmenting happens after it, so the dispatcher's
  // sink can index an undeclared child against one list rather than against
  // whichever segment happened to be open when it was read.
  const items: (Hyperlink["children"][number] | HoistedRevision)[] = [];
  const preserved = dispatchChildrenWithContext({
    element: node,
    container: "w:hyperlink",
    capturePosition: () => items.length,
    handlers: HYPERLINK_REVISION_HOISTING_HANDLERS,
    context: {
      push: (child: Hyperlink["children"][number]) => {
        items.push(child);
      },
      styles,
      theme,
      rels,
      media,
      previews,
      inScopeXmlns,
      items,
      linkOver,
    },
  });

  const contents: ParagraphContent[] = [];
  let plain: Hyperlink["children"][number][] = [];
  const flushPlain = (): void => {
    if (plain.length > 0) {
      contents.push(linkOver(plain));
      plain = [];
    }
  };

  for (const item of withPreservedChildren(
    items,
    preserved,
    preservedInlineCapture,
  )) {
    if (item.type !== "hoistedRevision") {
      plain.push(item);
      continue;
    }
    flushPlain();
    pushTrackedChangeWrapper({
      contents,
      type: item.wrapper,
      info: item.info,
      content: item.content,
      preserveEmpty: true,
      split: item.split,
      resolutionJoins: item.resolutionJoins,
    });
  }
  flushPlain();

  return contents;
}

/**
 * A `CT_RunTrackChange` read out of a `w:hyperlink`, before it is hoisted
 * around the link.
 *
 * OOXML nests the revision inside the link and the model nests the link
 * inside the revision, so the two cannot be built in one pass: the walk
 * records the revision in source order and the segmenting loop turns it into
 * the wrapper.
 */
type HoistedRevision = {
  type: "hoistedRevision";
  wrapper: TrackedChangeWrapperType;
  info: TrackedChangeInfo;
  content: readonly TrackedRunChange["content"][number][];
  split?: SplitResolutionPiece;
  resolutionJoins?: TrackedRunChange["resolutionJoins"];
};

/**
 * Parse bookmark start (w:bookmarkStart)
 * Delegates to bookmarkParser module.
 */
function parseBookmarkStart(node: XmlElement): BookmarkStart {
  return { ...parseBookmarkStartFromModule(node), ...parseKeptCutMarker(node) };
}

/**
 * Parse bookmark end (w:bookmarkEnd)
 * Delegates to bookmarkParser module.
 */
function parseBookmarkEnd(node: XmlElement): BookmarkEnd {
  return { ...parseBookmarkEndFromModule(node), ...parseKeptCutMarker(node) };
}

/**
 * Parse simple field (w:fldSimple)
 */
function parseSimpleField(
  node: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  rootXmlns: Record<string, string>,
  previews: PreviewLedger,
): SimpleField {
  const instruction = getAttribute(node, "w", "instr") ?? "";
  const fieldType = parseFieldType(instruction);

  const field: SimpleField = {
    type: "simpleField",
    instruction,
    fieldType,
    content: [],
    ...parseFieldState(node),
  };

  // Parse display content without changing its authored field form.
  //
  // `CT_SimpleField` is `EG_PContent` plus `w:fldData`, so a field's cached
  // result may hold everything a paragraph may: a bookmark around the result,
  // a proofing error, a nested revision. folio models runs, links, transparent wrappers and revisions;
  // the rest is markup it carries at its source position rather than markup
  // it drops.
  const inScopeXmlns = mergeXmlnsDeclarations(rootXmlns, node);
  const content: SimpleField["content"] = [];
  const preserved = dispatchChildrenWithContext({
    element: node,
    container: "w:fldSimple",
    capturePosition: () => content.length,
    handlers: SIMPLE_FIELD_CHILD_HANDLERS,
    context: {
      push: (child: SimpleField["content"][number]) => {
        content.push(child);
      },
      styles,
      theme,
      rels,
      media,
      previews,
      inScopeXmlns,
    },
  });
  const joined = joinSplitRevisionPieces(
    withPreservedChildren(content, preserved, preservedInlineCapture),
  );
  if (!joined.every(isSimpleFieldContent))
    return panic("A rejoined field revision must be a field child");
  field.content = joined;

  return field;
}

/** What {@link SIMPLE_FIELD_CHILD_HANDLERS} needs to read one child of a field. */
type SimpleFieldChildContext = {
  /** Where a parsed or captured child lands, in source order. */
  push: (child: SimpleField["content"][number]) => void;
  styles: StyleMap | null;
  theme: DeepReadonly<Theme> | null;
  rels: RelationshipMap | null;
  media: Map<string, MediaFile> | null;
  previews: PreviewLedger;
  inScopeXmlns: Record<string, string>;
};

/** A transparent wrapper the field holds, read as the wrapper it is. */
const fieldInlineWrapper =
  (element: InlineWrapperElement): ChildReader<SimpleFieldChildContext> =>
  (child, context) => {
    context.push(parseFieldInlineWrapper(element, child, context));
  };

/** Read a field's revision with the same ownership rules as a paragraph revision. */
const fieldTrackedChange =
  (type: TrackedChangeWrapperType): ChildReader<SimpleFieldChildContext> =>
  (child, { push, styles, theme, rels, media, previews, inScopeXmlns }) => {
    const parsedContent = parseParagraphContents(
      child,
      styles,
      theme,
      null,
      rels,
      media,
      previews,
      TRACKED_CHANGE_PARSE_CONTEXT[type],
      inScopeXmlns,
    );
    // Field children outside the typed revision model keep their authored XML.
    // Do not hoist their boundaries into a container that cannot carry them.
    if (
      parsedContent.length === 0 ||
      !parsedContent.every(isTrackedChangeWrapperChild)
    ) {
      push(preserveInlineChild(child));
      return;
    }
    const contents: ParagraphContent[] = [];
    pushTrackedChangeWrapper({
      contents,
      type,
      info: parseTrackedChangeInfo(child),
      resolutionJoins: parseResolutionJoins(child),
      split: parseSplitResolutionPiece(child),
      content: parsedContent,
      preserveEmpty: true,
    });
    for (const content of contents) {
      if (!isSimpleFieldContent(content))
        panic("A parsed field revision must be a field child");
      push(content);
    }
  };

/**
 * What a `w:fldSimple` does with every child its content model declares.
 *
 * The field's typed content is narrower than EG_PContent. Transparent wrappers
 * hold paragraph content instead and recurse through the paragraph dispatcher.
 */
const SIMPLE_FIELD_CHILD_HANDLERS = {
  r: (child, { push, styles, theme, rels, media, previews, inScopeXmlns }) => {
    const run = parseRun(
      child,
      styles,
      theme,
      rels,
      media,
      inScopeXmlns,
      previews,
    );
    // Unlike an inline wrapper, SimpleField cannot hold the point reference
    // lifted from its run. Preserve that run instead of losing the reference.
    if (commentReferenceIdsOf(child).length > 0) {
      push({ ...preserveInlineChild(child), text: getRunText(run) });
      return;
    }
    push(run);
  },
  hyperlink: (
    child,
    { push, styles, theme, rels, media, previews, inScopeXmlns },
  ) => {
    for (const content of parseHyperlinkParagraphContents(
      child,
      rels,
      styles,
      theme,
      media,
      inScopeXmlns,
      previews,
    )) {
      if (!isSimpleFieldContent(content))
        panic("A parsed field hyperlink must be a field child");
      push(content);
    }
  },

  // The transparent wrappers, read as the wrappers they are: a cached field
  // result written inside a `w:dir` keeps its runs editable.
  bdo: fieldInlineWrapper("bdo"),
  dir: fieldInlineWrapper("dir"),
  customXml: fieldInlineWrapper("customXml"),
  smartTag: fieldInlineWrapper("smartTag"),

  bookmarkEnd: CAPTURE,
  bookmarkStart: CAPTURE,
  commentRangeEnd: CAPTURE,
  commentRangeStart: CAPTURE,
  customXmlDelRangeEnd: CAPTURE,
  customXmlDelRangeStart: CAPTURE,
  customXmlInsRangeEnd: CAPTURE,
  customXmlInsRangeStart: CAPTURE,
  customXmlMoveFromRangeEnd: CAPTURE,
  customXmlMoveFromRangeStart: CAPTURE,
  customXmlMoveToRangeEnd: CAPTURE,
  customXmlMoveToRangeStart: CAPTURE,
  del: fieldTrackedChange("deletion"),
  // The field's own custom data (`CT_Text`), meaningful only to the
  // producer that wrote it, so it travels as the bytes it arrived as.
  fldData: CAPTURE,
  fldSimple: (child, { push }) => {
    push(preserveInlineChild(child));
  },
  ins: fieldTrackedChange("insertion"),
  moveFrom: fieldTrackedChange("moveFrom"),
  moveFromRangeEnd: CAPTURE,
  moveFromRangeStart: CAPTURE,
  moveTo: fieldTrackedChange("moveTo"),
  moveToRangeEnd: CAPTURE,
  moveToRangeStart: CAPTURE,
  permEnd: CAPTURE,
  permStart: CAPTURE,
  proofErr: CAPTURE,
  sdt: CAPTURE,
  subDoc: CAPTURE,
} as const satisfies ChildHandlers<"w:fldSimple", SimpleFieldChildContext>;

/**
 * A transparent wrapper a simple field holds, with the content the field holds.
 *
 * Its model admits ordinary paragraph content, even when the field's own
 * direct-child model does not. Use the paragraph dispatcher so run-owned point
 * references and other admitted children keep their authored wrapper.
 */
const parseFieldInlineWrapper = (
  element: InlineWrapperElement,
  node: XmlElement,
  context: SimpleFieldChildContext,
): InlineWrapper | TrackedRunChange => {
  const wrapper = inlineWrapperOf(
    element,
    node,
    parseParagraphContents(
      node,
      context.styles,
      context.theme,
      null,
      context.rels,
      context.media,
      context.previews,
      "default",
      context.inScopeXmlns,
    ),
  );
  return restoreInlineWrapper(node, wrapper);
};

const restoreInlineWrapper = (
  child: XmlElement,
  wrapper: InlineWrapper,
): InlineWrapper | TrackedRunChange => {
  if (
    parseSplitResolutionPiece(child)?.pieces === 1 &&
    (wrapper.kind === "customXml" || wrapper.content.some(hasCustomXml))
  ) {
    const restored = restoreLiftedShell(wrapper.content, (content) => ({
      ...wrapper,
      content,
    }));
    if (restored) return restored;
  }
  tagSplitPiece(child, wrapper);
  return wrapper;
};

/**
 * Whether a run is worth keeping once it has been parsed.
 *
 * This asks the model. A keep rule that reads the source element and a writer
 * that reads the model can only agree while the model is complete, and the
 * disagreement is a two-save oscillation rather than a loss: the first save
 * writes a run whose payload the model never held, the next parse drops that
 * run, and the second save differs from the first. Every unmodelled run child
 * now reaches `content` as a preserved capture, so {@link runHoldsPayload},
 * the one predicate the consolidator and the serializer ask too, answers the
 * question for all of them.
 *
 * The one exception is not an unmodelled child but an unfinished model: a
 * text box is claimed by `enrichParagraphTextBoxes`, a second pass over the
 * same paragraph, so its run is legitimately empty here and dropping it would
 * take the text box with it. `scanRunForTextBoxDrawings` is the pass's own
 * reader, called rather than restated so the two cannot disagree about which
 * runs it will claim.
 */
type HasRunPayloadOptions = {
  run: Run;
  runElement: XmlElement;
  rels: RelationshipMap | null;
  media: Map<string, MediaFile> | null;
};

const hasRunPayload = ({
  run,
  runElement,
  rels,
  media,
}: HasRunPayloadOptions): boolean => {
  if (runHoldsPayload(run)) {
    return true;
  }
  const { textBoxDrawings, vmlTextBoxes } = scanRunForTextBoxDrawings({
    xmlRun: runElement,
    claimedByRunParser: (pictElement) =>
      isVmlPictParsedByRunParser(pictElement, rels, media),
  });
  return textBoxDrawings.length > 0 || vmlTextBoxes.length > 0;
};

const LEGACY_FORM_CHECKBOX_GLYPHS = {
  checked: "☒",
  unchecked: "☐",
} as const;
const LEGACY_FORM_CHECKBOX_INSTRUCTION = "FORMCHECKBOX";

type LegacyFormCheckboxDisplay = {
  text: string;
  fontSize?: number;
};

const beginFieldCharOf = (runElement: XmlElement): XmlElement | undefined =>
  findChildrenByNamespaceUri(
    runElement,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "fldChar",
  ).find((fieldChar) => {
    const charType = getAttribute(fieldChar, "w", "fldCharType");
    return charType !== "separate" && charType !== "end";
  });

function getLegacyFormCheckboxDisplay(
  fieldData: XmlElement | null,
): LegacyFormCheckboxDisplay | undefined {
  const checkBox = fieldData ? findChild(fieldData, "w", "checkBox") : null;
  if (!checkBox) {
    return undefined;
  }

  const checked = findChild(checkBox, "w", "checked");
  const defaultChecked = findChild(checkBox, "w", "default");
  let isChecked = defaultChecked ? parseBooleanElement(defaultChecked) : false;
  if (checked) {
    isChecked = parseBooleanElement(checked);
  }
  const explicitSize = parseNumericAttribute(
    findChild(checkBox, "w", "size"),
    "w",
    "val",
  );
  const text = isChecked
    ? LEGACY_FORM_CHECKBOX_GLYPHS.checked
    : LEGACY_FORM_CHECKBOX_GLYPHS.unchecked;
  if (explicitSize === undefined) {
    return { text };
  }

  return {
    text,
    fontSize: explicitSize,
  };
}

function createLegacyFormCheckboxResultRun(
  display: LegacyFormCheckboxDisplay,
  inheritedFormatting: TextFormatting | undefined,
): Run {
  const run: Run = {
    type: "run",
    content: [{ type: "text", text: display.text }],
  };
  const hasInheritedFormatting =
    inheritedFormatting !== undefined &&
    Object.keys(inheritedFormatting).length > 0;

  if (display.fontSize !== undefined) {
    run.formatting = hasInheritedFormatting
      ? { ...inheritedFormatting, fontSize: display.fontSize }
      : { fontSize: display.fontSize };
  } else if (hasInheritedFormatting) {
    run.formatting = inheritedFormatting;
  }

  return run;
}

function isLegacyFormCheckboxInstruction(instruction: string): boolean {
  const instructionName = instruction.trim().split(/\s+/u).at(0)?.toUpperCase();
  return instructionName === LEGACY_FORM_CHECKBOX_INSTRUCTION;
}

/**
 * The paragraph's own properties, read from the element by `parseParagraph`.
 *
 * The entry is in the inline handler map because the map covers every inline
 * container, not because this walk reads it. Declared at module scope so the
 * claim is registered when the module loads.
 */
const PARAGRAPH_PROPERTIES_OWNER = ownedElsewhere({
  container: "run-level-content",
  child: "pPr",
  reader: "paragraphProperties#parseParagraphProperties",
});

const SMART_TAG_PROPERTIES_OWNER = ownedElsewhere({
  container: "run-level-content",
  child: "smartTagPr",
  reader: "inlineWrapperParser#inlineWrapperOf",
});

const CUSTOM_XML_PROPERTIES_OWNER = ownedElsewhere({
  container: "run-level-content",
  child: "customXmlPr",
  reader: "inlineWrapperParser#inlineWrapperOf",
});

/**
 * What one paragraph-content walk reads with and writes into.
 *
 * `scan` is the complex-field state machine: the `w:r` handler advances it run
 * by run, and the paragraph reads what is left open once the walk is done.
 */
type InlineParseScope = "paragraph" | "hyperlink";

type ParagraphContentsWalk = {
  inlineScope: InlineParseScope;
  styles: StyleMap | null;
  theme: DeepReadonly<Theme> | null;
  rels: RelationshipMap | null;
  media: Map<string, MediaFile> | null;
  previews: PreviewLedger;
  trackedContext: TrackedChangeParseContext;
  inScopeXmlns: Record<string, string>;
  contents: ParagraphContent[];
  scan: ComplexFieldScan;
};

/**
 * The `w:r` elements a complex field, or a run holding one tab, was read
 * from. A list paragraph draws its `LISTNUM` fields in the list marker and
 * keeps their markup in the content as it was read; these are where that
 * markup comes from.
 */
const fieldSourceElements = new WeakMap<ComplexField, readonly XmlElement[]>();
const tabRunSources = new WeakMap<Run, XmlElement>();

/**
 * Whether the content read so far ends in a list-number field whose markup is
 * kept, with nothing but range markers after it: the next tab is its tab.
 */
const followsListNumberField = (
  contents: readonly ParagraphContent[],
): boolean => {
  for (let index = contents.length - 1; index >= 0; index -= 1) {
    const item = contents[index];
    if (item === undefined || isListNumberGapMarker(item)) {
      continue;
    }
    return item.type === "complexField" && fieldSourceElements.has(item);
  }
  return false;
};

const sourceMarkupOf = (item: ComplexField | Run): string | undefined => {
  if (item.type === "run") {
    const element = tabRunSources.get(item);
    return element ? captureVerbatimXml(element) : undefined;
  }
  const elements = fieldSourceElements.get(item);
  return elements && elements.length > 0
    ? elements.map((element) => captureVerbatimXml(element)).join("")
    : undefined;
};

/**
 * The content of a run that holds a field's own structure, by where it sits
 * relative to that structure: before the field's `begin`, inside its result
 * (after `separate`, before `end`), or after its `end`. Content inside the
 * code region is the field code, which the caller reads separately.
 */
const splitAroundFieldStructure = (
  run: Run,
  opensField: boolean,
  afterSeparator: boolean,
): {
  leading: Run["content"];
  result: Run["content"];
  trailing: Run["content"];
} => {
  const leading: Run["content"] = [];
  const result: Run["content"] = [];
  const trailing: Run["content"] = [];
  let region: "leading" | "code" | "result" | "trailing" = "code";
  if (opensField) region = "leading";
  else if (afterSeparator) region = "result";
  for (const content of run.content) {
    if (content.type === "fieldChar") {
      if (content.charType === "begin") region = "code";
      else if (content.charType === "separate") region = "result";
      else region = "trailing";
      continue;
    }
    if (region === "leading") leading.push(content);
    else if (region === "result") result.push(content);
    else if (region === "trailing") trailing.push(content);
  }
  return { leading, result, trailing };
};

/** The complex field a paragraph walk has open, if any. */
type ComplexFieldScan = {
  inComplexField: boolean;
  complexFieldInstr: string;
  complexFieldCodeRuns: Run[];
  complexFieldResultRuns: Run[];
  // Every run read since the `begin`, whole and in source order. A field the
  // paragraph never closes is not a field, and the runs it swallowed — their
  // text, their field characters, their `w:instrText` — are ordinary content
  // that has to come back out. Keeping the runs themselves rather than the
  // code/result split is what puts the `begin` back too, so a field closed in
  // a later paragraph still has the character that opens it.
  complexFieldOpenRuns: Run[];
  // The `w:r` elements read since the `begin`, in source order, or null once
  // one of them holds something the model also keeps as an item of its own.
  complexFieldSourceRuns: XmlElement[] | null;
  afterSeparator: boolean;
  complexFieldState: FieldState;
  complexFieldDataXml: string | undefined;
  complexFieldFallbackDisplay: LegacyFormCheckboxDisplay | undefined;
  // Run formatting (w:rPr) carried on the field's structural runs, used as a
  // fallback when the field has no separate result run (eigenpal/docx-editor#909).
  complexFieldFormatting: TextFormatting | undefined;
  // The container the walk reads, and — worked out from it the first time a
  // `begin` is read — the runs whose `begin` opens a field this walk closes.
  container: XmlElement;
  assembledFieldBegins: ReadonlySet<XmlElement> | undefined;
  // One entry per currently open `fldChar begin` in this story, in source
  // order, regardless of whether that field ever assembles into a
  // `ComplexField` — a `w:fldSimple` nested in an unassembled field's code
  // region still must not display before that field's own separator. An
  // entry is `true` once its own `separate` has been read (its code region is
  // behind it) and is popped on its own `end`. Only the visibility stack
  // crosses paragraphs. The assembled runs belong to one paragraph.
  codeDepthStack: boolean[];
  // `codeDepthStack.length` at the moment the field currently being
  // assembled opened. A run read while the stack is deeper than this belongs
  // to a field nested inside this one's code or result — see
  // `assembledFieldBeginsOf` — and its own field characters are content this
  // field's code/result runs carry rather than structure this field's
  // serializer regenerates.
  complexFieldBaseDepth: number;
};

/**
 * Whether the walk is currently inside some open field's code region — its
 * own `begin` has been read but not yet its `separate` — at any nesting
 * depth. `codeDepthStack` tracks every open field regardless of whether it
 * assembles into a `ComplexField`, so this answers the question for content,
 * such as a `w:fldSimple`, that a `ComplexField`'s own code/result split
 * cannot carry.
 */
const isHiddenByOpenFieldCode = (scan: ComplexFieldScan): boolean =>
  scan.codeDepthStack.some((pastSeparator) => !pastSeparator);

/**
 * A run captured for a position this field's `fieldResult` (or `fieldCode`)
 * must hold — the source ordering a save has to reproduce puts it there —
 * whose actual content sits inside a deeper, still-open field's own
 * instruction region and so must show nothing. Every non-`w:rPr` child is
 * captured through `preserveRunChild`, the same verbatim-with-no-text capture
 * an unrecognised run child already gets, rather than kept as the `text`/
 * `instrText` the parse produced — a `w:t` this walk read as authored result
 * text is exactly what must not read back out of `fieldResult`.
 */
const hiddenRunCaptureOf = (
  runElement: XmlElement,
  formatting: TextFormatting | undefined,
): Run => ({
  type: "run",
  content: getChildElements(runElement)
    .filter((child) => getLocalName(child.name) !== "rPr")
    .map((child) => preserveRunChild(child)),
  ...(formatting && Object.keys(formatting).length > 0 ? { formatting } : {}),
});

/**
 * The part of a run before its field's own `begin` (`leading`) or after its
 * own `end` (`trailing`), captured as {@link hiddenRunCaptureOf} captures a
 * whole run: for a segment an enclosing field's still-open code region hides.
 * Only the segment's own children are kept, never the field characters.
 */
const hiddenSegmentCaptureOf = (
  runElement: XmlElement,
  formatting: TextFormatting | undefined,
  segment: "leading" | "trailing",
): Run => {
  const children: XmlElement[] = [];
  let beforeBegin = true;
  let afterEnd = false;
  for (const child of getChildElements(runElement)) {
    const name = getLocalName(child.name);
    if (name === "rPr") continue;
    if (name === "fldChar") {
      const charType = getAttribute(child, "w", "fldCharType");
      if (charType === "end") afterEnd = true;
      else if (charType !== "separate") beforeBegin = false;
      continue;
    }
    if (segment === "leading" ? beforeBegin : afterEnd) children.push(child);
  }
  return {
    type: "run",
    content: children.map((child) => preserveRunChild(child)),
    ...(formatting && Object.keys(formatting).length > 0 ? { formatting } : {}),
  };
};

/**
 * The container children a complex field's result may hold and still be
 * assembled into a `ComplexField`: its runs and the zero-width markers read
 * beside them. Any other child is inline content (a hyperlink, a simple field,
 * a content control, a revision, a wrapper, an equation) that `fieldResult`
 * has no place for.
 */
const FIELD_TRANSPARENT_CHILDREN: ReadonlySet<string> = new Set([
  "r",
  "pPr",
  "smartTagPr",
  "customXmlPr",
  "bookmarkStart",
  "bookmarkEnd",
  "commentRangeStart",
  "commentRangeEnd",
  "moveFromRangeStart",
  "moveFromRangeEnd",
  "moveToRangeStart",
  "moveToRangeEnd",
  "proofErr",
  "permStart",
  "permEnd",
  "customXmlDelRangeStart",
  "customXmlDelRangeEnd",
  "customXmlInsRangeStart",
  "customXmlInsRangeEnd",
  "customXmlMoveFromRangeStart",
  "customXmlMoveFromRangeEnd",
  "customXmlMoveToRangeStart",
  "customXmlMoveToRangeEnd",
]);

const isWordprocessingChild = (child: XmlElement) => {
  const namespace = getNamespaceUri(child);
  return (
    namespace === undefined || WORDPROCESSINGML_NAMESPACE_URIS.has(namespace)
  );
};

/**
 * The `w:r` children whose `begin` opens a complex field that this container's
 * walk closes as its own top-level `ComplexField`.
 *
 * A field is assembled from the runs between its `begin` and its `end`, so it
 * exists only when both are runs of this container with nothing between them
 * that a `ComplexField` cannot hold. A TOC opened here and closed in a later
 * paragraph, and a field whose result holds a `w:hyperlink` (a TOC's `\h`
 * entries), are neither of those; their runs are ordinary content, read in
 * source order alongside the siblings between them.
 *
 * A `begin`/`end` pair that closes while another `begin` is still open is
 * nested inside that other field's code or result — its own runs stay with
 * the outer field's, carried in `fieldCode`/`fieldResult` rather than
 * assembled into a `ComplexField` of their own, which is why only the
 * outermost pair of a nested run adds its `begin` here. Tracked with a stack
 * rather than one slot so a field nested inside a field nested inside a field
 * closes each level against the right opener instead of the most recent one.
 */
const assembledFieldBeginsOf = (
  container: XmlElement,
): ReadonlySet<XmlElement> => {
  const assembled = new Set<XmlElement>();
  const open: XmlElement[] = [];
  for (const child of getChildElements(container)) {
    const wordprocessing = isWordprocessingChild(child);
    const localName = getLocalName(child.name);
    if (!wordprocessing || localName !== "r") {
      if (!wordprocessing || !FIELD_TRANSPARENT_CHILDREN.has(localName)) {
        open.length = 0;
      }
      continue;
    }
    let hasBegin = false;
    let hasEnd = false;
    for (const runChild of getChildElements(child)) {
      if (
        getLocalName(runChild.name) !== "fldChar" ||
        !isWordprocessingChild(runChild)
      ) {
        continue;
      }
      const charType = getAttribute(runChild, "w", "fldCharType");
      if (charType === "end") {
        hasEnd = true;
      } else if (charType !== "separate") {
        hasBegin = true;
      }
    }
    if (hasBegin) {
      open.push(child);
    }
    if (hasEnd && open.length > 0) {
      const closed = open.pop();
      // ComplexField represents ffData, but not fldData. Keep fldData-bearing
      // fields as structural runs, including the captured begin child.
      if (
        closed !== undefined &&
        open.length === 0 &&
        !findWordprocessingChild(beginFieldCharOf(closed), "fldData")
      ) {
        assembled.add(closed);
      }
    }
  }
  return assembled;
};

/**
 * A transparent wrapper at paragraph level. All four hold ordinary inline
 * content and say something about it rather than about the text, so the
 * recursion is this same walk and `inlineWrapperOf` reads what the element
 * adds.
 */
const paragraphInlineWrapper =
  (element: InlineWrapperElement): ChildReader<ParagraphContentsWalk> =>
  (
    child,
    {
      styles,
      theme,
      rels,
      media,
      previews,
      trackedContext,
      inScopeXmlns,
      inlineScope,
      contents,
    },
  ) => {
    const wrapper = inlineWrapperOf(
      element,
      child,
      parseParagraphContents(
        child,
        styles,
        theme,
        null,
        rels,
        media,
        previews,
        trackedContext,
        mergeXmlnsDeclarations(inScopeXmlns, child),
        inlineScope,
      ),
    );
    contents.push(restoreInlineWrapper(child, wrapper));
  };

const PARAGRAPH_CONTENT_UNDECLARED = {
  // `mc:AlternateContent` is markup compatibility, legal wherever its
  // fallback is. folio selects a branch and reads it; capturing the
  // wrapper whole would keep the bytes and lose every run inside it.
  AlternateContent: (
    child,
    {
      contents,
      styles,
      theme,
      rels,
      media,
      previews,
      trackedContext,
      inScopeXmlns,
      inlineScope,
    },
  ) => {
    const selectedBranch = selectAlternateContentBranch(child);
    if (selectedBranch) {
      contents.push(
        ...parseParagraphContents(
          selectedBranch,
          styles,
          theme,
          null,
          rels,
          media,
          previews,
          trackedContext,
          mergeXmlnsDeclarations(inScopeXmlns, child),
          inlineScope,
        ),
      );
    }
  },
} as const satisfies Record<string, ChildReader<ParagraphContentsWalk>>;

const PARAGRAPH_CONTENT_UNDECLARED_NAMESPACES = {
  // A bare OMML element is inline content in its own right: every group
  // that admits `m:oMath` also admits `m:EG_OMathMathElements`, so
  // `<w:ins><m:f/></w:ins>` is a tracked insertion of a fraction with no
  // `m:oMath` around it. Reading only the wrapper left the revision in
  // the document with its content gone, which is a reviewer accepting an
  // edit that is no longer there.
  [OMML_NAMESPACE]: (child, { contents, trackedContext }) => {
    const equation = mathContentOf(
      trackedContext === "deletion" ? respelledElement(child, "text") : child,
    );
    if (equation !== undefined) {
      contents.push(equation);
    }
  },
} as const satisfies Record<string, ChildReader<ParagraphContentsWalk>>;

/** All revision wrappers retain typed review ownership while parsing their children. */
const trackedParagraphRevision =
  (type: TrackedChangeWrapperType): ChildReader<ParagraphContentsWalk> =>
  (
    child,
    {
      contents,
      styles,
      theme,
      rels,
      media,
      previews,
      inScopeXmlns,
      inlineScope,
    },
  ) => {
    const resolutionJoins = parseResolutionJoins(child);
    const split = parseSplitResolutionPiece(child);
    const parsedContent = parseParagraphContents(
      child,
      styles,
      theme,
      null,
      rels,
      media,
      previews,
      TRACKED_CHANGE_PARSE_CONTEXT[type],
      inScopeXmlns,
      inlineScope,
    );
    pushTrackedChangeSegments({
      contents,
      type,
      info: parseTrackedChangeInfo(child),
      resolutionJoins,
      parsedContent,
      split,
    });
  };

const PARAGRAPH_CONTENT_HANDLERS = {
  r: (
    child,
    {
      contents,
      styles,
      theme,
      rels,
      media,
      previews,
      trackedContext,
      inScopeXmlns,
      scan,
    },
  ) => {
    // Check for field characters in this run
    const runElement =
      trackedContext === "deletion"
        ? normalizeDeletionContentElement(child)
        : child;
    const run = parseRun(
      runElement,
      styles,
      theme,
      rels,
      media,
      inScopeXmlns,
      previews,
    );
    const commentReferenceIds = commentReferenceIdsOf(runElement);

    // Look for field characters
    let hasFieldBegin = false;
    let beginFieldState: FieldState = {};
    const beginFieldData = findWordprocessingChild(
      beginFieldCharOf(runElement),
      "ffData",
    );
    const beginFallbackDisplay = getLegacyFormCheckboxDisplay(beginFieldData);
    let hasFieldSeparate = false;
    let hasFieldEnd = false;
    let endOriginalValue: string | undefined;
    let endNumberingChangeXml: string | undefined;
    let instrText = "";

    for (const content of run.content) {
      if (content.type === "fieldChar") {
        if (content.charType === "begin") {
          hasFieldBegin = true;
          beginFieldState = fieldStateOf(content);
        } else if (content.charType === "separate") {
          hasFieldSeparate = true;
        } else {
          hasFieldEnd = true;
          if (content.originalValue !== undefined) {
            endOriginalValue = content.originalValue;
          }
          endNumberingChangeXml = content.numberingChangeXml;
        }
      } else if (content.type === "instrText") {
        instrText += content.text;
      }
    }

    // `codeDepthStack` tracks every open field's own code/result boundary
    // regardless of whether it assembles into a `ComplexField` below, so a
    // `w:fldSimple` (which can never join `fieldCode`/`fieldResult`, both
    // `Run[]`) can still ask whether it sits inside an enclosing field's
    // still-open code region. Read `hasFieldBegin` before the assembly check
    // right after this: a nested field's `begin` opens a level here even
    // though it will not open a new `ComplexField` scan below.
    const rawHasFieldBegin = hasFieldBegin;
    if (rawHasFieldBegin) {
      scan.codeDepthStack.push(false);
    }
    if (hasFieldSeparate && scan.codeDepthStack.length > 0) {
      scan.codeDepthStack[scan.codeDepthStack.length - 1] = true;
    }

    // A `begin` this walk never closes opens no field: the run is ordinary
    // content, and so is every run after it up to its `end`.
    if (hasFieldBegin) {
      scan.assembledFieldBegins ??= assembledFieldBeginsOf(scan.container);
      if (!scan.assembledFieldBegins.has(child)) {
        hasFieldBegin = false;
      }
    }

    if (hasFieldBegin) {
      // An outer field whose code or result holds another field is not in
      // `assembledFieldBegins` (see its doc comment); this only runs when a
      // field the scan expected to close did not. Its runs, `begin` and code
      // included, go back as the content they are.
      if (scan.inComplexField) {
        contents.push(...scan.complexFieldOpenRuns);
        scan.inComplexField = false;
      }
      scan.inComplexField = true;
      scan.afterSeparator = false;
      scan.complexFieldInstr = "";
      scan.complexFieldCodeRuns = [];
      scan.complexFieldResultRuns = [];
      scan.complexFieldOpenRuns = [];
      scan.complexFieldSourceRuns = [];
      // `w:fldLock` / `w:dirty` live on the begin fldChar of this field.
      scan.complexFieldState = beginFieldState;
      scan.complexFieldDataXml = beginFieldData
        ? captureVerbatimXml(beginFieldData)
        : undefined;
      scan.complexFieldFallbackDisplay = beginFallbackDisplay;
      // The structural run carrying `begin` often holds the field's run
      // formatting (e.g. a footer PAGE field collapsed into one run).
      scan.complexFieldFormatting = run.formatting;
      // Every run from here until `codeDepthStack` unwinds back to this
      // depth is this field's own; anything deeper belongs to a field
      // nested inside it.
      scan.complexFieldBaseDepth = scan.codeDepthStack.length;
    }

    // Read before `codeDepthStack` is popped below: a run carrying a nested
    // field's own `end` is still that nested field's content, one instant
    // before the depth it opened at is removed.
    const isNestedField =
      scan.codeDepthStack.length > scan.complexFieldBaseDepth;

    if (hasFieldEnd && scan.codeDepthStack.length > 0) {
      scan.codeDepthStack.pop();
    }

    if (scan.inComplexField) {
      // A run may carry this field's own `begin`, `separate` or `end` beside
      // authored content: text typed straight after a cross-reference is
      // often written into the run holding its `end`, and text typed
      // before one into the run holding its `begin`. The structure is the
      // field's; the content around it is ordinary content before the field,
      // result text, or ordinary content after the field.
      const split = isNestedField
        ? undefined
        : splitAroundFieldStructure(run, hasFieldBegin, scan.afterSeparator);
      if (split && split.leading.length > 0) {
        // The levels open before this run's own `begin`: an enclosing field
        // whose code region is still open hides what precedes the field.
        const hiddenBefore = scan.codeDepthStack
          .slice(0, scan.complexFieldBaseDepth - 1)
          .some((pastSeparator) => !pastSeparator);
        contents.push(
          hiddenBefore
            ? hiddenSegmentCaptureOf(runElement, run.formatting, "leading")
            : { ...run, content: split.leading },
        );
      }
      if (split && (split.leading.length > 0 || split.trailing.length > 0)) {
        scan.complexFieldSourceRuns = null;
      }
      scan.complexFieldOpenRuns.push(
        withLooseFieldMarkupPreserved(run, runElement),
      );
      // A comment reference inside a field run is also an item beside the
      // field, so the run's markup would write it a second time.
      if (commentReferenceIds.length > 0 || trackedContext === "deletion") {
        scan.complexFieldSourceRuns = null;
      } else if (scan.complexFieldSourceRuns !== null) {
        scan.complexFieldSourceRuns.push(runElement);
      }
      // A field nested in this one's result has its own instruction; only
      // this field's code (with any field nested inside the code) is this
      // field's instruction.
      if (instrText && !(isNestedField && scan.afterSeparator)) {
        scan.complexFieldInstr += instrText;
      }
      // Prefer any field run that actually carries formatting (the begin
      // run is sometimes an empty `<w:rPr/>` in docs that put `w:rPr` on a
      // later run). An empty formatting object counts as absent so it does
      // not block that later, genuinely-formatted run.
      const captureIsEmpty =
        !scan.complexFieldFormatting ||
        Object.keys(scan.complexFieldFormatting).length === 0;
      if (
        captureIsEmpty &&
        run.formatting &&
        Object.keys(run.formatting).length > 0
      ) {
        scan.complexFieldFormatting = run.formatting;
      }

      // A single physical run may contain both the instruction text and
      // structural begin/separate/end markers. Preserve only the content
      // inside the code region: fieldCode owns authored code content, while
      // the ComplexField serializer owns all structural markers — except a
      // nested field's own markers, which are not this field's structure but
      // content this field's code (or result) carries, kept exactly as read
      // so they round-trip through `serializeRun` unchanged.
      let inFieldCodeRegion = !hasFieldBegin && !scan.afterSeparator;
      const fieldCodeContent: Run["content"] = [];
      for (const content of run.content) {
        if (content.type === "fieldChar") {
          if (isNestedField) {
            if (inFieldCodeRegion) {
              fieldCodeContent.push(content);
            }
            continue;
          }
          inFieldCodeRegion = content.charType === "begin";
          continue;
        }
        if (inFieldCodeRegion) {
          fieldCodeContent.push(content);
        }
      }
      if (fieldCodeContent.length > 0) {
        scan.complexFieldCodeRuns.push(
          fieldCodeContent.length === run.content.length
            ? run
            : { ...run, content: fieldCodeContent },
        );
      }

      // A nested field's own `separate`/`end` say nothing about this field's
      // boundary — they belong to the field nested inside it, whose own
      // `codeDepthStack` entry (not `scan.afterSeparator`) already tracks it.
      if (hasFieldSeparate && !isNestedField) {
        scan.afterSeparator = true;
      }

      // Add to result runs every run after this field's own separator up to
      // its own end, those two excluded. A field nested in the result is
      // content the result carries whole: its own `begin`, `separate` and
      // `end` stay with it, or the field it is would lose its structure and
      // a writer could not give its result back. A run read here can still
      // sit inside a deeper field's own still-open instruction region —
      // this field's own `afterSeparator` only says this position is not in
      // *this* field's code, not that no enclosing field's code contains it
      // (see the two-nesting-level case in
      // `nestedFieldCodeVisibility.property.test.ts`) — so its content shows
      // only when nothing currently open still hides it.
      const ownStructure = !isNestedField && (hasFieldSeparate || hasFieldEnd);
      if (scan.afterSeparator && !ownStructure) {
        let resultRun = run;
        if (isHiddenByOpenFieldCode(scan))
          resultRun = hiddenRunCaptureOf(runElement, run.formatting);
        else if (isNestedField)
          // The nested field's own characters are source markup the result
          // carries, not structure the editor models.
          resultRun = withLooseFieldMarkupPreserved(run, runElement);
        scan.complexFieldResultRuns.push(resultRun);
      } else if (ownStructure && split && split.result.length > 0) {
        scan.complexFieldResultRuns.push(
          isHiddenByOpenFieldCode(scan)
            ? hiddenRunCaptureOf(runElement, run.formatting)
            : { ...run, content: split.result },
        );
      }

      if (hasFieldEnd && !isNestedField) {
        let resultRuns = scan.complexFieldResultRuns;
        // Legacy form checkboxes are rendered from `w:ffData`; they often
        // have a separator but no cached result run of their own. The glyph
        // run below is a rendering fallback folio invents, not authored
        // content — `fieldResultIsFallback` tells the serializer to leave it
        // out so a field this document never cached a result for keeps its
        // original, resultless bytes.
        let resultIsFallback = false;
        if (
          resultRuns.length === 0 &&
          scan.complexFieldFallbackDisplay !== undefined &&
          isLegacyFormCheckboxInstruction(scan.complexFieldInstr)
        ) {
          resultRuns = [
            createLegacyFormCheckboxResultRun(
              scan.complexFieldFallbackDisplay,
              scan.complexFieldFormatting,
            ),
          ];
          resultIsFallback = true;
        }
        // Self-numbering fields (LISTNUM, AUTONUM, …) often skip the
        // separator and stash their display on the end field character.
        if (
          resultRuns.length === 0 &&
          !scan.afterSeparator &&
          endOriginalValue !== undefined
        ) {
          resultRuns = [
            {
              type: "run",
              content: [{ type: "text", text: endOriginalValue }],
            },
          ];
        }

        // Close the complex field
        const complexField: ComplexField = {
          type: "complexField",
          instruction: scan.complexFieldInstr,
          fieldType: parseFieldType(scan.complexFieldInstr),
          fieldCode: scan.complexFieldCodeRuns,
          fieldResult: resultRuns,
          ...scan.complexFieldState,
        };
        if (scan.complexFieldDataXml !== undefined) {
          complexField.formFieldDataXml = scan.complexFieldDataXml;
        }
        if (endNumberingChangeXml !== undefined) {
          complexField.numberingChangeXml = endNumberingChangeXml;
        }
        if (resultIsFallback) {
          complexField.fieldResultIsFallback = true;
        }

        if (scan.complexFieldFormatting) {
          complexField.formatting = scan.complexFieldFormatting;
        }

        // Only a list-number field is ever folded, so only its markup is kept.
        if (
          scan.complexFieldSourceRuns !== null &&
          isListNumberField(complexField)
        ) {
          fieldSourceElements.set(complexField, scan.complexFieldSourceRuns);
        }
        contents.push(complexField);
        if (split && split.trailing.length > 0) {
          // This field's own level is closed: what remains open encloses it.
          contents.push(
            isHiddenByOpenFieldCode(scan)
              ? hiddenSegmentCaptureOf(runElement, run.formatting, "trailing")
              : { ...run, content: split.trailing },
          );
        }
        for (const id of commentReferenceIds) {
          contents.push({ type: "commentReference", id });
        }
        scan.inComplexField = false;
      }
    } else if (commentReferenceIds.length > 0) {
      // A run whose only payload is `<w:commentReference>` parses to an
      // empty run plus the reference node. The empty run is a vestigial
      // artifact — the reference serializer re-emits its own run, so a lone
      // empty run here does not survive re-parsing and breaks round-trip
      // idempotence. Keep the run only when it also carries real content.
      if (runHoldsPayload(run)) {
        contents.push(withLooseFieldMarkupPreserved(run, runElement));
      }
      for (const id of commentReferenceIds) {
        contents.push({ type: "commentReference", id });
      }
    } else if (isHiddenByOpenFieldCode(scan)) {
      // A run positioned inside some other, still-open field's instruction
      // region that this walk could not assemble into that field's own
      // `ComplexField` — e.g. because a `w:fldSimple` elsewhere in its span
      // broke assembly for every level currently open (see
      // `assembledFieldBeginsOf`) — is exactly as undisplayed as instruction
      // content that did assemble. Captured the same way a `w:fldSimple`
      // there is: verbatim, with nothing shown, rather than falling through
      // to the ordinary-run case below and putting its text on the page.
      if (hasRunPayload({ run, runElement, rels, media })) {
        contents.push({
          type: "preservedInline",
          xml: captureVerbatimXml(runElement),
          text: "",
        });
      }
    } else {
      // Regular run, not part of a field. A `separate` or `end` character
      // with no `begin` before it lands here, and it is field structure
      // with no field: the same capture keeps it.
      if (hasRunPayload({ run, runElement, rels, media })) {
        const kept = withLooseFieldMarkupPreserved(run, runElement);
        if (
          isTabOnlyRun(kept) &&
          trackedContext !== "deletion" &&
          followsListNumberField(contents)
        ) {
          tabRunSources.set(kept, runElement);
        }
        contents.push(kept);
      }
    }
  },

  hyperlink: (
    child,
    {
      contents,
      styles,
      theme,
      rels,
      media,
      previews,
      inScopeXmlns,
      trackedContext,
    },
  ) => {
    const linkElement =
      trackedContext === "deletion"
        ? normalizeDeletionContentElement(child)
        : child;
    contents.push(
      ...parseHyperlinkParagraphContents(
        linkElement,
        rels,
        styles,
        theme,
        media,
        inScopeXmlns,
        previews,
      ),
    );
  },

  bookmarkStart: (child, { contents }) => {
    contents.push(parseBookmarkStart(child));
  },

  bookmarkEnd: (child, { contents }) => {
    contents.push(parseBookmarkEnd(child));
  },

  fldSimple: (
    child,
    {
      contents,
      styles,
      theme,
      rels,
      media,
      previews,
      inScopeXmlns,
      trackedContext,
      scan,
    },
  ) => {
    const fieldElement =
      trackedContext === "deletion"
        ? normalizeDeletionContentElement(child)
        : child;
    // A `w:fldSimple` cannot become part of a `ComplexField`'s `fieldCode` or
    // `fieldResult` (both are `Run[]`), so it never joins the assembly the
    // `w:r` handler builds; it is read here regardless of that field's own
    // scan. But when it sits inside another field's still-open code region —
    // `codeDepthStack` says so independent of whether that field ever
    // assembles — its cached result is exactly as undisplayed as a nested
    // complex field's, and parsing it as a live `SimpleField` would show it
    // anyway. Capture it verbatim with no text instead.
    if (isHiddenByOpenFieldCode(scan)) {
      contents.push({
        type: "preservedInline",
        xml: captureVerbatimXml(fieldElement),
        text: "",
      });
      return;
    }
    contents.push(
      parseSimpleField(
        fieldElement,
        styles,
        theme,
        rels,
        media,
        inScopeXmlns,
        previews,
      ),
    );
  },

  pPr: PARAGRAPH_PROPERTIES_OWNER,

  customXml: paragraphInlineWrapper("customXml"),

  proofErr: CAPTURE,
  permStart: CAPTURE,
  permEnd: CAPTURE,
  subDoc: CAPTURE,
  customXmlDelRangeEnd: CAPTURE,
  customXmlDelRangeStart: CAPTURE,
  customXmlInsRangeEnd: CAPTURE,
  customXmlInsRangeStart: CAPTURE,
  customXmlMoveFromRangeEnd: CAPTURE,
  customXmlMoveFromRangeStart: CAPTURE,
  customXmlMoveToRangeEnd: CAPTURE,
  customXmlMoveToRangeStart: CAPTURE,

  // The wrapper's own record holds these verbatim and the serializer
  // writes them back ahead of the content, so the walk that reads the
  // wrapper's children must not capture them a second time.
  smartTagPr: SMART_TAG_PROPERTIES_OWNER,
  customXmlPr: CUSTOM_XML_PROPERTIES_OWNER,

  sdt: (
    child,
    {
      contents,
      styles,
      theme,
      rels,
      media,
      previews,
      trackedContext,
      inScopeXmlns,
      inlineScope,
    },
  ) => {
    if (inlineScope === "hyperlink") {
      contents.push(preserveInlineChild(child));
      return;
    }
    // Structured document tag - extract properties and content
    const sdtPr = findWordprocessingChild(child, "sdtPr");
    const sdtEndPr = findWordprocessingChild(child, "sdtEndPr");
    const sdtContentEl = findWordprocessingChild(child, "sdtContent");
    // Accumulate the `w:sdt` wrapper's own xmlns before recursing; a
    // non-canonical prefix scoped on the `w:sdt` element (not just its
    // `w:sdtContent`) must reach a captured VML `w:pict` inside the
    // content control. The recursion merges `w:sdtContent`'s own xmlns on
    // top of this.
    const sdtInScopeXmlns = mergeXmlnsDeclarations(inScopeXmlns, child);
    const sdtParsed = sdtContentEl
      ? parseParagraphContents(
          sdtContentEl,
          styles,
          theme,
          null,
          rels,
          media,
          previews,
          trackedContext,
          sdtInScopeXmlns,
          inlineScope,
        )
      : [];
    const properties = parseSdtProperties(sdtPr, sdtEndPr);
    const captured = captureSdtSiblingMarkers(child);
    if (captured.before.length > 0) {
      properties.rawSdtChildrenBeforeContent = captured.before;
    }
    if (captured.after.length > 0) {
      properties.rawSdtChildrenAfterContent = captured.after;
    }
    if (parseSplitResolutionPiece(child)?.pieces === 1) {
      const restored = restoreLiftedShell(sdtParsed, (content) =>
        content.every(isInlineSdtContent)
          ? { type: "inlineSdt", properties, content }
          : undefined,
      );
      if (restored) {
        contents.push(restored);
        return;
      }
    }
    pushInlineSdtSegments({
      contents,
      properties,
      parsedContent: sdtParsed,
    });
  },

  ins: trackedParagraphRevision("insertion"),
  del: trackedParagraphRevision("deletion"),
  moveFrom: trackedParagraphRevision("moveFrom"),
  moveTo: trackedParagraphRevision("moveTo"),

  smartTag: paragraphInlineWrapper("smartTag"),

  moveFromRangeStart: (child, { contents }) => {
    contents.push({
      type: "moveFromRangeStart",
      ...parseMoveBookmarkMarker(child),
      ...parseKeptCutMarker(child),
    });
  },
  moveFromRangeEnd: (child, { contents }) => {
    contents.push({
      type: "moveFromRangeEnd",
      ...parseMarkupRangeMarker(child),
      ...parseCopyOriginMarker(child),
      ...parseKeptCutMarker(child),
    });
  },
  moveToRangeStart: (child, { contents }) => {
    contents.push({
      type: "moveToRangeStart",
      ...parseMoveBookmarkMarker(child),
      ...parseKeptCutMarker(child),
    });
  },
  moveToRangeEnd: (child, { contents }) => {
    contents.push({
      type: "moveToRangeEnd",
      ...parseMarkupRangeMarker(child),
      ...parseCopyOriginMarker(child),
      ...parseKeptCutMarker(child),
    });
  },

  commentRangeStart: (child, { contents }) => {
    contents.push({
      type: "commentRangeStart",
      ...parseMarkupRangeMarker(child),
      ...parseKeptCutMarker(child),
    });
  },
  commentRangeEnd: (child, { contents }) => {
    contents.push({
      type: "commentRangeEnd",
      ...parseMarkupRangeMarker(child),
      ...parseKeptCutMarker(child),
    });
  },

  bdo: paragraphInlineWrapper("bdo"),
  dir: paragraphInlineWrapper("dir"),
} as const satisfies ChildHandlers<"run-level-content", ParagraphContentsWalk>;

/**
 * Parse all content within a paragraph
 *
 * Returns the parsed content and any complex fields that span multiple runs
 */
function parseParagraphContents(
  paraElement: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  _numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  previews: PreviewLedger,
  trackedContext: TrackedChangeParseContext = "default",
  rootXmlns: Record<string, string> = {},
  inlineScope: InlineParseScope = "paragraph",
  fieldSeparators: boolean[] = [],
): ParagraphContent[] {
  const contents: ParagraphContent[] = [];
  // Accumulate this container's own xmlns (a paragraph or tracked-change /
  // SDT wrapper may scope non-canonical prefixes) onto the inherited set, so a
  // captured VML `w:pict` replay resolves prefixes scoped at this level too.
  const inScopeXmlns = mergeXmlnsDeclarations(rootXmlns, paraElement);

  const scan: ComplexFieldScan = {
    inComplexField: false,
    complexFieldInstr: "",
    complexFieldCodeRuns: [],
    complexFieldResultRuns: [],
    complexFieldOpenRuns: [],
    complexFieldSourceRuns: null,
    afterSeparator: false,
    complexFieldState: {},
    complexFieldDataXml: undefined,
    complexFieldFallbackDisplay: undefined,
    complexFieldFormatting: undefined,
    container: paraElement,
    assembledFieldBegins: undefined,
    codeDepthStack: fieldSeparators,
    complexFieldBaseDepth: 0,
  };

  const preserved = dispatchChildrenWithContext({
    element: paraElement,
    container: "run-level-content",
    capturePosition: () => contents.length,
    undeclared: PARAGRAPH_CONTENT_UNDECLARED,
    undeclaredNamespaces: PARAGRAPH_CONTENT_UNDECLARED_NAMESPACES,
    handlers: PARAGRAPH_CONTENT_HANDLERS,
    context: {
      styles,
      theme,
      rels,
      media,
      previews,
      trackedContext,
      inlineScope,
      inScopeXmlns,
      contents,
      scan,
    },
  });

  // The paragraph ended with a field still open: a TOC begun here and closed
  // in a later paragraph, or a `begin` nothing ever closes. Either way no
  // `ComplexField` was assembled, so the runs the state machine was holding
  // are the paragraph's content and are put back where they were read.
  if (scan.inComplexField) {
    contents.push(...scan.complexFieldOpenRuns);
  }

  // The capture is inline content in its own right, not a field on a
  // neighbour: it stands between the same two siblings in the model, in the
  // editor and in the saved part, and inside a tracked-change wrapper that
  // position is what decides whether accepting the change takes the markup
  // with it.
  return joinSplitRevisionPieces(
    withPreservedChildren(contents, preserved, preservedInlineCapture),
  );
}

/**
 * Put back together each change the serializer wrote as several elements
 * around a hyperlink: its pieces, read as neighbouring wrappers of one kind
 * and author, become the one change again, under the first piece's id and
 * with the joins it carried. Pieces that do not line up stay as they were
 * read, without the joins, which no one piece could own.
 */
const joinSplitRevisionPieces = (
  source: ParagraphContent[],
): ParagraphContent[] => {
  const contents = source.map(sinkLiftedLink);
  if (!contents.some((item) => splitPieces.has(item))) return source;
  const out: ParagraphContent[] = [];
  for (let index = 0; index < contents.length; index += 1) {
    const first = contents[index];
    if (first === undefined) continue;
    const split = splitPieces.get(first);
    if (
      split?.piece !== 0 ||
      !isSplittable(first) ||
      (split.pieces === 1 && first.type === "inlineWrapper")
    ) {
      out.push(first);
      continue;
    }
    if (split.pieces === 1 && first.type !== "inlineWrapper") {
      // Nothing to join, but an enclosing link may not be attached yet.
      // Keep the ownership tag through nested revision reconstruction.
      const { resolutionJoins: _pieceJoins, ...owner } = first;
      const whole = {
        ...owner,
        ...(split.joins === undefined ? {} : { resolutionJoins: split.joins }),
      };
      splitPieces.set(whole, split);
      if (joinedOwners.has(first)) joinedOwners.add(whole);
      out.push(whole);
      continue;
    }
    const span = pieceSpan(contents, index, first, split);
    if (span.end !== split.pieces) {
      out.push(first);
      continue;
    }
    const joined: ParagraphContent[] = [];
    for (const piece of contents.slice(index, span.next))
      if (isSplittable(piece)) joined.push(...piece.content);
    if (first.type === "inlineWrapper") {
      out.push({ ...first, content: joinSplitRevisionPieces(joined) });
      index = span.next - 1;
      continue;
    }
    // A change nested in this one was split with it: its pieces are
    // neighbours now.
    const content = joinSplitRevisionPieces(joined);
    if (!content.every(isTrackedChangeWrapperChild)) {
      out.push(first);
      continue;
    }
    const { resolutionJoins: _pieceJoins, ...rest } = first;
    const whole = {
      ...rest,
      content,
      ...(split.joins === undefined ? {} : { resolutionJoins: split.joins }),
    };
    joinedOwners.add(whole);
    out.push(whole);
    index = span.next - 1;
  }
  return out;
};

// A lifted container can already have reunited several neighbouring
// pieces of a longer change. Keep the span local to this parse.
const pieceEnds = new WeakMap<object, number>();
const pieceSpan = (
  items: ParagraphContent[],
  start: number,
  first: TrackedRunChange | InlineWrapper,
  split: SplitResolutionPiece,
) => {
  let next = start;
  let end = split.piece;
  while (next < items.length && end < split.pieces) {
    const part = items[next];
    if (!part || !isSplittable(part)) break;
    const own = splitPieces.get(part);
    if (
      own?.piece !== end ||
      own.pieces !== split.pieces ||
      !samePieceOwner(first, part)
    )
      break;
    end = pieceEnds.get(part) ?? end + 1;
    next++;
  }
  return { next, end };
};

const hasCustomXml = (node: ParagraphContent): boolean => {
  if (node.type === "inlineWrapper" && node.kind === "customXml") return true;
  if (node.type === "hyperlink") return node.children.some(hasCustomXml);
  return (
    (node.type === "inlineWrapper" ||
      node.type === "inlineSdt" ||
      isTrackedRunChange(node)) &&
    node.content.some(hasCustomXml)
  );
};

/** Once joined, an enclosing shell still needs to know this was a split change. */
const joinedOwners = new WeakSet<TrackedRunChange>();

/**
 * Lift the change back over its shell. Where two nested changes crossed
 * the same shells, keep the outer shells when the inner change is removed.
 */
const restoreLiftedShell = (
  items: ParagraphContent[],
  shell: (
    children: ParagraphContent[],
  ) => InlineWrapper | InlineSdt | Hyperlink | undefined,
): TrackedRunChange | undefined => {
  const owner = items.at(0);
  if (!owner || !isTrackedRunChange(owner)) return undefined;
  const piece = splitPieces.get(owner);
  if (!piece && !joinedOwners.has(owner)) return undefined;
  const span = piece && pieceSpan(items, 0, owner, piece);
  if ((span?.next ?? 1) !== items.length) return undefined;
  const children =
    items.length === 1
      ? owner.content
      : joinSplitRevisionPieces(
          items.flatMap((item) =>
            isTrackedRunChange(item) ? item.content : [],
          ),
        );
  const inner = children.at(0);
  const placed = shell(children);
  const wrapped =
    inner && isTrackedRunChange(inner) && (!placed || !joinedOwners.has(inner))
      ? (restoreLiftedShell(children, shell) ?? placed)
      : placed;
  if (!wrapped) return undefined;
  const restored = { ...owner, content: [wrapped] };
  if (piece && span) {
    splitPieces.set(restored, piece);
    pieceEnds.set(restored, span.end);
  }
  if (!piece || (piece.piece === 0 && span?.end === piece.pieces))
    joinedOwners.add(restored);
  return restored;
};

/**
 * A lifted link the parser read around the pieces it holds, put back below
 * them: the serializer writes the link outermost and every split piece inside
 * it, so the piece a wrapper or change was split into sits under the link
 * the change originally held.
 */
const sinkLiftedLink = (item: ParagraphContent): ParagraphContent => {
  if (item.type !== "hyperlink") return item;
  const [only, ...rest] = item.children;
  if (only === undefined || rest.length > 0 || !splitPieces.has(only))
    return item;
  if (!isSplittable(only)) return item;
  const sunk = {
    ...only,
    content: [
      sinkLiftedLink({
        ...item,
        children: [...only.content] as Hyperlink["children"],
      }),
    ],
  };
  // SAFETY: the piece was tagged above
  splitPieces.set(sunk, splitPieces.get(only)!);
  return sunk as ParagraphContent;
};

/** What the serializer splits around a lifted link: changes and transparent wrappers. */
const isSplittable = (
  item: ParagraphContent,
): item is TrackedRunChange | InlineWrapper =>
  isTrackedRunChange(item) || item.type === "inlineWrapper";

/** Whether two pieces came from one element: the same record, its content aside. */
const samePieceOwner = (
  first: TrackedRunChange | InlineWrapper,
  piece: TrackedRunChange | InlineWrapper,
): boolean => {
  if (first.type !== piece.type) return false;
  if (first.type === "inlineWrapper" || piece.type === "inlineWrapper") {
    const { content: _first, ...firstOwner } = first;
    const { content: _piece, ...pieceOwner } = piece;
    return JSON.stringify(firstOwner) === JSON.stringify(pieceOwner);
  }
  return (
    first.info.author === piece.info.author &&
    first.info.date === piece.info.date
  );
};

const isTrackedRunChange = (item: ParagraphContent): item is TrackedRunChange =>
  item.type === "insertion" ||
  item.type === "deletion" ||
  item.type === "moveFrom" ||
  item.type === "moveTo";

/**
 * The comments a run's `<w:commentReference>` children name, in source
 * order: one run may carry several, and each anchors its own comment.
 */
const commentReferenceIdsOf = (runElement: XmlElement): number[] =>
  findChildrenByNamespaceUri(
    runElement,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "commentReference",
  ).flatMap((reference) => {
    const id = Number.parseInt(getAttribute(reference, "w", "id") ?? "", 10);
    return Number.isFinite(id) ? [id] : [];
  });

// ============================================================================
// MAIN PARAGRAPH PARSER
// ============================================================================

/**
 * The paragraph's own markers. Identity attributes are resolved by URI.
 */
const PARAGRAPH_ATTRIBUTES: ReadonlySet<string> = new Set([
  "reviewCarrier",
  EMPTY_MARK_PROPERTIES_ATTRIBUTE,
]);

type ParseParagraphOptions = {
  identityUsage?: "paragraph" | "comment";
  fieldSeparators?: boolean[];
  inHeaderFooter?: boolean;
  rootXmlns?: Record<string, string>;
  /** The ledger of the package this paragraph belongs to. */
  previews: PreviewLedger;
  /** Delay run merging until a source-position-dependent enrichment pass completes. */
  runConsolidation?: "immediate" | "deferred";
};

/**
 * Parse a paragraph element (w:p)
 *
 * @param node - The w:p XML element
 * @param styles - Style map for resolving style references
 * @param theme - Theme for resolving theme colors/fonts
 * @param numbering - Numbering definitions for list info
 * @param rels - Relationship map for resolving hyperlink URLs
 * @param media - Media files map for image data
 * @param options - Parsing options for context-specific body behavior; a
 *   paragraph read without them charges its previews to no package
 * @returns Parsed Paragraph object
 */
export function parseParagraph(
  node: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null = null,
  media: Map<string, MediaFile> | null = null,
  options?: ParseParagraphOptions,
): Paragraph {
  const paragraph: Paragraph = {
    type: "paragraph",
    content: [],
  };

  // Get paragraph ID attributes (Word 2010+ uses these for collaboration).
  // OOXML types these as ST_LongHexNumber (exactly 8 hex digits); a value
  // that doesn't match is not a real Word id and downstream code (paraId
  // threading, XML serialization) must not trust it as one. Drop it rather
  // than store a malformed value — comment threading already re-derives a
  // fresh id when one is missing (see ensureThreadedCommentParaIds).
  // An id above the type's maximum is brought into range here rather than at
  // save, so the id this paragraph answers to is the id the file will carry.
  const usage = options?.identityUsage ?? "paragraph";
  const paraId =
    usage === "comment" ? commentParaIdAttribute(node) : paraIdAttribute(node);
  if (paraId && isValidHexId(paraId)) {
    paragraph.paraId = paraIdInRange(paraId);
  } else {
    readUnnamedParagraphId(paragraph, node);
  }

  const textId =
    usage === "comment" ? commentTextIdAttribute(node) : textIdAttribute(node);
  if (textId && isValidHexId(textId)) {
    paragraph.textId = paraIdInRange(textId);
  }

  // A malformed identity is still owned by the reader. A foreign attribute
  // with the same local name belongs to the source and survives an edit.
  const remainder = attributeRemainder({
    element: node,
    modelled: PARAGRAPH_ATTRIBUTES,
    modelledByUri: (attribute) =>
      isParagraphIdentityAttribute(attribute, usage),
  });
  if (remainder) {
    paragraph.preservedAttributes = remainder;
  }

  if (
    getAttributeByNamespaceUri(
      node,
      FOLIO_REVIEW_HISTORY_NAMESPACES,
      "reviewCarrier",
    ) === REVIEW_CARRIERS.TERMINAL_TABLE
  ) {
    paragraph.reviewCarrier = REVIEW_CARRIERS.TERMINAL_TABLE;
  }

  if (!options?.inHeaderFooter && paragraphStartsWithRenderedPageBreak(node)) {
    paragraph.renderedPageBreakBefore = true;
  }

  // Parse paragraph properties (w:pPr)
  const pPr = findChild(node, "w", "pPr");
  if (pPr) {
    const formattingResult = parseParagraphProperties(pPr, theme);
    if (formattingResult !== undefined) {
      paragraph.formatting = formattingResult;
    }
    const propertyChangesResult = parseParagraphPropertyChanges(
      pPr,
      theme,
      paragraph.formatting,
    );
    if (propertyChangesResult !== undefined) {
      paragraph.propertyChanges = propertyChangesResult;
    }

    const pPrMarkResult = parseParagraphMarkChange(pPr);
    if (pPrMarkResult !== undefined) {
      paragraph.pPrMark = pPrMarkResult;
    }
    const markPropertyChange = parseParagraphMarkPropertyChange(pPr, theme);
    if (markPropertyChange !== undefined)
      paragraph.markPropertyChange = markPropertyChange;

    // Check for section properties within paragraph (marks end of a section)
    const sectPr = findChild(pPr, "w", "sectPr");
    if (sectPr) {
      paragraph.sectionProperties = parseSectionProperties(sectPr);
    }
  }

  restoreEmptyMarkProperties(paragraph, node);

  // Parse paragraph contents (runs, hyperlinks, bookmarks, fields)
  const previews = options?.previews ?? standalonePreviewLedger();
  const contentsOf = (
    element: XmlElement,
    ledger: PreviewLedger,
    fieldSeparators: boolean[] | undefined,
  ): ParagraphContent[] =>
    parseParagraphContents(
      element,
      styles,
      theme,
      numbering,
      rels,
      media,
      ledger,
      "default",
      options?.rootXmlns ?? {},
      "paragraph",
      fieldSeparators,
    );
  const separatorsBefore = options?.fieldSeparators?.slice();
  let rawContent = contentsOf(node, previews, options?.fieldSeparators);
  // The split marks say how pieces were nested. Marks that build a nesting no
  // container holds, where the elements alone build none, describe no document
  // folio wrote: the pieces are read as the elements they are instead.
  if (holdsSplitPiece(node)) {
    const misplaced = misplacedContentCount(rawContent);
    const unmarked = withoutSplitPieces(node);
    if (
      misplaced > 0 &&
      misplacedContentCount(
        contentsOf(
          unmarked,
          standalonePreviewLedger(),
          separatorsBefore?.slice(),
        ),
      ) < misplaced
    ) {
      previews.release(rawContent);
      if (separatorsBefore !== undefined)
        options?.fieldSeparators?.splice(0, Infinity, ...separatorsBefore);
      rawContent = contentsOf(unmarked, previews, options?.fieldSeparators);
    }
  }

  // Text-box enrichment matches model runs to source w:r elements by position.
  // Its block parsers defer this merge until that source-dependent pass ends.
  // Version 1 kept markers take their cuts here, on whichever content the
  // paragraph keeps: the fold below reads the content as parsed.
  const consolidated = (content: ParagraphContent[]): ParagraphContent[] => {
    const cut = paragraphKeptCutsFromChanges(
      content,
      versionOneKeptMarkers,
      legacyKeptCutPiece,
    );
    return options?.runConsolidation === "deferred"
      ? cut
      : consolidateParagraphContent(cut);
  };
  paragraph.content = consolidated(rawContent);

  // Compute list rendering if this is a list item.
  //
  // `w:numId` and `w:ilvl` inherit INDEPENDENTLY (ECMA-376 §17.3.1.19): a tier
  // that states only the level keeps the id it inherits, and a tier that states
  // only the id keeps the inherited level. Word writes the level-only shape
  // whenever a styled list paragraph is demoted (`<w:numPr><w:ilvl w:val="1"/>
  // </w:numPr>` with the `w:num` named by the style), so treating a direct
  // `w:numPr` as a whole replacement dropped the id and left the paragraph
  // unnumbered. The style chain itself already merges per field
  // (mergeParagraphFormatting); this is the last tier, direct over style.
  const paragraphFormatting = paragraph.formatting;
  const directNumPr = paragraphFormatting?.numPr;
  const styleNumPr =
    paragraphFormatting?.styleId && styles
      ? styles.get(paragraphFormatting.styleId)?.pPr?.numPr
      : undefined;
  // Drives indent precedence below: true when the numbering REFERENCE came from
  // the style chain, whether or not the paragraph stated its own level. A
  // paragraph that states an id of its own, the reserved cancellation
  // included, owns the reference and keeps its own indents.
  const numPrFromStyle =
    styleNumPr !== undefined &&
    (directNumPr === undefined || directNumPr.kind === "levelOnly");
  let effectiveNumPr = directNumPr;
  if (paragraphFormatting && numPrFromStyle) {
    effectiveNumPr = mergeParagraphNumbering(styleNumPr, directNumPr);
    // Keep the stated override: absent and level-only numbering inherit the
    // style's reference without turning it into an authored paragraph id.
    paragraphFormatting.numPrFromStyle = styleNumPr;
  }

  const resolvedNumbering = resolveParagraphNumbering(effectiveNumPr);
  if (numbering) {
    if (resolvedNumbering.kind === "reference") {
      const { numId, ilvl } = resolvedNumbering;
      const level = numbering.getLevel(numId, ilvl);
      // The definition's part of the rendering comes from the one derivation
      // an edit's normalization uses too, so a paragraph an edit numbers has
      // the rendering this parse gives it.
      const listRendering = level
        ? computeListRendering({ numId, ilvl }, numbering)
        : null;
      if (level && listRendering !== null) {
        // Count inline LISTNUM (default-list) complex fields this paragraph
        // carries. Word advances the counter at `ilvl + 1` for each, so a
        // later sibling at that depth picks up the next letter. We also
        // fold each LISTNUM's cached display value into the marker text and
        // strip the field (plus its trailing tab, which Word swallowed into
        // the marker zone) from the inline content — that way the host
        // paragraph's marker zone reads "7.1[gap](a)" and the body text on
        // line 1 begins at the same column as the wrapped lines below.
        // The fold reads the content as parsed, before runs are merged: the
        // captures are keyed to the runs the walk produced.
        // Most paragraphs hold no field at all, and so nothing to fold.
        const fold = rawContent.some((item) => item.type === "complexField")
          ? foldListNumberFields(rawContent, sourceMarkupOf)
          : { content: rawContent, cached: [], fieldCount: 0 };
        // A bullet's marker is its glyph alone, and a marker with no text of
        // its own has nothing to show a field after: neither hides one.
        const markerShowsFields =
          !listRendering.isBullet &&
          level.lvlText !== "" &&
          !level.lvlText.includes("\t");
        if (fold.cached.length > 0 && markerShowsFields) {
          // Bookmark and comment-range markers can stand between a field and
          // its trailing tab; the fold steps over them, so the tab still
          // leaves the line and the markers stay. The field and the tab stay
          // in the content as markup that shows nothing, where they stood.
          paragraph.content = consolidated(fold.content);
          listRendering.foldedMarkerSuffix = fold.cached.join(" ");
          listRendering.marker = `${listRendering.marker}\t${listRendering.foldedMarkerSuffix}`;
          const nextLevel = numbering.getLevel(numId, ilvl + 1);
          if (
            nextLevel?.pPr?.hangingIndent === true &&
            nextLevel.pPr.indentFirstLine !== undefined
          ) {
            // `indentFirstLine` is negative for hanging indents — the
            // marker column sits at the indent's positive distance.
            const hangingTwips = -nextLevel.pPr.indentFirstLine;
            if (hangingTwips > 0) {
              listRendering.markerSecondSlotOffsetTwips = hangingTwips;
            }
          }
        }
        if (fold.fieldCount > 0) {
          listRendering.implicitChildLevelAdvances = fold.fieldCount;
        }
        paragraph.listRendering = listRendering;

        // Apply level's paragraph properties (indentation) as defaults.
        // Per OOXML spec, direct w:ind on the paragraph overrides numbering
        // level indent — only use numbering indent as fallback.
        //
        // Apply the binding style's own indent groups after the level. An
        // ancestor's indent enters the cascade before that style's level.
        // Direct paragraph numbering applies the level over the style.
        const styleId =
          paragraph.formatting?.styleId ??
          (styles
            ? resolveDefaultParagraphStyle(styles.values())?.styleId
            : undefined);
        const styleInd = styleChainInd(styleId, styles);
        const bindingInd = numPrFromStyle
          ? ((styleId
              ? styles?.get(styleId)?.pPr?.numberingStyleIndentOverrides
              : undefined) ?? styleInd)
          : { left: false, firstLine: false };
        if (level.pPr) {
          if (!paragraph.formatting) {
            paragraph.formatting = {};
          }
          const directInd = pPr ? findChild(pPr, "w", "ind") : null;
          const hasDirectLeft = hasAttributeAnySpelling(
            directInd,
            "CT_Ind @left",
          );
          // ECMA-376 §17.3.1.12: w:firstLine and w:hanging are two spellings
          // of one first-line offset, so a direct w:ind stating either one,
          // including "0", replaces the numbering level's offset.
          const hasDirectFirstLineOrHanging =
            parseNumericAttribute(directInd, "w", "firstLine") !== undefined ||
            parseNumericAttribute(directInd, "w", "hanging") !== undefined;

          // An inherited zero with no style indent to override is the absent
          // default. Materializing it makes the reopened reader report an
          // authored indentation that the live paragraph never stated.
          if (
            !hasDirectLeft &&
            !bindingInd.left &&
            level.pPr.indentLeft !== undefined &&
            (level.pPr.indentLeft !== 0 || styleInd.left)
          ) {
            paragraph.formatting.indentLeft = level.pPr.indentLeft;
          }
          if (
            !hasDirectFirstLineOrHanging &&
            !bindingInd.firstLine &&
            numberingLevelHasMarkerSlot(level) &&
            (level.pPr.indentFirstLine !== 0 || styleInd.firstLine)
          ) {
            if (level.pPr.indentFirstLine !== undefined) {
              paragraph.formatting.indentFirstLine = level.pPr.indentFirstLine;
            }
            if (level.pPr.hangingIndent !== undefined) {
              paragraph.formatting.hangingIndent = level.pPr.hangingIndent;
            }
          }
        }
      }
    }
  }

  if (pPr) {
    assignParagraphPropertySource(
      paragraph,
      captureParagraphPropertySource(pPr, paragraph),
    );
  }

  return paragraph;
}

/**
 * Which indent groups the basedOn chain defines: `left` (w:ind left) and
 * `firstLine` (w:ind firstLine/hanging). Walks from the given style up the
 * chain, stopping at a style that removes numbering; cycles are guarded.
 * Grouping matches listAttrsFromResolvedStyle.
 */
function styleChainInd(
  styleId: string | undefined,
  styles?: StyleMap | null,
): { left: boolean; firstLine: boolean } {
  const result = { left: false, firstLine: false };
  if (!styleId || !styles) {
    return result;
  }
  const seen = new Set<string>();
  let current: string | undefined = styleId;
  while (current && !seen.has(current)) {
    seen.add(current);
    const style = styles.get(current);
    if (!style) {
      break;
    }
    const p = style.pPr;
    if (p) {
      result.left ||= p.indentLeft !== undefined;
      result.firstLine ||=
        p.indentFirstLine !== undefined || p.hangingIndent !== undefined;
    }
    // A style that removes numbering (`w:numId w:val="0"`) already resolved
    // which of its base's indents survive; the bases above it add nothing.
    if ((result.left && result.firstLine) || p?.numPr?.kind === "none") {
      break;
    }
    current = style.basedOn;
  }
  return result;
}

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

const getRunContentText = (content: RunContent): string => {
  switch (content.type) {
    case "text":
      return content.text;
    case "tab":
      return "\t";
    case "break":
      return content.breakType === "page" ? "\f" : "\n";
    case "noBreakHyphen":
      return "\u2011";
    case "softHyphen":
      return "\u00ad";
    // Preserved markup is opaque except for the text it puts on the line:
    // `w:ruby` renders its `w:rubyBase` as the word a reader reads.
    case "preservedXml":
      return content.text;
    case "drawing":
    case "endnoteRef":
    case "fieldChar":
    case "footnoteRef":
    case "instrText":
    case "noteMarker":
    case "renderedPageBreak":
    case "shape":
    case "symbol":
      return "";
    default: {
      const unsupported: never = content;
      return panic(
        `Unsupported run content in plain-text extraction: ${JSON.stringify(unsupported)}`,
      );
    }
  }
};

const getRunText = (run: Run): string => {
  if (run.formatting?.hidden === true) {
    return "";
  }
  return run.content.map(getRunContentText).join("");
};

const getHyperlinkText = (hyperlink: Hyperlink): string =>
  hyperlink.children
    .map((child) => {
      switch (child.type) {
        case "run":
          return getRunText(child);
        case "bookmarkStart":
        case "bookmarkEnd":
        case "commentRangeStart":
        case "commentRangeEnd":
        case "commentReference":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          return "";
        // Opaque markup contributes whatever it puts on the line, which is
        // nothing except for a transparent wrapper such as `w:customXml`.
        case "preservedInline":
          return child.text;
        // A transparent wrapper puts its content on the line, unchanged.
        case "inlineWrapper":
          return child.content.map(getParagraphContentText).join("");
        // A field reads as its cached result, as it does outside a link.
        case "complexField":
          return getParagraphContentText(child);
        default: {
          const unsupported: never = child;
          return panic(
            `Unsupported hyperlink child in plain-text extraction: ${JSON.stringify(unsupported)}`,
          );
        }
      }
    })
    .join("");

const getParagraphContentText = (content: ParagraphContent): string => {
  switch (content.type) {
    case "run":
      return getRunText(content);
    case "hyperlink":
      return getHyperlinkText(content);
    case "simpleField":
      return content.content.map(getParagraphContentText).join("");
    case "complexField":
      return content.fieldResult.map(getRunText).join("");
    case "inlineSdt":
      return content.content.map(getParagraphContentText).join("");
    case "insertion":
    case "moveTo":
    // A bidirectional wrapper changes how its text is laid out and not what
    // the text is, so plain text reads straight through it.
    case "inlineWrapper":
      return content.content.map(getParagraphContentText).join("");
    case "deletion":
    case "moveFrom":
      return "";
    case "mathEquation":
      return content.plainText ?? "";
    // Opaque markup. Its text is what it puts on the line, which a
    // transparent wrapper such as `w:customXml` has and a marker element
    // does not.
    case "preservedInline":
      return content.text;
    case "bookmarkEnd":
    case "bookmarkStart":
    case "commentRangeEnd":
    case "commentRangeStart":
    case "commentReference":
    case "moveFromRangeEnd":
    case "moveFromRangeStart":
    case "moveToRangeEnd":
    case "moveToRangeStart":
      return "";
    default: {
      const unsupported: never = content;
      return panic(
        `Unsupported paragraph content in plain-text extraction: ${JSON.stringify(unsupported)}`,
      );
    }
  }
};

/**
 * Get plain text from a paragraph
 *
 * @param paragraph - Parsed Paragraph object
 * @returns Concatenated text content
 */
export function getParagraphText(paragraph: Paragraph): string {
  return paragraph.content.map(getParagraphContentText).join("");
}

/**
 * Check if a paragraph is empty (no visible content)
 *
 * @param paragraph - Parsed Paragraph object
 * @returns true if paragraph has no visible content
 */
export function isEmptyParagraph(paragraph: Paragraph): boolean {
  return (
    getParagraphText(paragraph).trim() === "" &&
    !paragraph.content.some(
      (c) =>
        c.type === "run" &&
        c.content.some((rc) => rc.type === "drawing" || rc.type === "shape"),
    )
  );
}

/**
 * Check if a paragraph is a list item
 *
 * @param paragraph - Parsed Paragraph object
 * @returns true if paragraph has numbering properties
 */
export function isListItem(paragraph: Paragraph): boolean {
  return (
    paragraphNumberingReferenceId(
      mergeParagraphNumbering(
        paragraph.formatting?.numPrFromStyle,
        paragraph.formatting?.numPr,
      ),
    ) !== undefined
  );
}

/**
 * Get the list level of a paragraph (0-8)
 *
 * @param paragraph - Parsed Paragraph object
 * @returns List level or undefined if not a list item
 */
export function getListLevel(paragraph: Paragraph): number | undefined {
  const resolved = resolveParagraphNumbering(
    mergeParagraphNumbering(
      paragraph.formatting?.numPrFromStyle,
      paragraph.formatting?.numPr,
    ),
  );
  return resolved.kind === "reference" ? resolved.ilvl : undefined;
}

/**
 * Check if paragraph has a specific style
 *
 * @param paragraph - Parsed Paragraph object
 * @param styleId - Style ID to check for
 * @returns true if paragraph has the specified style
 */
export function hasStyle(paragraph: Paragraph, styleId: string): boolean {
  return paragraph.formatting?.styleId === styleId;
}

/**
 * Check if paragraph starts with a template variable {{...}}
 *
 * @param paragraph - Parsed Paragraph object
 * @returns The variable name or null
 */
export function getTemplateVariable(paragraph: Paragraph): string | null {
  const text = getParagraphText(paragraph);
  const start = text.indexOf("{{");
  if (start === -1) {
    return null;
  }
  const end = text.indexOf("}}", start + 2);
  if (end === -1 || end === start + 2) {
    return null;
  }
  return text.slice(start + 2, end);
}
