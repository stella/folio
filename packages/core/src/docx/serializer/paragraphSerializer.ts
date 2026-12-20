/**
 * Paragraph Serializer - Serialize paragraphs to OOXML XML
 *
 * Converts Paragraph objects back to <w:p> XML format for DOCX files.
 * Handles all paragraph properties and child content (runs, hyperlinks, fields, bookmarks).
 *
 * OOXML Reference:
 * - Paragraph: w:p
 * - Paragraph properties: w:pPr
 * - Runs, hyperlinks, bookmarks, fields as child elements
 */

import { panic, TaggedError, type TaggedErrorClass } from "better-result";

import {
  escapeXmlAttribute,
  escapeXmlText,
  serializeOnOffElement,
} from "@stll/docx-core";
import {
  finalizeParagraphFormatting,
  PARAGRAPH_MARK_CHANGE_KINDS,
  paragraphMarkRecords,
} from "@stll/docx-core/model";
import { SEQUENCE_CHILDREN } from "@stll/docx-core/schema";

import {
  type ModeledParagraphFormattingEmission,
  modelParagraphFormattingEmission,
  replayableNumberingChangeXml,
  serializeParagraphPropertySet,
} from "../../internal/paragraphFormattingSerialization";
import type {
  ComplexField,
  Hyperlink,
  InlineSdt,
  InlineWrapper,
  Paragraph,
  ParagraphContent,
  ParagraphFormatting,
  ParagraphMarkChange,
  ParagraphMarkChangeKind,
  ParagraphMarkPropertyChange,
  ParagraphPropertyChange,
  PreservedInline,
  Run,
  SectionProperties,
  SimpleField,
  TextFormatting,
  TrackedRunChange,
} from "../../types/document";
import { serializePreservedAttributes } from "../attributeRemainder";
import {
  CONTAINER_CHILDREN,
  TRACKED_RUN_WORDPROCESSING_CHILDREN,
} from "../containerChildren.gen";
import { parseSimpleField as parseCapturedSimpleField } from "../fieldParser";
import { fieldStateAttributes } from "../fieldState";
import { serializeEmptyMarkProperties } from "../paragraphMarkPropertyPresence";
import {
  getParagraphPropertySource,
  paragraphFormattingWithAuthoredIndentation,
  paragraphPropertySourceMatchesAuthoredIndentation,
  paragraphPropertySourceMatchesEmission,
} from "../paragraphPropertySource";
import {
  serializeParagraphMarkResolutionJoin,
  serializeParagraphPropertyChangeOwner,
  serializeResolutionJoins,
  serializeSplitResolutionPiece,
} from "../reviewResolutionProvenance";
import { serializePreviousRunProperties } from "../runPropertyPresence";
import {
  DATE_UTC_ATTRIBUTE,
  DATE_UTC_NAMESPACE_URI,
} from "../trackedChangeInfo";
import { toTransitionalNamespaceUri } from "../transitionalSpelling";
import {
  captureVerbatimXml,
  createCapturedXmlSanitizer,
} from "../verbatimCapture";
import {
  cloneElement,
  getChildElements,
  getLocalName,
  NAMESPACES,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
  type XmlNamespaceScope,
} from "../xmlParser";
import { writeGroupTextBoxesBack } from "./groupTextBoxWriteBack";
import {
  serializeBookmarkMarker,
  serializeCommentRangeMarker,
  serializeMoveRangeMarker,
} from "./markupRangeAttributes";
// oxlint-disable-next-line import/no-cycle -- OOXML model is mutually recursive: paragraphs hold runs, shape-textbox runs hold paragraphs
import { serializeRun, serializeShapeTextBody } from "./runSerializer";
import { serializeSdtWrapper } from "./sdtPropertiesSerializer";
import { serializeSectionProperties } from "./sectionPropertiesSerializer";
import {
  type OwnedRunPropertyChild,
  serializeTextFormatting,
} from "./textFormattingSerializer";
import { serializeTrackedChangeAttributes } from "./trackedChangeAttributes";

// ============================================================================
// PARAGRAPH PROPERTIES SERIALIZATION
// ============================================================================

/**
 * Serialize paragraph formatting properties to w:pPr XML
 */
function serializeParagraphMarkChange(mark: ParagraphMarkChange): string {
  return paragraphMarkRecords(mark)
    .toSorted(
      (left, right) =>
        MARK_RECORD_RANKS[left.kind] - MARK_RECORD_RANKS[right.kind],
    )
    .map(({ kind, info }) => {
      const join =
        info === mark.info ? serializeParagraphMarkResolutionJoin(mark) : "";
      return `<w:${kind} ${serializeTrackedChangeAttributes(info)}${join}/>`;
    })
    .join("");
}

/** The order the schema gives the records of a mark. */
const MARK_RECORD_RANKS = {
  ins: 0,
  del: 1,
  moveFrom: 2,
  moveTo: 3,
} as const satisfies Record<ParagraphMarkChangeKind, number>;

const serializeParagraphMarkPropertyChange = ({
  info,
  previousFormatting,
  previousMarkRecords = [],
}: ParagraphMarkPropertyChange): string => {
  const { runProperties, runInWithNext } = previousFormatting ?? {};
  const previous = serializeTextFormatting(runProperties, [
    ...previousMarkRecords.map(
      ({ kind, info: earlier }): OwnedRunPropertyChild => [
        kind,
        `<w:${kind} ${serializeTrackedChangeAttributes(earlier)}/>`,
      ],
    ),
    ...(runInWithNext === undefined
      ? []
      : [
          [
            "specVanish",
            serializeOnOffElement(runInWithNext, "specVanish"),
          ] satisfies OwnedRunPropertyChild,
        ]),
  ]);
  return `<w:rPrChange ${serializeTrackedChangeAttributes(info)}${serializePreviousRunProperties(runProperties)}>${previous || "<w:rPr/>"}</w:rPrChange>`;
};

type SerializeParagraphFormattingOptions = {
  propertyChanges?: ParagraphPropertyChange[] | undefined;
  paragraphMarkChange?: ParagraphMarkChange | undefined;
  markPropertyChange?: ParagraphMarkPropertyChange | undefined;
  propertySource?: ParagraphPropertySource | undefined;
  sourceParagraph?: Paragraph | undefined;
  sectionProperties?: SectionProperties | undefined;
};

type ParagraphPropertySource = NonNullable<
  ReturnType<typeof getParagraphPropertySource>
>;

const RESERVED_PARAGRAPH_PROPERTY_CHILDREN = new Set(["pPrChange", "sectPr"]);
/**
 * Revision records a captured `w:pPr` may not carry into a replay.
 *
 * The revision records inside `w:numPr` are not among them: the model holds
 * `w:numberingChange` and `w:ins`, and the serializer writes both back, so both
 * paths keep them. Refusing the capture used to force a rebuild that could not
 * write the records, which turned a replay gate into a lost revision.
 */
const RESERVED_PARAGRAPH_CAPTURE_CHILDREN: ReadonlySet<string> = new Set([
  ...RESERVED_PARAGRAPH_PROPERTY_CHILDREN,
  ...PARAGRAPH_MARK_CHANGE_KINDS,
  "cellDel",
  "cellIns",
  "cellMerge",
  "rPrChange",
  "tblGridChange",
  "tblPrChange",
  "tcPrChange",
  "trPrChange",
]);
const PARAGRAPH_PROPERTY_ROOT_NAME = new Set(["pPr"]);
const WORDPROCESSINGML_NAMESPACE = new Set([NAMESPACES.w]);
const PARAGRAPH_APPEND_PREFIXES = new Map([
  ["w", NAMESPACES.w],
  ["r", NAMESPACES.r],
  ["w15", NAMESPACES.w15],
]);
/**
 * The order a replayed `w:pPr` has to already be in, from the generated table.
 *
 * This used to be the same list written out again, which is a mirror of the
 * order the writer emits: the two could disagree and a capture the gate let
 * through would then be markup the rebuild would never have written.
 * `w:sectPr` and `w:pPrChange` are in the generated list and are refused
 * before this map is consulted, because they have their own lifecycles.
 */
const PARAGRAPH_PROPERTY_CHILD_ORDER = new Map<string, number>(
  SEQUENCE_CHILDREN["paragraph-properties"].map((name, index) => [name, index]),
);
/**
 * `EG_RPrBase`: the paragraph mark's `w:rPr` children a replay may carry.
 *
 * Derived from the generated declared-child list rather than restated, so the
 * set a capture is checked against and the set the parser makes a decision for
 * are one list. The revisions `CT_ParaRPr` adds around it are excluded here
 * and refused by {@link RESERVED_PARAGRAPH_CAPTURE_CHILDREN}, which is what
 * keeps a replayed `w:pPr` from carrying a revision the model also writes.
 */
const PARAGRAPH_MARK_BASE_CHILDREN: ReadonlySet<string> = new Set(
  CONTAINER_CHILDREN["run-properties"].filter(
    (name) => !RESERVED_PARAGRAPH_CAPTURE_CHILDREN.has(name),
  ),
);
const PARAGRAPH_NESTED_PROPERTY_CHILDREN: ReadonlyMap<
  string,
  ReadonlySet<string>
> = new Map([
  ["numPr", new Set(["ilvl", "numId", "numberingChange"])],
  ["pBdr", new Set(["top", "left", "bottom", "right", "between", "bar"])],
  ["tabs", new Set(["tab"])],
  ["rPr", PARAGRAPH_MARK_BASE_CHILDREN],
]);

const resolveNamespaceBinding = (
  scope: XmlNamespaceScope | undefined,
  prefix: string,
): string | undefined => {
  for (let current = scope; current; current = current.parent) {
    const value = current.bindings.get(prefix);
    if (value !== undefined) {
      return value;
    }
  }
  return undefined;
};

const hasDescendantNamed = (
  element: XmlElement,
  namespaceUri: string,
  localName: string,
): boolean => {
  const pending = [...getChildElements(element)];
  while (pending.length > 0) {
    const child = pending.pop();
    if (!child) {
      continue;
    }
    if (
      getLocalName(child.name) === localName &&
      toTransitionalNamespaceUri(child.namespaceUri ?? "") === namespaceUri
    ) {
      return true;
    }
    for (const descendant of getChildElements(child)) {
      pending.push(descendant);
    }
  }
  return false;
};

const hasInvalidParagraphPropertyRevision = (root: XmlElement): boolean => {
  const pending = [...getChildElements(root)];
  while (pending.length > 0) {
    const element = pending.pop();
    if (!element) {
      continue;
    }
    if (
      toTransitionalNamespaceUri(element.namespaceUri ?? "") === NAMESPACES.w
    ) {
      const localName = getLocalName(element.name);
      if (RESERVED_PARAGRAPH_CAPTURE_CHILDREN.has(localName)) {
        return true;
      }
    }
    for (const child of getChildElements(element)) {
      pending.push(child);
    }
  }
  return false;
};

const hasInvalidParagraphPropertyShape = (root: XmlElement): boolean => {
  const pending = getChildElements(root).map((element) => ({
    element,
    parent: root,
  }));
  if (
    (root.elements ?? []).some(
      (child) =>
        child.type === "text" && String(child.text ?? "").trim() !== "",
    )
  ) {
    return true;
  }
  while (pending.length > 0) {
    const entry = pending.pop();
    if (!entry) {
      continue;
    }
    const { element, parent } = entry;
    if (
      (element.elements ?? []).some(
        (child) =>
          child.type === "text" && String(child.text ?? "").trim() !== "",
      )
    ) {
      return true;
    }
    const isWordprocessingElement =
      toTransitionalNamespaceUri(element.namespaceUri ?? "") === NAMESPACES.w;
    if (isWordprocessingElement && parent !== root) {
      if (
        toTransitionalNamespaceUri(parent.namespaceUri ?? "") !== NAMESPACES.w
      ) {
        return true;
      }
      const allowedChildren = PARAGRAPH_NESTED_PROPERTY_CHILDREN.get(
        getLocalName(parent.name),
      );
      if (!allowedChildren?.has(getLocalName(element.name))) {
        return true;
      }
    }
    for (const child of getChildElements(element)) {
      pending.push({ element: child, parent: element });
    }
  }
  return false;
};

const sourceShadowsDateUtcPrefix = (sourceXml: string): boolean => {
  const root = parseXml(sourceXml, OOXML_NAMESPACE_SCOPE).elements?.at(0);
  if (!root || root.type !== "element") {
    return true;
  }
  const pending = [root];
  while (pending.length > 0) {
    const element = pending.pop();
    if (!element) {
      continue;
    }
    const resolved = resolveNamespaceBinding(element.namespaceScope, "w16du");
    if (resolved !== undefined && resolved !== DATE_UTC_NAMESPACE_URI) {
      return true;
    }
    for (const child of getChildElements(element)) {
      pending.push(child);
    }
  }
  return false;
};

const hasInvalidParagraphMarkProperties = (root: XmlElement): boolean => {
  for (const child of getChildElements(root)) {
    if (toTransitionalNamespaceUri(child.namespaceUri ?? "") !== NAMESPACES.w) {
      continue;
    }
    const localName = getLocalName(child.name);
    if (!PARAGRAPH_MARK_BASE_CHILDREN.has(localName)) {
      return true;
    }
  }
  return false;
};

const replayableParagraphPropertySourceXml = createCapturedXmlSanitizer({
  allowedLocalNames: PARAGRAPH_PROPERTY_ROOT_NAME,
  allowedNamespaceUris: WORDPROCESSINGML_NAMESPACE,
  inheritedNamespaceScope: OOXML_NAMESPACE_SCOPE,
  requiredNamespaceBindings: PARAGRAPH_APPEND_PREFIXES,
  validate: (root) => {
    let paragraphMarkProperties: XmlElement | null = null;
    const seenChildren = new Set<string>();
    let previousChildOrder = -1;
    for (const child of getChildElements(root)) {
      const localName = getLocalName(child.name);
      const isWordprocessingChild =
        toTransitionalNamespaceUri(child.namespaceUri ?? "") === NAMESPACES.w;
      if (isWordprocessingChild) {
        if (RESERVED_PARAGRAPH_PROPERTY_CHILDREN.has(localName)) {
          return false;
        }
        const childOrder = PARAGRAPH_PROPERTY_CHILD_ORDER.get(localName);
        if (
          childOrder === undefined ||
          seenChildren.has(localName) ||
          childOrder < previousChildOrder
        ) {
          return false;
        }
        seenChildren.add(localName);
        previousChildOrder = childOrder;
      }
      if (localName !== "rPr" || !isWordprocessingChild) {
        if (hasDescendantNamed(child, NAMESPACES.w, "rPr")) {
          return false;
        }
        continue;
      }
      if (
        paragraphMarkProperties !== null ||
        toTransitionalNamespaceUri(
          resolveNamespaceBinding(child.namespaceScope, "w") ?? "",
        ) !== NAMESPACES.w
      ) {
        return false;
      }
      paragraphMarkProperties = child;
    }
    return !(
      (paragraphMarkProperties &&
        hasInvalidParagraphMarkProperties(paragraphMarkProperties)) ||
      hasInvalidParagraphPropertyShape(root) ||
      hasInvalidParagraphPropertyRevision(root)
    );
  },
});

const verifiedParagraphPropertySource = (
  formatting: ModeledParagraphFormattingEmission,
  source: ParagraphPropertySource | undefined,
): string | null => {
  if (!source) {
    return null;
  }
  const replayableSource = replayableParagraphPropertySourceXml(source.xml);
  if (replayableSource === null) {
    return null;
  }
  return paragraphPropertySourceMatchesEmission(source, formatting)
    ? replayableSource
    : null;
};

const withTrailingParagraphPropertyChildren = (
  sourceXml: string,
  children: readonly string[],
): string => {
  const written = children.join("");
  if (written.length === 0) {
    return sourceXml;
  }
  const selfClosing = /^<((?:[A-Za-z_][\w.-]*:)?pPr)\b([^>]*)\/>$/u.exec(
    sourceXml,
  );
  if (selfClosing) {
    const [, name, attrs] = selfClosing;
    return `<${name}${attrs}>${written}</${name}>`;
  }
  const close = sourceXml.lastIndexOf("</");
  return close === -1
    ? sourceXml
    : `${sourceXml.slice(0, close)}${written}${sourceXml.slice(close)}`;
};

type ParagraphMarkRevisionXml = { prefix: string; suffix: string };
const withParagraphMarkChange = (
  sourceXml: string,
  { prefix, suffix }: ParagraphMarkRevisionXml,
): string => {
  const root = parseXml(sourceXml, OOXML_NAMESPACE_SCOPE).elements?.at(0);
  if (!root || root.type !== "element") {
    panic(
      "A validated paragraph-property capture could not be parsed for composition",
    );
  }
  const elementsOf = (xml: string) =>
    xml === "" ? [] : (parseXml(xml, OOXML_NAMESPACE_SCOPE).elements ?? []);
  const start = elementsOf(prefix);
  const end = elementsOf(suffix);
  const elements = [...(root.elements ?? [])];
  const paragraphMarkIndex = elements.findIndex(
    (child) =>
      child.type === "element" &&
      getLocalName(child.name) === "rPr" &&
      toTransitionalNamespaceUri(child.namespaceUri ?? "") === NAMESPACES.w,
  );
  if (paragraphMarkIndex === -1) {
    elements.push(
      cloneElement(root, {
        name: "w:rPr",
        attributes: {},
        elements: [...start, ...end],
      }),
    );
  } else {
    const paragraphMarkProperties = elements[paragraphMarkIndex];
    if (
      !paragraphMarkProperties ||
      paragraphMarkProperties.type !== "element"
    ) {
      panic(
        "A validated paragraph-mark property node disappeared during composition",
      );
    }
    elements[paragraphMarkIndex] = cloneElement(paragraphMarkProperties, {
      elements: [...start, ...(paragraphMarkProperties.elements ?? []), ...end],
    });
  }
  return captureVerbatimXml(cloneElement(root, { elements }));
};

const serializeParagraphFormattingWithOptions = (
  formatting: ParagraphFormatting | undefined,
  {
    propertyChanges,
    paragraphMarkChange,
    markPropertyChange,
    propertySource,
    sourceParagraph,
    sectionProperties,
  }: SerializeParagraphFormattingOptions = {},
): string => {
  const modeledFormatting = modelParagraphFormattingEmission(formatting);
  // Suggested editor-only history is stripped before it reaches the document
  // model, so every entry here would serialize as a sibling w:pPrChange.
  const serializablePropertyChangeCount = propertyChanges?.length ?? 0;
  if (serializablePropertyChangeCount > 1) {
    panic("A paragraph cannot serialize more than one w:pPrChange", {
      count: serializablePropertyChangeCount,
    });
  }
  const paragraphMarkXml = paragraphMarkChange
    ? serializeParagraphMarkChange(paragraphMarkChange)
    : "";
  const markPropertyChangeXml = markPropertyChange
    ? serializeParagraphMarkPropertyChange(markPropertyChange)
    : "";
  const sectionPropertiesXml = serializeSectionProperties(sectionProperties);
  const propertyChangesXml = (propertyChanges ?? []).map((change) =>
    serializeParagraphPropertyChange(change),
  );
  const composedChildrenUseDateUtc = [
    paragraphMarkXml,
    markPropertyChangeXml,
    sectionPropertiesXml,
    ...propertyChangesXml,
  ].some((xml) => xml.includes(`${DATE_UTC_ATTRIBUTE}=`));
  const verifiedSource =
    sourceParagraph &&
    !paragraphPropertySourceMatchesAuthoredIndentation(sourceParagraph)
      ? null
      : verifiedParagraphPropertySource(modeledFormatting, propertySource);
  if (
    verifiedSource !== null &&
    (!composedChildrenUseDateUtc || !sourceShadowsDateUtcPrefix(verifiedSource))
  ) {
    const sourceWithMark =
      paragraphMarkXml || markPropertyChangeXml
        ? withParagraphMarkChange(verifiedSource, {
            prefix: paragraphMarkXml,
            suffix: markPropertyChangeXml,
          })
        : verifiedSource;
    return withTrailingParagraphPropertyChildren(sourceWithMark, [
      sectionPropertiesXml,
      ...propertyChangesXml,
    ]);
  }

  return serializeParagraphPropertySet({
    formatting: sourceParagraph
      ? paragraphFormattingWithAuthoredIndentation(sourceParagraph)
      : formatting,
    markPropertiesPrefixXml: paragraphMarkXml,
    markPropertiesSuffixXml: markPropertyChangeXml,
    sectionPropertiesXml,
    propertyChangesXml,
  });
};

export function serializeParagraphFormatting(
  formatting: ParagraphFormatting | undefined,
  propertyChanges?: ParagraphPropertyChange[],
  paragraphMarkChange?: ParagraphMarkChange,
  markPropertyChange?: ParagraphMarkPropertyChange,
): string {
  return serializeParagraphFormattingWithOptions(formatting, {
    propertyChanges,
    paragraphMarkChange,
    markPropertyChange,
  });
}

function extractPPrInner(pPrXml: string): string {
  if (!pPrXml.startsWith("<w:pPr>") || !pPrXml.endsWith("</w:pPr>")) {
    return "";
  }
  return pPrXml.slice("<w:pPr>".length, -"</w:pPr>".length);
}

function serializeParagraphPropertyChange(
  change: ParagraphPropertyChange,
): string {
  const previousPPrXml =
    serializeParagraphFormatting(change.previousFormatting) || "<w:pPr/>";
  const previousPPrInner = extractPPrInner(previousPPrXml);
  const normalizedPreviousPPr =
    previousPPrInner.length > 0
      ? `<w:pPr>${previousPPrInner}</w:pPr>`
      : "<w:pPr/>";
  return `<w:pPrChange ${serializeTrackedChangeAttributes(change.info)}${serializeParagraphPropertyChangeOwner(change)}>${normalizedPreviousPPr}</w:pPrChange>`;
}

// ============================================================================
// CONTENT SERIALIZATION
// ============================================================================

/** The attribute list of a `w:hyperlink`, without its children. */
function hyperlinkAttributes(hyperlink: Hyperlink): string {
  const attrs: string[] = [];

  if (hyperlink.rId) {
    attrs.push(`r:id="${escapeXmlAttribute(hyperlink.rId)}"`);
  }

  if (hyperlink.anchor) {
    attrs.push(`w:anchor="${escapeXmlAttribute(hyperlink.anchor)}"`);
  }

  if (hyperlink.tooltip) {
    attrs.push(`w:tooltip="${escapeXmlAttribute(hyperlink.tooltip)}"`);
  }

  if (hyperlink.target) {
    attrs.push(`w:tgtFrame="${escapeXmlAttribute(hyperlink.target)}"`);
  }

  // Round-trip an explicit `w:history` either way: the parser sets `history`
  // only from a present `w:history`, so an absent attribute stays absent.
  if (hyperlink.history === true) {
    attrs.push('w:history="1"');
  } else if (hyperlink.history === false) {
    attrs.push('w:history="0"');
  }

  if (hyperlink.docLocation) {
    attrs.push(`w:docLocation="${escapeXmlAttribute(hyperlink.docLocation)}"`);
  }

  return attrs.length > 0 ? ` ${attrs.join(" ")}` : "";
}

/** One `w:hyperlink` child, written with the link's own spelling. */
function serializeHyperlinkChild(
  child: Hyperlink["children"][number],
  spelling: RunTextSpelling,
): string {
  switch (child.type) {
    case "run":
      return serializeInlineRun(child, spelling);
    case "bookmarkStart":
      return serializeBookmarkMarker(child);
    case "bookmarkEnd":
      return serializeBookmarkMarker(child);
    case "commentRangeStart":
    case "commentRangeEnd":
      return serializeParagraphContent(child, spelling);
    case "commentReference":
      return commentReferenceRun(child.id);
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
      return serializeMoveRangeMarker(child);
    // A transparent wrapper the link was authored around, written where the
    // author put it and carrying the link's spelling down to its runs.
    case "inlineWrapper":
      return serializeParagraphContent(child, spelling);
    // Opaque markup, replayed between the same two children it was read
    // between, so a permission range or a proofing error does not leave the
    // link it was authored inside.
    case "preservedInline":
      return child.xml;
    // A field the link holds whole, written inside it as it was read: a
    // table of contents entry's page number follows the entry's link.
    case "complexField": {
      const xml = serializeComplexField(child);
      return spelling === "deletedText" ? rewriteRunTextAsDeleted(xml) : xml;
    }
    default: {
      const unwritten: never = child;
      return unwritten;
    }
  }
}

/**
 * Serialize a hyperlink (w:hyperlink)
 */
function serializeHyperlink(
  hyperlink: Hyperlink,
  spelling: RunTextSpelling = "text",
): string {
  const childrenXml = hyperlink.children
    .map((child) => serializeHyperlinkChild(child, spelling))
    .join("");
  return `<w:hyperlink${hyperlinkAttributes(hyperlink)}>${childrenXml}</w:hyperlink>`;
}

/** Serialize a simple field without changing its authored OOXML field form. */
function serializeSimpleField(field: SimpleField): string {
  const attrs = [
    `w:instr="${escapeXmlAttribute(field.instruction)}"`,
    ...fieldStateAttributes(field),
  ];

  const contentXml = field.content
    .map((item) => serializeParagraphContent(item))
    .join("");

  return `<w:fldSimple ${attrs.join(" ")}>${contentXml}</w:fldSimple>`;
}

const replayableFormFieldDataXml = createCapturedXmlSanitizer({
  allowedLocalNames: new Set(["ffData"]),
  allowedNamespaceUris: WORDPROCESSINGML_NAMESPACE,
  inheritedNamespaceScope: OOXML_NAMESPACE_SCOPE,
});

/** Serialize a complex field as structural fldChar runs and its content runs. */
function serializeComplexField(field: ComplexField): string {
  const parts: string[] = [];

  // Formatting for the structural runs (begin/separate/end). Prefer the field's
  // captured run formatting: the parser re-captures ComplexField.formatting from
  // the first non-empty field-run `w:rPr`, so re-presenting it on the begin run
  // keeps that value stable across a save→parse round-trip. Fall back to the
  // first result run's formatting when the field has no captured formatting.
  // The collapsed PAGE field (no result run) still recovers its `w:rPr`
  // (size/color) from field.formatting (eigenpal/docx-editor#909).
  // A fallback result (`fieldResultIsFallback`) is never a formatting source:
  // it is invented for display, and letting it dress the structural runs
  // would leak a `w:rPr` the source never authored right alongside it.
  const structuralFormatting =
    field.formatting ??
    (field.fieldResultIsFallback
      ? undefined
      : field.fieldResult[0]?.formatting);
  const rPrXml = structuralFormatting
    ? serializeTextFormatting(structuralFormatting)
    : "";

  // Begin field character. `dirty` is emitted only when the model asks for it:
  // it makes consumers recompute the field on open (and may discard result
  // run formatting), which is what a generated TOC wants and nothing else.
  const beginAttrs: string[] = [
    'w:fldCharType="begin"',
    ...fieldStateAttributes(field),
  ];
  const formFieldDataXml = replayableFormFieldDataXml(field.formFieldDataXml);
  const begin = formFieldDataXml
    ? `<w:fldChar ${beginAttrs.join(" ")}>${formFieldDataXml}</w:fldChar>`
    : `<w:fldChar ${beginAttrs.join(" ")}/>`;
  parts.push(`<w:r>${rPrXml}${begin}</w:r>`);

  // Field code (instrText)
  if (field.fieldCode.length > 0) {
    parts.push(...field.fieldCode.map((run) => serializeRun(run)));
  } else if (field.instruction.length > 0) {
    // Fallback: create instrText from instruction
    const needsPreserve =
      field.instruction.startsWith(" ") ||
      field.instruction.endsWith(" ") ||
      field.instruction.includes("  ");
    const spaceAttr = needsPreserve ? ' xml:space="preserve"' : "";
    parts.push(
      `<w:r>${rPrXml}<w:instrText${spaceAttr}>${escapeXmlText(field.instruction)}</w:instrText></w:r>`,
    );
  }

  // Separate field character
  parts.push(`<w:r>${rPrXml}<w:fldChar w:fldCharType="separate"/></w:r>`);

  // A synthesized result can be omitted only when the begin character keeps
  // the form data from which the parser will rebuild it on the next open.
  if (!field.fieldResultIsFallback || !formFieldDataXml) {
    parts.push(...field.fieldResult.map((run) => serializeRun(run)));
  }

  // End field character
  const numberingChange = replayableNumberingChangeXml(
    field.numberingChangeXml,
  );
  parts.push(
    numberingChange === null
      ? `<w:r>${rPrXml}<w:fldChar w:fldCharType="end"/></w:r>`
      : `<w:r>${rPrXml}<w:fldChar w:fldCharType="end">${numberingChange}</w:fldChar></w:r>`,
  );

  return parts.join("");
}

const UnrepresentableTrackedCaptureErrorBase: TaggedErrorClass<"UnrepresentableTrackedCaptureError"> =
  TaggedError("UnrepresentableTrackedCaptureError");

class UnrepresentableTrackedCaptureError extends UnrepresentableTrackedCaptureErrorBase<{
  message: string;
}> {}

/** Whether a capture is plain runs whose text a respelling can reach. */
const isPlainRunCapture = (xml: string): boolean =>
  /^<w:r[\s>]/u.test(xml) &&
  !/<w:(?:drawing|pict|object)\b|<mc:AlternateContent\b/u.test(xml);

/**
 * Preserved markup inside a revision, spelled the way the revision spells its
 * typed runs. Markup captured inside a `w:del` already spells its text as
 * deleted text; markup captured elsewhere and put under one afterwards does
 * not, and markup captured from a move source that spelled its text as
 * deleted text holds the reverse. Plain runs are respelled here, as a typed
 * run is. A folded list-number capture that cannot be respelled into a
 * deletion is refused, rather than written as live text inside it.
 */
function serializeTrackedPreservedInline(
  item: PreservedInline,
  spelling: RunTextSpelling,
): string {
  switch (spelling) {
    case "text":
      return isPlainRunCapture(item.xml)
        ? rewriteRunTextAsText(item.xml)
        : item.xml;
    case "deletedText":
      break;
    default: {
      const unwritten: never = spelling;
      return unwritten;
    }
  }
  if (!/<w:(?:t|instrText)[\s>]/u.test(item.xml)) {
    return item.xml;
  }
  if (isPlainRunCapture(item.xml)) {
    return rewriteRunTextAsDeleted(item.xml);
  }
  if (item.foldedListNumber) {
    throw new UnrepresentableTrackedCaptureError({
      message:
        "A folded list-number field holds markup that cannot be written as deleted content.",
    });
  }
  return item.xml;
}

const UnrepresentableTrackedFieldChildErrorBase: TaggedErrorClass<"UnrepresentableTrackedFieldChildError"> =
  TaggedError("UnrepresentableTrackedFieldChildError");

class UnrepresentableTrackedFieldChildError extends UnrepresentableTrackedFieldChildErrorBase<{
  message: string;
}> {}

const TRACKED_FIELD_CAPTURE_NAMES: ReadonlySet<string> = new Set(
  TRACKED_RUN_WORDPROCESSING_CHILDREN,
);
const CAPTURED_SIMPLE_FIELD_CHILDREN: ReadonlySet<string> = new Set([
  "r",
  "fldData",
]);
const replayableFieldDataXml = createCapturedXmlSanitizer({
  allowedLocalNames: new Set(["fldData"]),
  allowedNamespaceUris: WORDPROCESSINGML_NAMESPACE_URIS,
  inheritedNamespaceScope: OOXML_NAMESPACE_SCOPE,
});

/** Lower a tracked field into run-level structure before revision/link segmentation. */
const trackedSimpleFieldContent = (
  field: SimpleField,
): TrackedRunChange["content"] => {
  const formatting = field.content.find(
    (item) => item.type === "run",
  )?.formatting;
  const structuralRun = (content: Run["content"]): Run => ({
    type: "run",
    content,
    ...(formatting && { formatting }),
  });
  let fieldDataXml: string | null = null;
  const result: SimpleField["content"] = [];
  for (const item of field.content) {
    if (item.type !== "preservedInline") {
      result.push(item);
      continue;
    }
    const captured = parseXml(item.xml, OOXML_NAMESPACE_SCOPE);
    const root = captured.elements?.at(0);
    if (
      captured.elements?.length !== 1 ||
      !root ||
      !WORDPROCESSINGML_NAMESPACE_URIS.has(root.namespaceUri ?? "")
    ) {
      throw new UnrepresentableTrackedFieldChildError({
        message:
          "A tracked field capture has no representable revision-level home.",
      });
    }
    const name = getLocalName(root.name);
    if (name === "fldData") {
      const data = replayableFieldDataXml(item.xml);
      if (!data || fieldDataXml !== null) {
        throw new UnrepresentableTrackedFieldChildError({
          message: "A tracked field requires at most one valid fldData child.",
        });
      }
      fieldDataXml = data;
      continue;
    }
    if (!TRACKED_FIELD_CAPTURE_NAMES.has(name)) {
      throw new UnrepresentableTrackedFieldChildError({
        message: `A tracked field capture cannot lower ${name} into a revision wrapper.`,
      });
    }
    result.push(item);
  }
  // fldData belongs to CT_FldChar, not CT_RunTrackChange. Keep its captured bytes
  // on the begin character; the parser retains this structure instead of assembling it.
  const begin = fieldDataXml
    ? structuralRun([
        {
          type: "preservedXml",
          text: "",
          xml: `<w:fldChar w:fldCharType="begin"${fieldStateAttributes(field)
            .map((attr) => ` ${attr}`)
            .join("")}>${fieldDataXml}</w:fldChar>`,
        },
      ])
    : structuralRun([
        {
          type: "fieldChar",
          charType: "begin",
          ...(field.fldLock !== undefined && { fldLock: field.fldLock }),
          ...(field.dirty !== undefined && { dirty: field.dirty }),
        },
      ]);
  return [
    begin,
    ...(field.instruction.length
      ? [structuralRun([{ type: "instrText", text: field.instruction }])]
      : []),
    structuralRun([{ type: "fieldChar", charType: "separate" }]),
    ...result,
    structuralRun([{ type: "fieldChar", charType: "end" }]),
  ];
};

/** A captured simple field that a transparent container could not model. */
const trackedCapturedSimpleField = (
  item: PreservedInline,
): SimpleField | null => {
  const captured = parseXml(item.xml, OOXML_NAMESPACE_SCOPE);
  const root = captured.elements?.at(0);
  if (
    captured.elements?.length !== 1 ||
    !root ||
    !WORDPROCESSINGML_NAMESPACE_URIS.has(root.namespaceUri ?? "") ||
    getLocalName(root.name) !== "fldSimple"
  ) {
    return null;
  }
  const children = getChildElements(root);
  const unsupported = children.find(
    (child) =>
      !WORDPROCESSINGML_NAMESPACE_URIS.has(child.namespaceUri ?? "") ||
      !CAPTURED_SIMPLE_FIELD_CHILDREN.has(getLocalName(child.name)),
  );
  if (unsupported) {
    throw new UnrepresentableTrackedFieldChildError({
      message: `A captured tracked field cannot lower ${getLocalName(unsupported.name)} into a revision wrapper.`,
    });
  }
  const field = parseCapturedSimpleField(root, null, null);
  const fieldData = children.find(
    (child) => getLocalName(child.name) === "fldData",
  );
  if (fieldData) {
    field.content.unshift({
      type: "preservedInline",
      xml: captureVerbatimXml(fieldData),
      text: "",
    });
  }
  return field;
};

/**
 * Serialize an inline SDT (w:sdt).
 *
 * Replays the captured `<w:sdtPr>` / `<w:sdtEndPr>` verbatim so unmodeled
 * OOXML features (`w:id`, `w:dataBinding`, `w15:*`, custom XML mappings)
 * survive the round-trip, mirroring the block-SDT serializer. Without this
 * the properties block was re-synthesized from the modeled projection alone,
 * silently dropping every unmodeled feature (and `w:sdtEndPr`) on save.
 */
function serializeInlineSdt(
  sdt: InlineSdt,
  spelling: RunTextSpelling = "text",
): string {
  const props = sdt.properties;

  const contentXml = sdt.content
    .map((item): string => {
      switch (item.type) {
        case "run":
          return serializeInlineRun(item, spelling);
        case "hyperlink":
          return serializeHyperlink(item, spelling);
        case "simpleField":
          return serializeSimpleField(item);
        case "complexField":
          return serializeComplexField(item);
        case "inlineSdt":
          return serializeInlineSdt(item, spelling);
        case "inlineWrapper":
          return serializeParagraphContent(item, spelling);
        // Inside the control, where the source put it: a marker written beside
        // the control is a bookmark whose extent has changed.
        case "bookmarkStart":
          return serializeBookmarkMarker(item);
        case "bookmarkEnd":
          return serializeBookmarkMarker(item);
        case "commentRangeStart":
        case "commentRangeEnd":
          return serializeParagraphContent(item, spelling);
        case "commentReference":
          return commentReferenceRun(item.id);
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          return serializeMoveRangeMarker(item);
        case "insertion":
        case "deletion":
        case "moveFrom":
        case "moveTo":
          return serializeTrackedChange(item);
        case "mathEquation":
          // Round-trip the raw OMML XML directly
          return item.ommlXml || "";
        case "preservedInline":
          return item.xml;
        default: {
          // Exhaustiveness check: if a new type is added to
          // InlineSdt['content'] (see docx-core/src/model/content.ts)
          // without a matching case here, TypeScript errors out instead
          // of silently dropping content on save. Keep this in sync with
          // the filter in createInlineSdtFromNode (fromProseDoc.ts).
          const _exhaustive: never = item;
          return _exhaustive;
        }
      }
    })
    .join("");

  // The shared rule, with the inline level's own rebuild: `w:sdtPr` replayed
  // while the capture holds and synthesized otherwise, then `w:sdtEndPr`.
  return serializeSdtWrapper(props, contentXml);
}

/** Respell a run's text and field code as deleted text and field code. */
function rewriteRunTextAsDeleted(xml: string): string {
  return xml
    .replace(/<w:t\b/gu, "<w:delText")
    .replace(/<\/w:t>/gu, "</w:delText>")
    .replace(/<w:instrText\b/gu, "<w:delInstrText")
    .replace(/<\/w:instrText>/gu, "</w:delInstrText>");
}

/** Respell a run's deleted text and field code as plain text and field code. */
function rewriteRunTextAsText(xml: string): string {
  return xml
    .replace(/<w:delText\b/gu, "<w:t")
    .replace(/<\/w:delText>/gu, "</w:t>")
    .replace(/<w:delInstrText\b/gu, "<w:instrText")
    .replace(/<\/w:delInstrText>/gu, "</w:instrText>");
}

/**
 * How a run inside a revision spells its text: `w:t` and `w:instrText`, or
 * `w:delText` and `w:delInstrText`.
 *
 * The answer holds however deeply a transparent wrapper (`w:bdo`, `w:dir`,
 * `w:sdt`) nests the run inside the revision, so it travels with the recursion
 * rather than being decided again at each level.
 */
type RunTextSpelling = "text" | "deletedText";

/** The element each tracked run change is written as. */
const TRACKED_CHANGE_ELEMENT = {
  insertion: "ins",
  deletion: "del",
  moveFrom: "moveFrom",
  moveTo: "moveTo",
} as const satisfies Record<TrackedRunChange["type"], string>;

type TrackedChangeElement =
  (typeof TRACKED_CHANGE_ELEMENT)[TrackedRunChange["type"]];

/**
 * The text spelling of the runs each revision holds.
 *
 * ISO/IEC 29500-1 §17.3.3.7 reserves `w:delText` for runs in a deleted region
 * (`w:del`, §17.13.5.14), and `w:delInstrText` likewise. A move source
 * (`w:moveFrom`, §17.13.5.22) is not a deletion: its content moved elsewhere,
 * and the spec's own example spells its run text `w:t`.
 */
const TRACKED_CHANGE_TEXT_SPELLING = {
  ins: "text",
  del: "deletedText",
  moveFrom: "text",
  moveTo: "text",
} as const satisfies Record<TrackedChangeElement, RunTextSpelling>;

function serializeDeletedRun(run: Run): string {
  const xml = serializeRun(run);
  const hasDrawingContent = run.content.some(
    (c) => c.type === "drawing" || c.type === "shape",
  );
  if (!hasDrawingContent) {
    return rewriteRunTextAsDeleted(xml);
  }

  const hasTextualContent = run.content.some(
    (c) => c.type !== "drawing" && c.type !== "shape",
  );
  if (!hasTextualContent) {
    return xml;
  }

  return run.content
    .map((content) => {
      const contentXml = serializeRun({ ...run, content: [content] });
      if (content.type === "drawing" || content.type === "shape") {
        return contentXml;
      }
      return rewriteRunTextAsDeleted(contentXml);
    })
    .join("");
}

// A deleted drawing/shape run keeps its content verbatim: a picture has no
// `<w:t>`, and a shape's nested textbox text (`<w:txbxContent><w:t>`) must NOT
// be rewritten to `<w:delText>` — that markup belongs only to a run's own
// deleted text, not to a nested textbox document. eigenpal #641.
function serializeInlineRun(run: Run, spelling: RunTextSpelling): string {
  return spelling === "deletedText"
    ? serializeDeletedRun(run)
    : serializeRun(run);
}

/** Serialize a tracked change wrapper (ins/del/moveFrom/moveTo). */
function serializeTrackedChange(change: TrackedRunChange): string {
  return emitTrackedInlineSegments(trackedChangeSegments(change));
}

type TrackedInlineSegment =
  | { type: "plain"; xml: string }
  | { type: "hyperlink"; hyperlink: Hyperlink; xml: string };

const emitTrackedInlineSegments = (
  segments: readonly TrackedInlineSegment[],
): string =>
  segments
    .map((segment) => {
      switch (segment.type) {
        case "plain":
          return segment.xml;
        case "hyperlink":
          return `<w:hyperlink${hyperlinkAttributes(segment.hyperlink)}>${segment.xml}</w:hyperlink>`;
        default: {
          const unwritten: never = segment;
          return unwritten;
        }
      }
    })
    .join("");

/** Wrap contiguous plain content once, and carry wrappers inside each lifted link. */
const wrapTrackedInlineSegments = (
  segments: readonly TrackedInlineSegment[],
  wrap: (xml: string) => string,
): TrackedInlineSegment[] => {
  if (segments.length === 0) return [{ type: "plain", xml: wrap("") }];
  const result: TrackedInlineSegment[] = [];
  const pending: string[] = [];
  const flush = () => {
    if (pending.length === 0) return;
    result.push({ type: "plain", xml: wrap(pending.join("")) });
    pending.length = 0;
  };
  for (const segment of segments) {
    switch (segment.type) {
      case "plain":
        pending.push(segment.xml);
        break;
      case "hyperlink":
        flush();
        result.push({
          type: "hyperlink",
          hyperlink: segment.hyperlink,
          xml: wrap(segment.xml),
        });
        break;
      default: {
        const unwritten: never = segment;
        return unwritten;
      }
    }
  }
  flush();
  return result;
};

const trackedChangeSegments = (
  change: TrackedRunChange,
): TrackedInlineSegment[] => {
  const tag = TRACKED_CHANGE_ELEMENT[change.type];
  const spelling = TRACKED_CHANGE_TEXT_SPELLING[tag];
  const segments = walkTrackedInlineContent(change.content, spelling);
  const info = serializeTrackedChangeAttributes(change.info);
  // This is the only revision-wrapping boundary. A change holding a link is
  // written as one element per stretch, the revision inside the link; its
  // joins describe the whole change, so they travel as pieces the reader
  // puts back together rather than on any one piece. A single lifted piece
  // also records ownership, so enclosing links can be restored below it.
  const joins = change.resolutionJoins;
  const pieces = wrappedPieceCount(segments);
  if (pieces > 1 || segments.some((part) => part.type === "hyperlink")) {
    let piece = 0;
    return wrapTrackedInlineSegments(segments, (xml) => {
      const split = serializeSplitResolutionPiece(
        piece === 0 && joins !== undefined
          ? { piece, pieces, joins }
          : { piece, pieces },
      );
      piece += 1;
      return `<w:${tag} ${info}${split}>${xml}</w:${tag}>`;
    });
  }
  const attrs = info + serializeResolutionJoins(joins);
  return wrapTrackedInlineSegments(
    segments,
    (xml) => `<w:${tag} ${attrs}>${xml}</w:${tag}>`,
  );
};

/** How many elements {@link wrapTrackedInlineSegments} writes for these segments. */
const wrappedPieceCount = (
  segments: readonly TrackedInlineSegment[],
): number => {
  if (segments.length === 0) return 1;
  let count = 0;
  let plain = false;
  for (const segment of segments) {
    if (segment.type === "plain") {
      if (!plain) count += 1;
      plain = true;
    } else {
      count += 1;
      plain = false;
    }
  }
  return count;
};

const UnrepresentableNestedHyperlinkErrorBase: TaggedErrorClass<"UnrepresentableNestedHyperlinkError"> =
  TaggedError("UnrepresentableNestedHyperlinkError");

class UnrepresentableNestedHyperlinkError extends UnrepresentableNestedHyperlinkErrorBase<{
  message: string;
}> {}

/** One exhaustive recursive owner for all containers inside a tracked revision. */
const walkTrackedInlineContent = (
  content: readonly ParagraphContent[],
  spelling: RunTextSpelling,
): TrackedInlineSegment[] => {
  const segments: TrackedInlineSegment[] = [];
  for (const item of content) {
    switch (item.type) {
      case "hyperlink": {
        const children = walkTrackedInlineContent(item.children, spelling);
        if (children.some((child) => child.type === "hyperlink")) {
          throw new UnrepresentableNestedHyperlinkError({
            message: "A tracked hyperlink cannot contain another hyperlink.",
          });
        }
        segments.push({
          type: "hyperlink",
          hyperlink: item,
          xml: emitTrackedInlineSegments(children),
        });
        break;
      }
      case "simpleField":
        segments.push(
          ...walkTrackedInlineContent(
            trackedSimpleFieldContent(item),
            spelling,
          ),
        );
        break;
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
        segments.push(...trackedChangeSegments(item));
        break;
      case "inlineWrapper": {
        const inner = walkTrackedInlineContent(item.content, spelling);
        // Every lifted wrapper records its ownership, including a single
        // linked stretch: lifting still reversed their ancestry. A reader
        // restores the link below the wrapper before joining its pieces.
        const pieces = wrappedPieceCount(inner);
        let piece = 0;
        segments.push(
          ...wrapTrackedInlineSegments(inner, (xml) => {
            const markup = serializeInlineWrapperMarkup(item, xml);
            if (pieces === 1 && inner.every((part) => part.type === "plain"))
              return markup;
            const split = serializeSplitResolutionPiece({ piece, pieces });
            piece += 1;
            return markup.replace(/^<([^\s>/]+)/u, `<$1${split}`);
          }),
        );
        break;
      }
      case "inlineSdt": {
        // CT_RunTrackChange admits CT_SdtRun; its EG_PContent owns hyperlinks.
        // Emit its segments locally so a link never escapes the SDT boundary.
        segments.push({
          type: "plain",
          xml: serializeSdtWrapper(
            item.properties,
            emitTrackedInlineSegments(
              walkTrackedInlineContent(item.content, spelling),
            ),
          ),
        });
        break;
      }
      case "complexField": {
        // ComplexField owns run-only code/results; a rich field stays in the
        // paragraph model and reaches the recursive cases above instead.
        const xml = serializeComplexField(item);
        segments.push({
          type: "plain",
          xml: spelling === "deletedText" ? rewriteRunTextAsDeleted(xml) : xml,
        });
        break;
      }
      case "preservedInline": {
        const field = trackedCapturedSimpleField(item);
        if (field) {
          segments.push(
            ...walkTrackedInlineContent(
              trackedSimpleFieldContent(field),
              spelling,
            ),
          );
          break;
        }
        // Opaque captures cannot enter the typed lifting walk. Refuse hyperlinks
        // in this inline scope; a nested paragraph owns a separate revision scope.
        const pending = getChildElements(
          parseXml(item.xml, OOXML_NAMESPACE_SCOPE),
        );
        while (pending.length > 0) {
          const captured = pending.pop();
          if (!captured) continue;
          const wordprocessing = WORDPROCESSINGML_NAMESPACE_URIS.has(
            captured.namespaceUri ?? "",
          );
          const name = getLocalName(captured.name);
          if (wordprocessing && (name === "p" || name === "sdt")) continue;
          if (wordprocessing && name === "hyperlink") {
            throw new UnrepresentableTrackedCaptureError({
              message:
                "A tracked capture containing a hyperlink requires typed content for lifting.",
            });
          }
          pending.push(...getChildElements(captured));
        }
        segments.push({
          type: "plain",
          xml: serializeTrackedPreservedInline(item, spelling),
        });
        break;
      }
      case "run":
      case "mathEquation":
      case "bookmarkStart":
      case "bookmarkEnd":
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
      case "commentRangeStart":
      case "commentRangeEnd":
      case "commentReference":
        segments.push({
          type: "plain",
          xml: serializeParagraphContent(item, spelling),
        });
        break;
      default: {
        const unwritten: never = item;
        return unwritten;
      }
    }
  }
  return segments;
};

/** The properties element each tagged wrapper declares ahead of its content. */
const TAGGED_WRAPPER_PROPERTIES = {
  smartTag: "smartTagPr",
  customXml: "customXmlPr",
} as const;
const taggedWrapperPropertiesSanitizer = (propertiesName: string) =>
  createCapturedXmlSanitizer({
    allowedLocalNames: new Set([propertiesName]),
    allowedNamespaceUris: WORDPROCESSINGML_NAMESPACE,
    inheritedNamespaceScope: OOXML_NAMESPACE_SCOPE,
  });
const TAGGED_WRAPPER_PROPERTIES_SANITIZERS = {
  smartTag: taggedWrapperPropertiesSanitizer(
    TAGGED_WRAPPER_PROPERTIES.smartTag,
  ),
  customXml: taggedWrapperPropertiesSanitizer(
    TAGGED_WRAPPER_PROPERTIES.customXml,
  ),
} as const satisfies Record<
  keyof typeof TAGGED_WRAPPER_PROPERTIES,
  (xml: string | undefined) => string | null
>;

/**
 * Emit a `w:smartTag` or a run-level `w:customXml` around content already written.
 *
 * `w:element` is required by both content models, so it is always spelled;
 * `w:uri` is written only when the source stated one, because inventing an
 * empty namespace would change what the tag names. The properties element
 * comes first, as both content models declare it.
 *
 * The captured properties are replayed only when they are structurally the one
 * element they claim to be. The layer rides a ProseMirror mark, so a paste from
 * outside the editor can put any string there, and a string that closed the
 * wrapper early would splice sibling markup into the part.
 */
function serializeTaggedWrapper(
  kind: keyof typeof TAGGED_WRAPPER_PROPERTIES,
  wrapper: { element: string; uri?: string; propertiesXml?: string },
  inner: string,
): string {
  const uri =
    wrapper.uri === undefined
      ? ""
      : ` w:uri="${escapeXmlAttribute(wrapper.uri)}"`;
  const properties =
    TAGGED_WRAPPER_PROPERTIES_SANITIZERS[kind](wrapper.propertiesXml) ?? "";
  return (
    `<w:${kind}${uri} w:element="${escapeXmlAttribute(wrapper.element)}">` +
    `${properties}${inner}</w:${kind}>`
  );
}

/**
 * The run a comment reference is written in. The save path's
 * `withSourceCommentReferenceRuns` reads this spelling back, so it lives here
 * with the eager serializer rather than in that lazily loaded module.
 */
export function commentReferenceRun(id: number): string {
  return `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;
}

function serializeInlineWrapperMarkup(
  content: InlineWrapper,
  inner: string,
): string {
  switch (content.kind) {
    case "bidi": {
      // `w:dir` is the embedding and `w:bdo` the override; the schema
      // gives them the same content model, which is paragraph content, so
      // the children went back through this function above.
      const tag = content.control === "override" ? "bdo" : "dir";
      const value =
        content.direction === undefined
          ? ""
          : ` w:val="${escapeXmlAttribute(content.direction)}"`;
      return `<w:${tag}${value}>${inner}</w:${tag}>`;
    }
    // `CT_SmartTagRun` and `CT_CustomXmlRun` declare the properties child
    // ahead of the content, so it is written first; the content model is
    // the same paragraph content the branches above went back through.
    case "smartTag":
      return serializeTaggedWrapper("smartTag", content, inner);
    case "customXml":
      return serializeTaggedWrapper("customXml", content, inner);
    default: {
      const unwritten: never = content;
      return unwritten;
    }
  }
}

/**
 * Serialize a single paragraph content item.
 *
 * A `commentRangeEnd` writes an end and nothing else. Where the comment's
 * reference run goes is authored data the model carries as its own item, and
 * `completeCommentReferences` fills it in for a model that arrived without
 * one; a guess made here from one paragraph cannot see the rest of the story.
 */
function serializeParagraphContent(
  content: ParagraphContent,
  spelling: RunTextSpelling = "text",
): string {
  switch (content.type) {
    case "run":
      return serializeInlineRun(content, spelling);
    case "hyperlink":
      return serializeHyperlink(content, spelling);
    case "bookmarkStart":
    case "bookmarkEnd":
      return serializeBookmarkMarker(content);
    case "simpleField":
      return serializeSimpleField(content);
    case "complexField":
      return serializeComplexField(content);
    case "inlineSdt":
      return serializeInlineSdt(content, spelling);
    case "commentRangeStart":
    case "commentRangeEnd":
      return serializeCommentRangeMarker(content);
    case "commentReference":
      return commentReferenceRun(content.id);
    case "insertion":
    case "deletion":
    case "moveFrom":
    case "moveTo":
      return serializeTrackedChange(content);
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
      return serializeMoveRangeMarker(content);
    case "inlineWrapper": {
      const inner = content.content
        .map((child) => serializeParagraphContent(child, spelling))
        .join("");
      return serializeInlineWrapperMarkup(content, inner);
    }
    case "mathEquation":
      // Round-trip the raw OMML XML directly
      return content.ommlXml || "";
    // Opaque markup, replayed where the source put it.
    case "preservedInline":
      return content.xml;
    default:
      return "";
  }
}

// ============================================================================
// MAIN SERIALIZATION
// ============================================================================

/**
 * Serialize a paragraph to OOXML XML (w:p)
 *
 * @param paragraph - The paragraph to serialize
 * @returns XML string for the paragraph
 */
export function serializeParagraph(paragraph: Paragraph): string {
  const parts: string[] = [];

  // Paragraph ID attributes
  const attrs: string[] = [];
  if (paragraph.paraId) {
    attrs.push(`w14:paraId="${escapeXmlAttribute(paragraph.paraId)}"`);
  }
  if (paragraph.textId) {
    attrs.push(`w14:textId="${escapeXmlAttribute(paragraph.textId)}"`);
  }
  if (paragraph.reviewCarrier) {
    attrs.push(`folio:reviewCarrier="${paragraph.reviewCarrier}"`);
  }
  const emptyMarkProperties = serializeEmptyMarkProperties(paragraph);
  if (emptyMarkProperties !== undefined) attrs.push(emptyMarkProperties);
  const written = serializePreservedAttributes(
    attrs,
    paragraph.preservedAttributes,
  );
  const attrsStr = written.length > 0 ? ` ${written.join(" ")}` : "";

  // Add paragraph properties if present
  parts.push(
    serializeParagraphFormattingWithOptions(paragraph.formatting, {
      propertyChanges: paragraph.propertyChanges,
      paragraphMarkChange: paragraph.pPrMark,
      markPropertyChange: paragraph.markPropertyChange,
      propertySource: getParagraphPropertySource(paragraph),
      sourceParagraph: paragraph,
      sectionProperties: paragraph.sectionProperties,
    }),
  );

  // Add paragraph content
  let pendingRenderedPageBreak = paragraph.renderedPageBreakBefore === true;
  for (const content of writeGroupTextBoxesBack(
    paragraph,
    serializeShapeTextBody,
  )) {
    let contentXml = serializeParagraphContent(content);
    if (contentXml) {
      if (pendingRenderedPageBreak) {
        const next = injectRenderedPageBreakIntoFirstRun(contentXml);
        if (next) {
          contentXml = next;
          pendingRenderedPageBreak = false;
        }
      }
      parts.push(contentXml);
    }
  }

  return `<w:p${attrsStr}>${parts.join("")}</w:p>`;
}

function injectRenderedPageBreakIntoFirstRun(xml: string): string | null {
  const runOpeningTag = /<w:r(?=[\s>/])[^>]*>/u;
  const openingTag = runOpeningTag.exec(xml);
  if (!openingTag) {
    return null;
  }
  const runEnd = xml.indexOf("</w:r>", openingTag.index + openingTag[0].length);
  if (
    runEnd !== -1 &&
    xml
      .slice(openingTag.index + openingTag[0].length, runEnd)
      .includes("<w:lastRenderedPageBreak/>")
  ) {
    return xml;
  }
  const contentStart = openingTag.index + openingTag[0].length;
  let insertionOffset = contentStart;
  if (xml.startsWith("<w:rPr", contentStart)) {
    const propertyTag = /<\/?w:rPr(?=[\s>/])[^>]*>/gu;
    propertyTag.lastIndex = contentStart;
    let depth = 0;
    for (const match of xml.matchAll(propertyTag)) {
      if (match.index !== contentStart && depth === 0) {
        break;
      }
      if (match[0].startsWith("</")) {
        depth--;
      } else if (!match[0].endsWith("/>")) {
        depth++;
      }
      if (depth === 0) {
        insertionOffset = match.index + match[0].length;
        break;
      }
    }
  }
  return `${xml.slice(0, insertionOffset)}<w:lastRenderedPageBreak/>${xml.slice(insertionOffset)}`;
}

/**
 * Serialize multiple paragraphs to OOXML XML
 *
 * @param paragraphs - The paragraphs to serialize
 * @returns XML string for all paragraphs
 */
export function serializeParagraphs(paragraphs: Paragraph[]): string {
  return paragraphs.map(serializeParagraph).join("");
}

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

/**
 * Check if a paragraph has any content
 */
export function hasParagraphContent(paragraph: Paragraph): boolean {
  return paragraph.content.length > 0;
}

/**
 * Check if a paragraph has formatting
 */
export function hasParagraphFormatting(paragraph: Paragraph): boolean {
  return (
    paragraph.formatting !== undefined &&
    Object.keys(paragraph.formatting).length > 0
  );
}

/**
 * Create an empty paragraph
 */
export function createEmptyParagraph(
  formatting?: ParagraphFormatting,
): Paragraph {
  const finalizedFormatting = finalizeParagraphFormatting(formatting);
  return {
    type: "paragraph",
    ...(finalizedFormatting !== undefined
      ? { formatting: finalizedFormatting }
      : {}),
    content: [],
  };
}

/**
 * Create a paragraph with a single text run
 */
export function createTextParagraph(
  text: string,
  paragraphFormatting?: ParagraphFormatting,
  textFormatting?: TextFormatting,
): Paragraph {
  const finalizedFormatting = finalizeParagraphFormatting(paragraphFormatting);
  return {
    type: "paragraph",
    ...(finalizedFormatting !== undefined
      ? { formatting: finalizedFormatting }
      : {}),
    content: [
      {
        type: "run",
        ...(textFormatting !== undefined ? { formatting: textFormatting } : {}),
        content: [{ type: "text", text }],
      },
    ],
  };
}
