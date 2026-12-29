/**
 * Shared OOXML block-content parser.
 *
 * The document body, headers, footers, and SDT content all expose the same
 * block-level model: paragraphs, tables, and nested structured document tags.
 * Keeping the parser shared prevents body-only fixes, especially for drawings
 * like text boxes that can appear in headers and footers too.
 */

import type {
  BlockContent,
  BlockCustomXml,
  BlockSdt,
  MediaFile,
  PreservedBlock,
  RelationshipMap,
  Theme,
} from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import { blockCustomXmlShell } from "./blockCustomXmlShell";
import { parseBookmarkEnd, parseBookmarkStart } from "./bookmarkParser";
import {
  CAPTURE,
  type ChildHandlers,
  type ChildReader,
  dispatchChildrenWithContext,
  type OwnedElsewhere,
  ownedElsewhere,
  withPreservedChildren,
} from "./containerChildren";
import { withCustomXmlMarkupRevisions } from "./customXmlMarkupRevisions";
import type { StyleLanguage } from "./languageCounters";
import {
  computeListMarker,
  type ComputeListMarkerOptions,
} from "./listMarkerComputation";
import {
  BLOCK_COMMENT_RANGE_MARKER_HANDLERS,
  BLOCK_MOVE_RANGE_MARKER_HANDLERS,
} from "./markupRangeMarker";
import type { NumberingMap } from "./numberingParser";
import { parseParagraph } from "./paragraphParser";
import { enrichParagraphTextBoxes } from "./paragraphTextBoxEnrichment";
import type { ParseContext } from "./parseContext";
import { type PreviewLedger, standalonePreviewLedger } from "./previewBudget";
import { dropUnusableReviewProvenance } from "./reviewProvenanceDiagnostics";
import { captureSdtSiblingMarkers, parseSdtProperties } from "./sdtProperties";
import type { StyleMap } from "./styleParser";
import { parseTable } from "./tableParser";
import {
  findWordprocessingChild,
  getAttribute,
  getChildElements,
  getLocalName,
  mergeXmlnsDeclarations,
  selectAlternateContentBranch,
  type XmlElement,
} from "./xmlParser";

type ParseBlockContentOptions = {
  inHeaderFooter?: boolean;
  // Source root `xmlns:*` declarations, threaded to the run parser so a captured
  // VML `w:pict` replay stays self-contained under non-canonical prefixes.
  rootXmlns?: Record<string, string>;
  // The normalisation channel, threaded to the text-box enrichment pass so an
  // outline dash outside `ST_PresetLineDashVal` is reported rather than kept in
  // silence. Absent for the tiers that have no collector yet.
  context?: ParseContext | undefined;
  // The ledger of the package these blocks belong to. Blocks read on their own
  // charge their previews to no package.
  previews?: PreviewLedger;
};

/** The options every block below the entry point reads, with its ledger settled. */
type BlockContentScope = ParseBlockContentOptions & { previews: PreviewLedger };

type ParseBlockContentState = {
  styleLanguage: StyleLanguage;
  listCounters: Map<number, number[]>;
  abstractCounters: Map<number, number[]>;
  startedLevels: Set<number>;
  fieldSeparators: boolean[];
  futureFieldEnds: (paragraph: XmlElement) => number;
  options: BlockContentScope;
};

const withContainerXmlns = (
  state: ParseBlockContentState,
  element: XmlElement,
): ParseBlockContentState => ({
  ...state,
  options: {
    ...state.options,
    rootXmlns: mergeXmlnsDeclarations(state.options.rootXmlns ?? {}, element),
  },
});

/**
 * The two block children this walk skips, and who reads them instead.
 *
 * Both are read off the container element rather than met here: the body's own
 * `w:sectPr` by the document parser, a cell's `w:tcPr` by the table parser.
 * They are in this map because it is total over the union every block
 * container shares, not because this walk reads them.
 *
 * Declared at module scope so the claim is registered when the module loads,
 * rather than the first time a document is parsed.
 */
const BLOCK_CHILD_OWNERS = {
  sectPr: ownedElsewhere({
    container: "block-content",
    child: "sectPr",
    reader: "documentParser#parseDocumentBody",
  }),
  tcPr: ownedElsewhere({
    container: "block-content",
    child: "tcPr",
    reader: "tableParser#parseTableCell",
  }),
};

/**
 * Count the paragraphs a table holds as the story's own, in document order:
 * row by row, cell by cell, through nested tables, content controls and custom
 * XML wrappers. Numbering continues through the cells rather than restarting
 * in each, and the list normalization after an edit counts them the same way,
 * so a numbered paragraph in a cell reads one marker wherever it is read.
 */
const countContainedListMarkers = (
  blocks: readonly BlockContent[],
  counters: ComputeListMarkerOptions,
): void => {
  for (const block of blocks) {
    if (block.type === "paragraph") computeListMarker(block, counters);
    else if (block.type === "table")
      for (const row of block.rows)
        for (const cell of row.cells)
          countContainedListMarkers(cell.content, counters);
    else if (block.type === "blockSdt" || block.type === "blockCustomXml")
      countContainedListMarkers(block.content, counters);
  }
};

// A malformed opener must not hide every later paragraph. Only index a
// story if a field actually crosses a boundary. Cells own separate stories.
function futureFieldEnds(parent: XmlElement) {
  const capacity = new Map<XmlElement, number>();
  let ends = 0;
  function scan(container: XmlElement) {
    for (const child of getChildElements(container).reverse()) {
      const kind = getLocalName(child.name);
      if (kind === "tbl") continue;
      if (kind !== "p") {
        const branch =
          kind === "AlternateContent"
            ? selectAlternateContentBranch(child)
            : child;
        if (branch) scan(branch);
        continue;
      }
      capacity.set(child, ends);
      for (const run of getChildElements(child).reverse()) {
        if (getLocalName(run.name) !== "r") continue;
        const marker = findWordprocessingChild(run, "fldChar");
        if (!marker) continue;
        const type = getAttribute(marker, "w", "fldCharType");
        if (type === "end") ends++;
        if (type === "begin" && ends > 0) ends--;
      }
    }
  }
  return (paragraph: XmlElement) => {
    if (!capacity.size) scan(parent);
    return capacity.get(paragraph) ?? 0;
  };
}

export const parseBlockContent = (
  parent: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  options?: ParseBlockContentOptions,
): BlockContent[] => {
  const content = parseBlockContentWithState(
    parent,
    styles,
    theme,
    numbering,
    rels,
    media,
    {
      styleLanguage: (styleId) => numbering?.styleLanguage?.(styleId),
      listCounters: new Map(),
      abstractCounters: new Map(),
      startedLevels: new Set(),
      fieldSeparators: [],
      futureFieldEnds: futureFieldEnds(parent),
      // Accumulate the container's own xmlns onto the inherited in-scope set so a
      // captured VML `w:pict` replay resolves prefixes scoped on this level too.
      options: {
        ...options,
        rootXmlns: mergeXmlnsDeclarations(options?.rootXmlns ?? {}, parent),
        previews: options?.previews ?? standalonePreviewLedger(),
      },
    },
  );
  dropUnusableReviewProvenance(content, options?.context);
  return content;
};

/** The parts and maps a block sequence is read against. */
type BlockContentResources = {
  styles: StyleMap | null;
  theme: DeepReadonly<Theme> | null;
  numbering: NumberingMap | null;
  rels: RelationshipMap | null;
  media: Map<string, MediaFile> | null;
};

/** One block container's children as they are read. */
type BlockContentWalk = {
  resources: BlockContentResources;
  state: ParseBlockContentState;
  modelled: BlockContent[];
};

const BLOCK_CONTENT_UNDECLARED = {
  // `mc:AlternateContent`, whose selected branch folio reads. The others
  // are undeclared in the `w:` sense only because they belong to another
  // namespace, and the sink's default is right for them.
  AlternateContent: (
    child,
    { resources: { styles, theme, numbering, rels, media }, state, modelled },
  ) => {
    const selectedBranch = selectAlternateContentBranch(child);
    if (!selectedBranch) {
      return;
    }
    modelled.push(
      ...parseBlockContentWithState(
        selectedBranch,
        styles,
        theme,
        numbering,
        rels,
        media,
        withContainerXmlns(withContainerXmlns(state, child), selectedBranch),
      ),
    );
  },
} as const satisfies Record<string, ChildReader<BlockContentWalk>>;

const parseBlockCustomXml = (
  child: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  state: ParseBlockContentState,
): BlockCustomXml => {
  return {
    type: "blockCustomXml",
    ...blockCustomXmlShell(child),
    content: parseBlockContentWithState(
      child,
      styles,
      theme,
      numbering,
      rels,
      media,
      withContainerXmlns(state, child),
    ),
  };
};

export const BLOCK_CONTENT_HANDLERS: {
  readonly altChunk: "capture";
  readonly commentRangeEnd: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly commentRangeStart: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly customXmlDelRangeEnd: "capture";
  readonly customXmlDelRangeStart: "capture";
  readonly customXmlInsRangeEnd: "capture";
  readonly customXmlInsRangeStart: "capture";
  readonly customXmlMoveFromRangeEnd: "capture";
  readonly customXmlMoveFromRangeStart: "capture";
  readonly customXmlMoveToRangeEnd: "capture";
  readonly customXmlMoveToRangeStart: "capture";
  readonly del: "capture";
  readonly ins: "capture";
  readonly moveFrom: "capture";
  readonly moveTo: "capture";
  readonly permEnd: "capture";
  readonly permStart: "capture";
  readonly proofErr: "capture";
  readonly sectPr: OwnedElsewhere<"block-content", "sectPr">;
  readonly tcPr: OwnedElsewhere<"block-content", "tcPr">;
  readonly moveFromRangeStart: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly moveFromRangeEnd: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly moveToRangeStart: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly moveToRangeEnd: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly p: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      state,
      modelled,
    }: BlockContentWalk,
  ) => void;
  readonly tbl: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      state,
      modelled,
    }: BlockContentWalk,
  ) => "capture" | undefined;
  readonly sdt: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      state,
      modelled,
    }: BlockContentWalk,
  ) => void;
  readonly customXml: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      state,
      modelled,
    }: BlockContentWalk,
  ) => void;
  // A block container declares the marker beside its blocks, so the model
  // keeps it there: it is a block in its own right, between the same two
  // siblings the source wrote it between. Re-anchoring it into a
  // neighbouring paragraph saved the element and changed the range.
  readonly bookmarkStart: (
    child: XmlElement,
    { modelled }: BlockContentWalk,
  ) => void;
  readonly bookmarkEnd: (
    child: XmlElement,
    { modelled }: BlockContentWalk,
  ) => void;
} = {
  p: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      state,
      modelled,
    }: BlockContentWalk,
  ): void => {
    const paragraph = parseParagraph(
      child,
      styles,
      theme,
      numbering,
      rels,
      media,
      {
        ...state.options,
        runConsolidation: "deferred",
        fieldSeparators: state.fieldSeparators,
      },
    );
    enrichParagraphTextBoxes(
      paragraph,
      child,
      styles,
      theme,
      numbering,
      rels,
      media,
      parseTable,
      state.options.previews,
      state.options.context,
    );
    if (state.fieldSeparators.length) {
      const excess =
        state.fieldSeparators.length - state.futureFieldEnds(child);
      if (excess > 0) state.fieldSeparators.splice(0, excess);
    }
    if (state.fieldSeparators.includes(false)) {
      paragraph.instructionContinues = true;
      modelled.push(paragraph);
      return;
    }
    computeListMarker(paragraph, {
      numbering,
      listCounters: state.listCounters,
      abstractCounters: state.abstractCounters,
      startedLevels: state.startedLevels,
      styleLanguage: state.styleLanguage,
    });
    modelled.push(paragraph);
  },
  tbl: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      state,
      modelled,
    }: BlockContentWalk,
  ): "capture" | undefined => {
    const table = parseTable(
      child,
      styles,
      theme,
      numbering,
      rels,
      media,
      state.options,
    );
    if (!table) {
      const hasUnmodeledTableContent =
        child.elements?.some((tableChild) => {
          const localName = getLocalName(tableChild.name ?? "");
          return localName !== "tblPr" && localName !== "tblGrid";
        }) ?? false;
      return hasUnmodeledTableContent ? CAPTURE : undefined;
    }
    countContainedListMarkers([table], {
      numbering,
      listCounters: state.listCounters,
      abstractCounters: state.abstractCounters,
      startedLevels: state.startedLevels,
      styleLanguage: state.styleLanguage,
    });
    modelled.push(table);
    return undefined;
  },
  sdt: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      state,
      modelled,
    }: BlockContentWalk,
  ): void => {
    modelled.push(
      parseBlockSdt(child, styles, theme, numbering, rels, media, state),
    );
  },
  customXml: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      state,
      modelled,
    }: BlockContentWalk,
  ): void => {
    modelled.push(
      parseBlockCustomXml(child, styles, theme, numbering, rels, media, state),
    );
  },
  // A block container declares the marker beside its blocks, so the model
  // keeps it there: it is a block in its own right, between the same two
  // siblings the source wrote it between. Re-anchoring it into a
  // neighbouring paragraph saved the element and changed the range.
  bookmarkStart: (child: XmlElement, { modelled }: BlockContentWalk): void => {
    modelled.push(parseBookmarkStart(child));
  },
  bookmarkEnd: (child: XmlElement, { modelled }: BlockContentWalk): void => {
    modelled.push(parseBookmarkEnd(child));
  },
  ...BLOCK_MOVE_RANGE_MARKER_HANDLERS,
  ...BLOCK_COMMENT_RANGE_MARKER_HANDLERS,
  ...BLOCK_CHILD_OWNERS,
  altChunk: CAPTURE,
  customXmlDelRangeEnd: CAPTURE,
  customXmlDelRangeStart: CAPTURE,
  customXmlInsRangeEnd: CAPTURE,
  customXmlInsRangeStart: CAPTURE,
  customXmlMoveFromRangeEnd: CAPTURE,
  customXmlMoveFromRangeStart: CAPTURE,
  customXmlMoveToRangeEnd: CAPTURE,
  customXmlMoveToRangeStart: CAPTURE,
  del: CAPTURE,
  ins: CAPTURE,
  moveFrom: CAPTURE,
  moveTo: CAPTURE,
  permEnd: CAPTURE,
  permStart: CAPTURE,
  proofErr: CAPTURE,
} as const satisfies ChildHandlers<"block-content", BlockContentWalk>;

const parseBlockContentWithState = (
  parent: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  state: ParseBlockContentState,
): BlockContent[] => {
  const modelled: BlockContent[] = [];

  const preserved = dispatchChildrenWithContext({
    element: parent,
    container: "block-content",
    capturePosition: () => modelled.length,
    undeclared: BLOCK_CONTENT_UNDECLARED,
    handlers: BLOCK_CONTENT_HANDLERS,
    context: {
      resources: { styles, theme, numbering, rels, media },
      state,
      modelled,
    },
  });

  return withCustomXmlMarkupRevisions(
    withPreservedChildren(modelled, preserved, (xml): PreservedBlock => ({
      type: "preservedBlock",
      xml,
    })),
  );
};

const parseBlockSdt = (
  child: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  state: ParseBlockContentState,
): BlockSdt => {
  const sdtContent = findWordprocessingChild(child, "sdtContent");
  const properties = parseSdtProperties(
    findWordprocessingChild(child, "sdtPr"),
    findWordprocessingChild(child, "sdtEndPr"),
  );
  // Capture non-content direct children of <w:sdt> (bookmark / comment /
  // tracked-change / custom XML range markers — MS-OE376 §2.5.2.30) so a
  // comment thread or tracked change that crosses an SDT boundary doesn't
  // lose a delimiter on round-trip. Split by position relative to sdtContent.
  const captured = captureSdtSiblingMarkers(child);
  if (captured.before.length > 0) {
    properties.rawSdtChildrenBeforeContent = captured.before;
  }
  if (captured.after.length > 0) {
    properties.rawSdtChildrenAfterContent = captured.after;
  }
  return {
    type: "blockSdt",
    properties,
    content: sdtContent
      ? parseBlockContentWithState(
          sdtContent,
          styles,
          theme,
          numbering,
          rels,
          media,
          withContainerXmlns(withContainerXmlns(state, child), sdtContent),
        )
      : [],
  };
};
