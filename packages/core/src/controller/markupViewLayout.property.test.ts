/**
 * A review view lays out the text it shows.
 *
 * Built on the fresh-render harness: the markup view is a layout input the rig
 * carries (`ext`), a view switch is an event kind beside edits, loads, paused
 * frames, geometry, zoom and re-renders, and after every generated sequence
 * the settled layout is judged by three oracles:
 *
 * - no pass laid out a state the editor no longer held;
 * - the committed layout equals a fresh layout of the same state and view;
 * - it equals a fresh All Markup layout of the state the view reads,
 *   materialised on its own: every revision rejected (Original) or accepted
 *   (No Markup, Simple Markup) through the Reject All and Accept All commands.
 *
 * Equality is the painted geometry: every fragment's box and every line's text
 * and width. The documents are generated: justified and ragged paragraphs
 * holding tracked insertions, deletions, run-format changes (a size change, so
 * it moves line breaks), moves, inserted and deleted paragraph marks,
 * paragraph-property changes and a table with tracked rows; edits run in
 * editing or suggesting mode, so typing in Original with tracking on inserts
 * text the view does not show. A second property keeps to short documents
 * around the table whose paragraphs a view, a cleared paragraph or Accept All
 * and Reject All leave with only their anchors (a bookmark, a move range) or
 * nothing, with undo and redo between view switches.
 *
 * Three invariants of the committed blocks keep editing in a view sane: every
 * painted character addresses the editor character it shows (so caret,
 * selection and click-to-position resolve), every editor position has a
 * painted place for its caret, and Simple Markup's change bars sit on the
 * paragraphs holding revisions.
 *
 * The mutant check proves the view oracle is not vacuous: laying every view out
 * as All Markup, the way views were a CSS filter before #1143, fails it.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import { redo, undo } from "prosemirror-history";
import { EditorState } from "prosemirror-state";
import type { Command, Transaction } from "prosemirror-state";

import {
  assertProperty,
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { requireNodeType } from "../../../../test/schemaTypes";
import {
  buildRawPackage,
  SECTION,
  WORD_STYLES,
} from "../__tests__/documentShapes";
import {
  createHarnessDoc,
  createHarnessPlugins,
  EDITOR_MODES,
  parseShapeDocument,
  resolveAllChanges,
} from "../__tests__/editorHarness";
import type { EditorMode } from "../__tests__/editorHarness";
import {
  acceptAllChanges,
  rejectAllChanges,
} from "../__tests__/reference-editor/comments";
import {
  sizeProportionalCharWidth,
  withFakeTextMeasure,
} from "../layout-engine/measure/__tests__/fakeTextMeasure";
import type { FlowBlock, Run } from "../layout-engine/types";
import { DISPLAY_MODES } from "../managers/EditorModeManager";
import type { DisplayMode } from "../managers/EditorModeManager";
import {
  REVIEW_DISPLAY_MODES,
  reviewDisplayModeToDisplayMode,
} from "../managers/reviewDisplayMode";
import { createCommentRecordsPlugin } from "../prosemirror/commentRecords";
import {
  projectMarkupView,
  visibleCaretPosition,
} from "../prosemirror/markupViewProjection";
import { schema } from "../prosemirror/schema";
import type { Document } from "../types/document";
import {
  createFreshRenderRig,
  defineFreshRenderEventKind,
  docFromParagraphs,
  LOAD_LAYOUT,
  loadDocumentEventKind,
  pageGeometryEventKind,
  rerenderEventKind,
  tickEventKind,
  visibilityEventKind,
  zoomEventKind,
} from "./__tests__/freshRenderHarness";
import type {
  FreshRenderEvent,
  FreshRenderRig,
  LoadLayout,
} from "./__tests__/freshRenderHarness";
import type { LayoutPipelineDeps } from "./layoutPipeline";

setDefaultTimeout(propertyTestTimeout(120_000));

type PositionRange = { from: number; to: number };

// ============================================================================
// DOCUMENTS
// ============================================================================

const WORDS = [
  "the",
  "Supplier",
  "shall",
  "deliver",
  "goods",
  "within",
  "ten",
  "business",
  "days",
  "of",
  "confirmation",
  "Dodavatel",
  "zboží",
  "kupujícího",
  "notice",
  "in",
  "writing",
] as const;

const phrase = fc
  .array(fc.constantFrom(...WORDS), { minLength: 1, maxLength: 14 })
  .map((words) => `${words.join(" ")} `);

const SEGMENT_KINDS = [
  "plain",
  "insertion",
  "deletion",
  "format-change",
] as const;
type Segment = { kind: (typeof SEGMENT_KINDS)[number]; text: string };

const PARAGRAPH_MARKS = ["plain", "inserted", "deleted"] as const;
/**
 * A bookmark around the paragraph's content, or collapsed at its start: what
 * a paragraph whose every run a view removes still holds.
 */
const BOOKMARK_KINDS = ["range", "point"] as const;
type ParagraphSpec = {
  segments: Segment[];
  mark: (typeof PARAGRAPH_MARKS)[number];
  justified: boolean;
  alignmentChange: boolean;
  bookmark?: (typeof BOOKMARK_KINDS)[number];
};

type ReviewProperties = { numberingChange: boolean; commented: boolean };

type MoveSpec = { from: number; to: number; text: string };

const ROW_KINDS = ["plain", "inserted", "deleted"] as const;
/** A two-column table placed before paragraph `before`; a tracked row's cells carry its revision. */
type TableSpec = {
  before: number;
  rows: { kind: (typeof ROW_KINDS)[number]; cells: [Segment[], Segment[]] }[];
};
type DocumentSpec = {
  paragraphs: ParagraphSpec[];
  move: MoveSpec | null;
  table: TableSpec | null;
};

const segmentArb = fc.record({
  kind: fc.constantFrom(...SEGMENT_KINDS),
  text: phrase,
});

const paragraphMarkArb = fc.oneof(
  { weight: 3, arbitrary: fc.constant("plain" as const) },
  { weight: 1, arbitrary: fc.constant("inserted" as const) },
  { weight: 1, arbitrary: fc.constant("deleted" as const) },
);

const paragraphArb: fc.Arbitrary<ParagraphSpec> = fc.record({
  segments: fc.array(segmentArb, { minLength: 1, maxLength: 6 }),
  mark: paragraphMarkArb,
  justified: fc.boolean(),
  alignmentChange: fc.boolean(),
});

/**
 * Paragraphs a view can empty to their anchors: few runs, mostly tracked, or
 * none at all, and often a bookmark that stays when every run goes.
 */
const anchoredParagraphArb: fc.Arbitrary<ParagraphSpec> = fc
  .record({
    segments: fc.array(
      fc.record({
        kind: fc.oneof(
          { weight: 2, arbitrary: fc.constant("deletion" as const) },
          { weight: 2, arbitrary: fc.constant("insertion" as const) },
          {
            weight: 1,
            arbitrary: fc.constantFrom(
              "plain" as const,
              "format-change" as const,
            ),
          },
        ),
        text: phrase,
      }),
      { minLength: 0, maxLength: 2 },
    ),
    mark: fc.constantFrom(...PARAGRAPH_MARKS),
    justified: fc.boolean(),
    alignmentChange: fc.boolean(),
    bookmark: fc.option(fc.constantFrom(...BOOKMARK_KINDS), {
      nil: null,
      freq: 4,
    }),
  })
  .map(({ bookmark, ...paragraph }) =>
    bookmark === null ? paragraph : Object.assign(paragraph, { bookmark }),
  );

const cellArb = fc.array(segmentArb, { minLength: 1, maxLength: 3 });

const tableArb = (paragraphs: number): fc.Arbitrary<TableSpec> =>
  fc.record({
    before: fc.nat({ max: paragraphs - 1 }),
    rows: fc.array(
      fc.record({
        kind: fc.constantFrom(...ROW_KINDS),
        cells: fc.tuple(cellArb, cellArb),
      }),
      { minLength: 1, maxLength: 4 },
    ),
  });

const moveArb = (paragraphs: number): fc.Arbitrary<MoveSpec> =>
  fc.record({
    from: fc.nat({ max: paragraphs - 1 }),
    to: fc.nat({ max: paragraphs - 1 }),
    text: phrase,
  });

const documentArb: fc.Arbitrary<DocumentSpec> = fc
  .array(paragraphArb, { minLength: 1, maxLength: 6 })
  .chain((paragraphs) =>
    fc.record({
      paragraphs: fc.constant(paragraphs),
      move: fc.option(moveArb(paragraphs.length), { nil: null }),
      table: fc.option(tableArb(paragraphs.length), { nil: null }),
    }),
  );

/** Two or three such paragraphs around a table, which can open the story. */
const anchoredDocumentArb: fc.Arbitrary<DocumentSpec> = fc
  .array(anchoredParagraphArb, { minLength: 2, maxLength: 3 })
  .chain((paragraphs) =>
    fc.record({
      paragraphs: fc.constant(paragraphs),
      move: fc.option(moveArb(paragraphs.length), { nil: null }),
      table: tableArb(paragraphs.length),
    }),
  );

const FIXED_DATE = "2026-01-01T00:00:00Z";
const escapeText = (text: string): string =>
  text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");

const buildBody = (
  { paragraphs, move, table }: DocumentSpec,
  review?: ReviewProperties,
): string => {
  let nextId = 1;
  const revision = (): string =>
    `w:id="${nextId++}" w:author="Reviewer" w:date="${FIXED_DATE}"`;
  const run = (text: string, rPr = ""): string =>
    `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${escapeText(text)}</w:t></w:r>`;
  const segmentXml = ({ kind, text }: Segment): string => {
    switch (kind) {
      case "plain":
        return run(text);
      case "insertion":
        return `<w:ins ${revision()}>${run(text)}</w:ins>`;
      case "deletion":
        return `<w:del ${revision()}><w:r><w:delText xml:space="preserve">${escapeText(text)}</w:delText></w:r></w:del>`;
      case "format-change":
        return run(
          text,
          `<w:sz w:val="32"/><w:rPrChange ${revision()}><w:rPr/></w:rPrChange>`,
        );
      default: {
        const exhaustive: never = kind;
        return exhaustive;
      }
    }
  };
  const moveXml = (side: "From" | "To", text: string): string => {
    const range = nextId++;
    const body =
      side === "From"
        ? `<w:r><w:delText xml:space="preserve">${escapeText(text)}</w:delText></w:r>`
        : run(text);
    return (
      `<w:move${side}RangeStart w:id="${range}" w:name="move1" w:author="Reviewer" w:date="${FIXED_DATE}"/>` +
      `<w:move${side} ${revision()}>${body}</w:move${side}>` +
      `<w:move${side}RangeEnd w:id="${range}"/>`
    );
  };
  const last = paragraphs.length - 1;
  const xml: string[] = paragraphs.map((paragraph, index) => {
    // The body's final paragraph mark stays untracked, as word processors keep it.
    const mark = index === last ? "plain" : paragraph.mark;
    const markXml =
      mark === "plain"
        ? ""
        : `<w:rPr><w:${mark === "inserted" ? "ins" : "del"} ${revision()}/></w:rPr>`;
    const alignment = `<w:jc w:val="${paragraph.justified ? "both" : "left"}"/>`;
    const numbering = review?.numberingChange
      ? `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>`
      : "";
    const numberingBefore = review?.numberingChange
      ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>'
      : "";
    const propertyChange =
      paragraph.alignmentChange || review?.numberingChange
        ? `<w:pPrChange ${revision()}><w:pPr>${paragraph.alignmentChange ? `<w:jc w:val="${paragraph.justified ? "left" : "both"}"/>` : alignment}${numberingBefore}</w:pPr></w:pPrChange>`
        : "";
    let content = paragraph.segments.map(segmentXml).join("");
    const bookmarkId = 1000 + index;
    const bookmarkStart = `<w:bookmarkStart w:id="${bookmarkId}" w:name="mark${index}"/>`;
    const bookmarkEnd = `<w:bookmarkEnd w:id="${bookmarkId}"/>`;
    if (paragraph.bookmark === "range")
      content = `${bookmarkStart}${content}${bookmarkEnd}`;
    else if (paragraph.bookmark === "point")
      content = `${bookmarkStart}${bookmarkEnd}${content}`;
    if (review?.commented)
      content = `<w:commentRangeStart w:id="${index}"/>${content}<w:commentRangeEnd w:id="${index}"/><w:r><w:commentReference w:id="${index}"/></w:r>`;
    if (move && move.from === index) content += moveXml("From", move.text);
    if (move && move.to === index) content += moveXml("To", move.text);
    return `<w:p><w:pPr>${alignment}${numbering}${markXml}${propertyChange}</w:pPr>${content}</w:p>`;
  });
  if (table) {
    const rowXml = ({ kind, cells }: TableSpec["rows"][number]): string => {
      const rowRevision =
        kind === "plain"
          ? ""
          : `<w:trPr><w:${kind === "inserted" ? "ins" : "del"} ${revision()}/></w:trPr>`;
      const cellXml = (segments: Segment[]): string => {
        // A tracked row's text carries the row's revision, as word processors write it.
        const content = segments
          .map((segment) =>
            segmentXml(
              kind === "plain"
                ? segment
                : {
                    kind: kind === "inserted" ? "insertion" : "deletion",
                    text: segment.text,
                  },
            ),
          )
          .join("");
        return `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr><w:p>${content}</w:p></w:tc>`;
      };
      return `<w:tr>${rowRevision}${cells.map(cellXml).join("")}</w:tr>`;
    };
    const tableXml =
      '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>' +
      `${table.rows.map(rowXml).join("")}</w:tbl>`;
    xml.splice(table.before, 0, tableXml);
  }
  return xml.join("") + SECTION();
};

const buildDocument = async (
  spec: DocumentSpec,
  review?: ReviewProperties,
): Promise<Document> =>
  parseShapeDocument(
    await buildRawPackage({
      body: buildBody(spec, review),
      styles: WORD_STYLES,
      parts:
        review === undefined
          ? []
          : [
              {
                path: "word/numbering.xml",
                contentType:
                  "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
                relationshipType: "numbering",
                body: `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num></w:numbering>`,
              },
              {
                path: "word/comments.xml",
                contentType:
                  "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
                relationshipType: "comments",
                body: `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${spec.paragraphs.map((_paragraph, index) => (review?.commented ? `<w:comment w:id="${index}" w:author="Reviewer" w:date="${FIXED_DATE}"><w:p><w:r><w:t>Review</w:t></w:r></w:p></w:comment>` : "")).join("")}</w:comments>`,
              },
            ],
    }),
  );

// ============================================================================
// EVENTS
// ============================================================================

/** The rig's extension state: the review view the markup menu shows. */
type MarkupViewExt = { view: DisplayMode };

/**
 * Choosing a view in the markup menu. The adapter re-renders at once, or on a
 * later render, so a pass an edit already scheduled can run under the new view
 * before the layout-input effect does.
 */
const markupViewEventKind = defineFreshRenderEventKind<
  { view: DisplayMode; layout: LoadLayout },
  MarkupViewExt
>({
  kind: "markupView",
  arbitrary: fc.record({
    view: fc.constantFrom(...DISPLAY_MODES),
    layout: fc.constantFrom(LOAD_LAYOUT.immediate, LOAD_LAYOUT.nextRender),
  }),
  apply: (rig, { view, layout }) => rig.updateExt(() => ({ view }), layout),
});

/** Every position inside a textblock's content, in document order. */
const textPositions = (state: EditorState): number[] => {
  const positions: number[] = [];
  state.doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    for (let offset = 0; offset <= node.content.size; offset++)
      positions.push(pos + 1 + offset);
    return false;
  });
  return positions;
};

type TextblockEdit =
  | { type: "insert"; at: number; text: string }
  | { type: "delete"; at: number; length: number };

/**
 * Type or delete at a textblock position anywhere in the story, table cells
 * included. The state's suggestion plugin tracks what is typed in suggesting
 * mode, as it does for a keystroke.
 */
const textblockEditEventKind = defineFreshRenderEventKind<
  TextblockEdit,
  MarkupViewExt
>({
  kind: "textblockEdit",
  arbitrary: fc.oneof(
    fc.record({
      type: fc.constant("insert" as const),
      at: fc.double({ min: 0, max: 1, noNaN: true }),
      text: fc.constantFrom("new ", "clause ", "x"),
    }),
    fc.record({
      type: fc.constant("delete" as const),
      at: fc.double({ min: 0, max: 1, noNaN: true }),
      length: fc.integer({ min: 1, max: 6 }),
    }),
  ),
  apply: (rig, event) =>
    rig.edit((state) => {
      const positions = textPositions(state);
      const index = Math.min(
        positions.length - 1,
        Math.floor(event.at * positions.length),
      );
      const at = positions.at(index);
      if (at === undefined) return null;
      if (event.type === "insert") return state.tr.insertText(event.text, at);
      const $at = state.doc.resolve(at);
      const to = Math.min($at.end(), at + event.length);
      return to > at ? state.tr.delete(at, to) : null;
    }),
});

/**
 * Select a textblock's whole content and delete it, leaving its paragraph
 * without a run (tracked in suggesting mode, so only some views empty it).
 */
const clearTextblockEventKind = defineFreshRenderEventKind<
  number,
  MarkupViewExt
>({
  kind: "clearTextblock",
  arbitrary: fc.double({ min: 0, max: 1, noNaN: true }),
  apply: (rig, at) =>
    rig.edit((state) => {
      const blocks: { from: number; to: number }[] = [];
      state.doc.descendants((node, pos) => {
        if (!node.isTextblock) return true;
        if (node.content.size > 0)
          blocks.push({ from: pos + 1, to: pos + 1 + node.content.size });
        return false;
      });
      const block = blocks.at(Math.floor(at * blocks.length));
      return block === undefined ? null : state.tr.delete(block.from, block.to);
    }),
});

/** A command's transaction, or null when it does not apply. */
const commandTransaction = (
  command: Command,
  state: EditorState,
): Transaction | null => {
  let tr: Transaction | null = null;
  command(state, (dispatched) => {
    tr = dispatched;
  });
  return tr;
};

/** Accept All, Reject All, Undo or Redo from the review toolbar. */
const commandEventKind = defineFreshRenderEventKind<
  "accept-all" | "reject-all" | "undo" | "redo",
  MarkupViewExt
>({
  kind: "command",
  arbitrary: fc.constantFrom(
    "accept-all" as const,
    "reject-all" as const,
    "undo" as const,
    "redo" as const,
  ),
  apply: (rig, command) =>
    rig.edit((state) =>
      commandTransaction(
        {
          "accept-all": acceptAllChanges(),
          "reject-all": rejectAllChanges(),
          undo,
          redo,
        }[command],
        state,
      ),
    ),
});

const EVENT_KINDS: fc.Arbitrary<FreshRenderEvent<MarkupViewExt>>[] = [
  markupViewEventKind,
  textblockEditEventKind,
  loadDocumentEventKind<MarkupViewExt>(),
  tickEventKind<MarkupViewExt>(),
  visibilityEventKind<MarkupViewExt>(),
  pageGeometryEventKind<MarkupViewExt>(),
  zoomEventKind<MarkupViewExt>(),
  rerenderEventKind<MarkupViewExt>(),
];

type MarkupViewScenario = {
  document: DocumentSpec;
  mode: EditorMode;
  initialView: DisplayMode;
  leadingFrame: boolean;
  events: FreshRenderEvent<MarkupViewExt>[];
  review?: { properties: ReviewProperties; oracleView: DisplayMode };
};

const scenarioArb: fc.Arbitrary<MarkupViewScenario> = fc.record({
  document: documentArb,
  mode: fc.constantFrom(...EDITOR_MODES),
  initialView: fc.constantFrom(...DISPLAY_MODES),
  leadingFrame: fc.boolean(),
  events: fc.array(fc.oneof(...EVENT_KINDS), { minLength: 1, maxLength: 12 }),
});

/**
 * Paragraphs emptied to their anchors beside a table, by a view, by clearing
 * them, or by Accept All or Reject All, with undo and redo between views.
 */
const anchoredScenarioArb: fc.Arbitrary<MarkupViewScenario> = fc.record({
  document: anchoredDocumentArb,
  mode: fc.constantFrom(...EDITOR_MODES),
  initialView: fc.constantFrom(...DISPLAY_MODES),
  leadingFrame: fc.boolean(),
  events: fc.array(
    fc.oneof(
      markupViewEventKind,
      clearTextblockEventKind,
      commandEventKind,
      textblockEditEventKind,
      loadDocumentEventKind<MarkupViewExt>(),
      rerenderEventKind<MarkupViewExt>(),
    ),
    { minLength: 1, maxLength: 8 },
  ),
});

// ============================================================================
// ORACLES
// ============================================================================

/** The state a view reads, materialised on its own: every revision resolved as the view shows it. */
const materialise = (state: EditorState, view: DisplayMode): EditorState => {
  switch (view) {
    case "all-markup":
      return state;
    case "simple-markup":
    case "no-markup":
      return resolveAllChanges(state, "accept");
    case "original":
      return resolveAllChanges(state, "reject");
    default: {
      const exhaustive: never = view;
      return exhaustive;
    }
  }
};

const runText = (run: Run): string =>
  run.kind === "text" ? run.text : `[${run.kind}]`;

type Addressing = { text: string; reads: string; pmSpan: number };

/** Text runs whose editor positions do not read the text they paint. */
const misaddressedRuns = (
  blocks: readonly FlowBlock[],
  state: EditorState,
): Addressing[] => {
  const out: Addressing[] = [];
  const visit = (block: FlowBlock): void => {
    if (block.kind === "table") {
      for (const row of block.rows)
        for (const cell of row.cells) cell.blocks.forEach(visit);
      return;
    }
    if (block.kind !== "paragraph") return;
    for (const run of block.runs) {
      if (
        run.kind !== "text" ||
        run.pmStart === undefined ||
        run.pmEnd === undefined
      )
        continue;
      const reads = state.doc.textBetween(run.pmStart, run.pmEnd);
      const pmSpan = run.pmEnd - run.pmStart;
      if (run.text.length !== pmSpan || reads !== run.text) {
        out.push({ text: run.text, reads, pmSpan });
      }
    }
  };
  blocks.forEach(visit);
  return out;
};

/**
 * Editor positions whose caret has nowhere to paint: the view's caret position
 * for them (`visibleCaretPosition`) lies inside no painted paragraph, so no
 * span, gap or empty-paragraph lookup can place it.
 */
const unpaintableCarets = (
  blocks: readonly FlowBlock[],
  state: EditorState,
  view: DisplayMode,
): number[] => {
  const ranges: PositionRange[] = [];
  const collect = (block: FlowBlock): void => {
    if (block.kind === "table") {
      for (const row of block.rows)
        for (const cell of row.cells) cell.blocks.forEach(collect);
      return;
    }
    if (
      block.kind === "paragraph" &&
      block.pmStart !== undefined &&
      block.pmEnd !== undefined
    ) {
      ranges.push({ from: block.pmStart, to: block.pmEnd });
    }
  };
  blocks.forEach(collect);
  const projection = projectMarkupView(state, view);
  return textPositions(state).filter((position) => {
    const caret = visibleCaretPosition(projection, position);
    return !ranges.some(({ from, to }) => caret > from && caret < to);
  });
};

const REVISION_MARKS = new Set(["insertion", "deletion"]);

/**
 * Change bars a view owes: in Simple Markup, every paragraph whose editor text
 * holds an inserted or deleted run (the runs All Markup paints as changes)
 * carries a bar; the other views, and a document with nothing to resolve,
 * carry none. Returns the text of each paragraph that breaks the rule.
 */
const misplacedChangeBars = (
  blocks: readonly FlowBlock[],
  state: EditorState,
  view: DisplayMode,
): string[] => {
  const out: string[] = [];
  for (const block of blocks) {
    if (block.kind !== "paragraph") continue;
    const marked = block.reviewIndicator === "change-bar";
    if (view !== "simple-markup") {
      if (marked) out.push(block.runs.map((run) => runText(run)).join(""));
      continue;
    }
    const { pmStart, pmEnd } = block;
    if (pmStart === undefined || pmEnd === undefined) continue;
    let holdsRevision = false;
    state.doc.nodesBetween(pmStart, pmEnd, (node) => {
      holdsRevision ||=
        node.isText &&
        node.marks.some((mark) => REVISION_MARKS.has(mark.type.name));
      return !holdsRevision;
    });
    if (holdsRevision && !marked)
      out.push(block.runs.map((run) => runText(run)).join(""));
  }
  return out;
};

// ============================================================================
// PROPERTY
// ============================================================================

type MarkupViewVerdict = {
  staleCommits: readonly unknown[];
  committed: unknown;
  fresh: unknown;
  materialised: unknown;
  misaddressed: Addressing[];
  unpaintable: number[];
  misplacedBars: string[];
};

/**
 * The view the pipeline is told to lay out. `as-input` is the product; the
 * mutant `all-markup` lays every view out as All Markup, which is what hiding
 * runs with CSS amounted to.
 */
type ViewWiring = "as-input" | "all-markup";

const runScenario = async (
  {
    document: spec,
    mode,
    initialView,
    leadingFrame,
    events,
    review,
  }: MarkupViewScenario,
  wiring: ViewWiring,
): Promise<MarkupViewVerdict> => {
  const document: Document = await buildDocument(spec, review?.properties);
  let verdict: MarkupViewVerdict | null = null;
  withFakeTextMeasure(
    () => {
      const documentDeps = {
        document,
        styles: document.package.styles ?? null,
      } satisfies Partial<LayoutPipelineDeps<null>>;
      const rig: FreshRenderRig<MarkupViewExt> = createFreshRenderRig({
        initialDoc: createHarnessDoc(document),
        leadingFrame,
        ext: { view: initialView },
        plugins: createHarnessPlugins(document, mode, [
          createCommentRecordsPlugin(document.package.document.comments ?? []),
        ]),
        extraDeps: ({ ext }) => ({
          ...documentDeps,
          markupView: wiring === "as-input" ? ext.view : "all-markup",
        }),
        extraSignature: ({ ext }) => ext.view,
      });
      for (const event of events) event.apply(rig);
      rig.settle();
      const { view } = rig.ext;
      const blocks = rig.committedArtifacts()?.blocks ?? [];
      verdict = {
        staleCommits: rig.staleCommits,
        committed: rig.committed(),
        fresh: rig.fresh(),
        materialised: rig.fresh({
          state: materialise(rig.state, review?.oracleView ?? view),
          deps: { ...documentDeps, markupView: "all-markup" },
        }),
        misaddressed: misaddressedRuns(blocks, rig.state),
        unpaintable: unpaintableCarets(blocks, rig.state, view),
        misplacedBars: misplacedChangeBars(blocks, rig.state, view),
      };
    },
    { charWidth: sizeProportionalCharWidth },
  );
  if (!verdict) throw new Error("The scenario produced no verdict");
  return verdict;
};

const PLAIN_THE: Segment = { kind: "plain", text: "the " };

/**
 * Counterexamples the property once found, replayed first on every run.
 * Seed 860847627 (path 133:213:0:0:1:1 at ten times the runs): two deleted
 * paragraph marks in a row around a paragraph holding only deleted text, so
 * the accepted story removes both joins back to back and No Markup addressed
 * the last paragraph's text from before the second join.
 */
const PINNED_SCENARIOS: MarkupViewScenario[] = [
  {
    document: {
      paragraphs: [
        {
          segments: [{ kind: "plain", text: "the " }],
          mark: "inserted",
          justified: false,
          alignmentChange: false,
        },
      ],
      move: null,
      table: null,
    },
    mode: "suggesting",
    initialView: "all-markup",
    leadingFrame: false,
    events: [
      {
        kind: "loadDocument",
        apply: (rig) =>
          rig.loadDocument(docFromParagraphs([""]), {
            layout: LOAD_LAYOUT.immediate,
          }),
      },
      {
        kind: "markupView",
        apply: (rig) =>
          rig.updateExt(
            () => ({ view: "simple-markup" }),
            LOAD_LAYOUT.immediate,
          ),
      },
      {
        kind: "textblockEdit",
        apply: (rig) => rig.edit((state) => state.tr.insertText("new ", 1)),
      },
      {
        kind: "textblockEdit",
        apply: (rig) => rig.edit((state) => state.tr.delete(1, 2)),
      },
    ],
  },
  {
    document: {
      paragraphs: [
        {
          segments: [
            {
              kind: "format-change",
              text: "Supplier business shall goods notice kupujícího writing ",
            },
            { kind: "plain", text: "goods deliver Supplier in in Dodavatel " },
          ],
          mark: "plain",
          justified: false,
          alignmentChange: false,
        },
        {
          segments: [
            {
              kind: "insertion",
              text: "ten business ten ten notice confirmation ",
            },
            {
              kind: "insertion",
              text: "zboží goods business business days the of goods ",
            },
          ],
          mark: "plain",
          justified: false,
          alignmentChange: true,
        },
        {
          segments: [
            {
              kind: "plain",
              text: "confirmation notice shall days deliver ten of ",
            },
            {
              kind: "plain",
              text: "confirmation writing writing Supplier confirmation deliver in of goods Supplier ",
            },
          ],
          mark: "deleted",
          justified: false,
          alignmentChange: false,
        },
        {
          segments: [
            {
              kind: "deletion",
              text: "business the ten deliver Dodavatel zboží ten Dodavatel business shall ",
            },
          ],
          mark: "deleted",
          justified: false,
          alignmentChange: true,
        },
        {
          segments: [
            {
              kind: "insertion",
              text: "days ten shall notice business goods ",
            },
          ],
          mark: "inserted",
          justified: true,
          alignmentChange: false,
        },
      ],
      move: null,
      table: null,
    },
    mode: "editing",
    initialView: "no-markup",
    leadingFrame: false,
    events: [{ kind: "rerender", apply: (rig) => rig.rerender() }],
  },
  // Seed -442636085 (path 6:1:1:1:1:1:1:3:3:3:3:5:5:5:5:5:5:5:5:5:5:0:1:0:2):
  // two adjacent deleted paragraph marks with a deleted-only paragraph between them.
  {
    document: {
      paragraphs: [
        {
          segments: [{ kind: "plain", text: "the " }],
          mark: "plain",
          justified: false,
          alignmentChange: false,
        },
        {
          segments: [{ kind: "plain", text: "the " }],
          mark: "deleted",
          justified: false,
          alignmentChange: false,
        },
        {
          segments: [{ kind: "deletion", text: "the " }],
          mark: "deleted",
          justified: false,
          alignmentChange: false,
        },
        {
          segments: [{ kind: "plain", text: "the " }],
          mark: "deleted",
          justified: false,
          alignmentChange: false,
        },
      ],
      move: null,
      table: null,
    },
    mode: "editing",
    initialView: "all-markup",
    leadingFrame: false,
    events: [
      {
        kind: "markupView",
        apply: (rig) =>
          rig.updateExt(() => ({ view: "no-markup" }), LOAD_LAYOUT.immediate),
      },
      { kind: "visible", apply: (rig) => rig.pauseFrames() },
    ],
  },
  // Seed 1320691432 (path 3:87:1:4:2:…): a deleted paragraph holding only a
  // move source, before a table whose first row is deleted. No Markup moved
  // the move range's anchor past the table and dropped the paragraph, which
  // Accept All keeps.
  {
    document: {
      paragraphs: [
        {
          segments: [{ kind: "deletion", text: "ten within " }],
          mark: "deleted",
          justified: false,
          alignmentChange: false,
        },
        {
          segments: [{ kind: "plain", text: "zboží the " }],
          mark: "plain",
          justified: false,
          alignmentChange: false,
        },
      ],
      move: { from: 0, to: 1, text: "the " },
      table: {
        before: 1,
        rows: [
          { kind: "deleted", cells: [[PLAIN_THE], [PLAIN_THE]] },
          { kind: "plain", cells: [[PLAIN_THE], [PLAIN_THE]] },
        ],
      },
    },
    mode: "editing",
    initialView: "all-markup",
    leadingFrame: false,
    events: [
      {
        kind: "markupView",
        apply: (rig) =>
          rig.updateExt(() => ({ view: "no-markup" }), LOAD_LAYOUT.immediate),
      },
      { kind: "rerender", apply: (rig) => rig.rerender() },
    ],
  },
];

/** The same class with a bookmark and a tracked insertion, in Original and No Markup. */
const ANCHORED_SCENARIOS: MarkupViewScenario[] = (
  ["no-markup", "original"] as const
).map((view): MarkupViewScenario => {
  const accepting = view === "no-markup";
  return {
    document: {
      paragraphs: [
        {
          segments: [
            { kind: accepting ? "deletion" : "insertion", text: "gone " },
          ],
          mark: accepting ? "deleted" : "inserted",
          justified: false,
          alignmentChange: false,
          bookmark: "range",
        },
        {
          segments: [{ kind: "plain", text: "tail " }],
          mark: "plain",
          justified: false,
          alignmentChange: false,
        },
      ],
      move: null,
      table: {
        before: 1,
        rows: [
          {
            kind: accepting ? "deleted" : "inserted",
            cells: [[PLAIN_THE], [PLAIN_THE]],
          },
          { kind: "plain", cells: [[PLAIN_THE], [PLAIN_THE]] },
        ],
      },
    },
    mode: "editing",
    initialView: view,
    leadingFrame: false,
    events: [{ kind: "rerender", apply: (rig) => rig.rerender() }],
  };
});

const expectSettled = (verdict: MarkupViewVerdict): void => {
  expect(verdict.staleCommits).toEqual([]);
  expect(verdict.committed).toEqual(verdict.fresh);
  expect(verdict.committed).toEqual(verdict.materialised);
  expect(verdict.misaddressed).toEqual([]);
  expect(verdict.unpaintable).toEqual([]);
  expect(verdict.misplacedBars).toEqual([]);
};

describe("markup views lay out the text they show", () => {
  test("addressing oracle rejects a text run whose editor span is too short", () => {
    const doc = requireNodeType(schema, "doc").create(null, [
      requireNodeType(schema, "paragraph").create(null, schema.text("abc")),
    ]);
    const state = EditorState.create({ doc });
    const blocks = [
      {
        kind: "paragraph",
        id: "generated",
        runs: [{ kind: "text", text: "abc", pmStart: 1, pmEnd: 3 }],
      },
    ] satisfies FlowBlock[];

    expect(misaddressedRuns(blocks, state)).toEqual([
      { text: "abc", reads: "ab", pmSpan: 2 },
    ]);
  });

  test("every view settles on the layout of the text it reads, through any event sequence", async () => {
    await assertProperty(
      fc.asyncProperty(scenarioArb, async (scenario) => {
        expectSettled(await runScenario(scenario, "as-input"));
      }),
      {
        numRuns: 40,
        examples: PINNED_SCENARIOS.map((scenario) => [scenario]),
        id: "every view settles on the layout of the text it reads, through any event sequence",
      },
    );
  });

  test("a paragraph emptied to its anchors beside a table lays out as the text it reads, in every view", async () => {
    await assertProperty(
      fc.asyncProperty(anchoredScenarioArb, async (scenario) => {
        expectSettled(await runScenario(scenario, "as-input"));
      }),
      {
        numRuns: 40,
        examples: ANCHORED_SCENARIOS.map((scenario) => [scenario]),
        id: "a paragraph emptied to its anchors beside a table lays out as the text it reads, in every view",
      },
    );
  });

  test("host views match accept-all and reject-all with tracked numbering and comments", async () => {
    await assertProperty(
      fc.asyncProperty(
        scenarioArb,
        fc.record({ numberingChange: fc.boolean(), commented: fc.boolean() }),
        async (scenario, properties) => {
          for (const hostView of REVIEW_DISPLAY_MODES) {
            const view = reviewDisplayModeToDisplayMode(hostView);
            const oracleViews = {
              "all-markup": "all-markup",
              final: "no-markup",
              original: "original",
            } as const satisfies Record<
              (typeof REVIEW_DISPLAY_MODES)[number],
              DisplayMode
            >;
            const verdict = await runScenario(
              {
                ...scenario,
                review: { properties, oracleView: oracleViews[hostView] },
                events: [
                  ...scenario.events,
                  {
                    kind: "markupView",
                    apply: (rig) =>
                      rig.updateExt(() => ({ view }), LOAD_LAYOUT.immediate),
                  },
                ],
              },
              "as-input",
            );
            expectSettled(verdict);
          }
        },
      ),
      {
        numRuns: 20,
        id: "host views match accept-all and reject-all with tracked numbering and comments",
      },
    );
  });

  test("a table receives every surviving paragraph across a wholly removed paragraph", async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.constantFrom("accept", "reject"),
        phrase,
        fc.array(phrase, { minLength: 1, maxLength: 3 }),
        phrase,
        async (decision, first, removed, last) => {
          const mark = decision === "accept" ? "deleted" : "inserted";
          const hidden = decision === "accept" ? "deletion" : "insertion";
          const segments = [
            { kind: "plain", text: first },
            ...removed.map(
              (text) => ({ kind: hidden, text }) satisfies Segment,
            ),
            { kind: "plain", text: last },
          ] as const satisfies readonly Segment[];
          const paragraphs = segments.map(
            (segment) =>
              ({
                segments: [segment],
                mark,
                justified: false,
                alignmentChange: false,
              }) satisfies ParagraphSpec,
          );
          expectSettled(
            await runScenario(
              {
                document: {
                  table: {
                    before: paragraphs.length,
                    rows: [
                      { kind: "plain", cells: [[PLAIN_THE], [PLAIN_THE]] },
                    ],
                  },
                  paragraphs: [
                    ...paragraphs,
                    {
                      segments: [PLAIN_THE],
                      mark: "plain",
                      justified: false,
                      alignmentChange: false,
                    },
                  ],
                  move: null,
                },
                mode: "editing",
                initialView: decision === "accept" ? "no-markup" : "original",
                leadingFrame: false,
                events: [],
              },
              "as-input",
            ),
          );
        },
      ),
      {
        numRuns: 20,
        id: "a table receives every surviving paragraph across a wholly removed paragraph",
      },
    );
  });

  test("oracle self-check: a view that is not a layout input fails the view oracle", async () => {
    const result = await fc.check(
      fc.asyncProperty(scenarioArb, async (scenario) => {
        const verdict = await runScenario(scenario, "all-markup");
        return (
          JSON.stringify(verdict.committed) ===
          JSON.stringify(verdict.materialised)
        );
      }),
      propertyConfig({ numRuns: 100 }),
    );
    expect(result.failed).toBe(true);
  });
});
