/**
 * What the round-trip self-check found, and how to say it safely.
 *
 * The check compares two block projections: what accepting the generated
 * revisions leaves against the target, and what rejecting them leaves against
 * the base. A projection carries each block's container, style, list level,
 * direct outline level, alignment, spacing, indentation and text, so WHICH field diverged names
 * which part of the pipeline lost the difference — and that is worth reporting
 * as a typed cause rather than as one opaque "did not reproduce".
 *
 * It also carries what a reader sees those properties add up to: the block's
 * kind and heading level. The stated properties are what an operation writes,
 * so a projection of them alone checks the applier against its own vocabulary;
 * the resolved classification is checked independently of how it was reached.
 *
 * Every `detail` string here is structural: counts, offsets, container kinds.
 * Never a phrase of either document, because a caller may log it, put it in a
 * report, or quote it in a review.
 */

import { panic } from "better-result";

import {
  PARAGRAPH_MARK_CHANGE_KINDS,
  type ParagraphMarkChangeKind,
} from "@stll/docx-core/model";

import type { FolioDocumentStoryHandle } from "../ai-edits/headless";
import type {
  FolioAIDiagnosticBlock,
  FolioAIParagraphBlock,
} from "../ai-edits/types";
import { paragraphIndentationEqual } from "../prosemirror/paragraphIndentation";
import { paragraphSpacingEqual } from "../prosemirror/paragraphSpacing";
import { canonicalJson } from "../utils/canonicalJson";
import { sameFolioContentOutlineLevel } from "./content";
import { sameFolioContentStatedNumbering } from "./content-types";

/** The two directions of the round trip, each an invariant of its own. */
export const COMPARE_VERIFICATION_INVARIANTS: readonly [
  "accept-reproduces-target",
  "reject-reproduces-base",
] = Object.freeze([
  "accept-reproduces-target",
  "reject-reproduces-base",
] as const);

export type CompareVerificationInvariant =
  (typeof COMPARE_VERIFICATION_INVARIANTS)[number];

/**
 * What diverged. Ordered from the structural to the textual: the first cause
 * that fits is the one reported, because a block in the wrong container is a
 * different finding from a block whose words are wrong even when both are true.
 */
export const COMPARE_VERIFICATION_CAUSES: readonly [
  "invisible-structure",
  "block-count",
  "container",
  "inline-structure",
  "table-geometry",
  "section-properties",
  "style",
  "list-level",
  "numbering-source",
  "alignment",
  "spacing",
  "indentation",
  "inline-formatting",
  "whitespace",
  "text",
] = Object.freeze([
  /**
   * Every block is present, in order, at coordinates the block model cannot
   * reach, so no operation could have put a block at the expected ones. Not a
   * lost difference.
   *
   * Blank paragraphs no longer cause this: the snapshot carries them. What is
   * left is the row a package hides, whose whole subtree the snapshot skips on
   * purpose. A table hiding a row on one side only shifts every later row's
   * index, and nothing the comparison can do reaches those positions.
   */
  "invisible-structure",
  "block-count",
  "container",
  /** Explicit inline carriers differ in count, order, position, or semantics. */
  "inline-structure",
  /**
   * Every block is where it should be and a table's own properties are not:
   * `w:tblPr`, the `w:tblGrid` widths, `w:trPr`, `w:tcPr`. No block carries
   * them, so a projection of blocks alone cannot see them go.
   */
  "table-geometry",
  "section-properties",
  "style",
  "list-level",
  "numbering-source",
  "alignment",
  "spacing",
  "indentation",
  "inline-formatting",
  "whitespace",
  "text",
] as const);

export type CompareVerificationCause =
  (typeof COMPARE_VERIFICATION_CAUSES)[number];

/** One invariant that did not hold, in one story. */
export type CompareVerificationFailure = {
  invariant: CompareVerificationInvariant;
  cause: CompareVerificationCause;
  story: FolioDocumentStoryHandle;
  /** Structural facts only: counts, offsets, container kinds. Safe to quote. */
  detail: string;
};

/**
 * Whether the redline was proven to round-trip.
 *
 * `unverified` is only ever returned when the caller asked for it with
 * `onUnverified: "emit"`; the default refuses instead, because a redline that
 * reads plausibly and is wrong is worse than no redline.
 */
export type CompareVerification =
  | { status: "verified" }
  | { status: "unverified"; failures: readonly CompareVerificationFailure[] };

type ProjectedBlockFields = Omit<
  Pick<
    FolioAIParagraphBlock,
    "kind" | "headingLevel" | "text" | "table" | "styleId"
  >,
  "kind"
>;

type ProjectedBlock = ProjectedBlockFields &
  (
    | { kind: FolioAIDiagnosticBlock["kind"] }
    | {
        kind: FolioAIParagraphBlock["kind"];
        statedNumbering: FolioAIParagraphBlock["statedNumbering"];
        listReference?: FolioAIParagraphBlock["listReference"];
        structuralBoundaries?: FolioAIParagraphBlock["structuralBoundaries"];
        directOutlineLevel?: FolioAIParagraphBlock["directOutlineLevel"];
        directAlignment?: FolioAIParagraphBlock["directAlignment"];
        directSpacing?: FolioAIParagraphBlock["directSpacing"];
        directIndentation?: FolioAIParagraphBlock["directIndentation"];
      }
  );

type ProjectedTableContainer = NonNullable<ProjectedBlock["table"]>;

const sameContainer = (
  left: ProjectedTableContainer | undefined,
  right: ProjectedTableContainer | undefined,
): boolean => {
  if (!left || !right) {
    return left === right;
  }
  return (
    left.outerTableIndex === right.outerTableIndex &&
    left.tableIndex === right.tableIndex &&
    left.rowIndex === right.rowIndex &&
    left.cellIndex === right.cellIndex &&
    left.gridColumnIndex === right.gridColumnIndex &&
    left.columnSpan === right.columnSpan &&
    left.rowSpan === right.rowSpan &&
    left.paragraphIndex === right.paragraphIndex
  );
};

const sameStructuralBoundaries = (
  left: FolioAIParagraphBlock["structuralBoundaries"],
  right: FolioAIParagraphBlock["structuralBoundaries"],
): boolean => {
  const leftLength = left?.length ?? 0;
  if (leftLength !== (right?.length ?? 0)) {
    return false;
  }
  if (leftLength === 0) {
    return true;
  }
  if (left === undefined || right === undefined) {
    return false;
  }

  for (let index = 0; index < leftLength; index++) {
    const boundary = left[index];
    const other = right[index];
    if (
      boundary === undefined ||
      other === undefined ||
      boundary.offset !== other.offset
    ) {
      return false;
    }
    if (boundary.type === "pageBreak") {
      if (other.type !== "pageBreak" || boundary.clear !== other.clear) {
        return false;
      }
    } else if (
      other.type !== "noteReference" ||
      boundary.noteType !== other.noteType ||
      boundary.length !== other.length
    ) {
      return false;
    }
  }
  return true;
};

const sameClassification = (
  left: ProjectedBlock,
  right: ProjectedBlock,
): boolean =>
  left.kind === right.kind && left.headingLevel === right.headingLevel;

const sameProjectedNumbering = (
  left: ProjectedBlock,
  right: ProjectedBlock,
): boolean => {
  switch (left.kind) {
    case "diagnostic":
      return right.kind === "diagnostic";
    case "paragraph":
    case "heading":
    case "listItem":
      return (
        right.kind !== "diagnostic" &&
        sameFolioContentStatedNumbering(
          left.statedNumbering,
          right.statedNumbering,
        )
      );
    default: {
      const unreachable: never = left;
      return panic("Unhandled projected block kind", { block: unreachable });
    }
  }
};

const sameProjectedListReference = (
  left: ProjectedBlock,
  right: ProjectedBlock,
): boolean => {
  switch (left.kind) {
    case "diagnostic":
      return right.kind === "diagnostic";
    case "paragraph":
    case "heading":
    case "listItem":
      return (
        right.kind !== "diagnostic" &&
        left.listReference?.numId === right.listReference?.numId &&
        left.listReference?.level === right.listReference?.level
      );
    default: {
      const unreachable: never = left;
      return panic("Unhandled projected block kind", { block: unreachable });
    }
  }
};

const sameProjectedStructuralBoundaries = (
  left: ProjectedBlock,
  right: ProjectedBlock,
): boolean => {
  switch (left.kind) {
    case "diagnostic":
      return right.kind === "diagnostic";
    case "paragraph":
    case "heading":
    case "listItem":
      return (
        right.kind !== "diagnostic" &&
        sameStructuralBoundaries(
          left.structuralBoundaries,
          right.structuralBoundaries,
        )
      );
    default: {
      const unreachable: never = left;
      return panic("Unhandled projected block kind", { block: unreachable });
    }
  }
};

type ProjectedParagraphBlock = Extract<
  ProjectedBlock,
  { kind: FolioAIParagraphBlock["kind"] }
>;

const sameProjectedParagraphFormatting = (
  left: ProjectedBlock,
  right: ProjectedBlock,
  compare: (
    left: ProjectedParagraphBlock,
    right: ProjectedParagraphBlock,
  ) => boolean,
): boolean => {
  switch (left.kind) {
    case "diagnostic":
      return right.kind === "diagnostic";
    case "paragraph":
    case "heading":
    case "listItem":
      return right.kind !== "diagnostic" && compare(left, right);
    default: {
      const unreachable: never = left;
      return panic("Unhandled projected block kind", { block: unreachable });
    }
  }
};

/** A paragraph's own value of one direct formatting fact, for a failure detail. */
const directValueOf = (
  block: ProjectedBlock,
  read: (block: ProjectedParagraphBlock) => unknown,
): string => {
  if (block.kind === "diagnostic") return "none";
  const value = read(block);
  return value === undefined || value === null ? "none" : canonicalJson(value);
};

/** ` (got X, expected Y)` for one direct formatting fact of two blocks. */
const directValues = (
  left: ProjectedBlock,
  right: ProjectedBlock,
  read: (block: ProjectedParagraphBlock) => unknown,
): string =>
  `: got ${directValueOf(left, read)}, expected ${directValueOf(right, read)}`;

const sameProjectedBlock = (
  left: ProjectedBlock,
  right: ProjectedBlock,
): boolean =>
  sameContainer(left.table, right.table) &&
  sameClassification(left, right) &&
  sameProjectedStructuralBoundaries(left, right) &&
  left.styleId === right.styleId &&
  sameProjectedParagraphFormatting(left, right, (a, b) =>
    sameFolioContentOutlineLevel(a.directOutlineLevel, b.directOutlineLevel),
  ) &&
  sameProjectedListReference(left, right) &&
  sameProjectedNumbering(left, right) &&
  sameProjectedParagraphFormatting(
    left,
    right,
    (a, b) => a.directAlignment === b.directAlignment,
  ) &&
  sameProjectedParagraphFormatting(left, right, (a, b) =>
    paragraphSpacingEqual(a.directSpacing, b.directSpacing),
  ) &&
  sameProjectedParagraphFormatting(left, right, (a, b) =>
    paragraphIndentationEqual(a.directIndentation, b.directIndentation),
  ) &&
  left.text === right.text;

const containerKind = (
  container: ProjectedTableContainer | undefined,
): "body" | "cell" => (container ? "cell" : "body");

const CONTAINER_COORDINATES = [
  "outerTableIndex",
  "tableIndex",
  "rowIndex",
  "cellIndex",
  "gridColumnIndex",
  "columnSpan",
  "rowSpan",
  "paragraphIndex",
] as const satisfies readonly (keyof ProjectedTableContainer)[];

const describeContainer = (
  container: ProjectedTableContainer | undefined,
): string =>
  container
    ? `table ${String(container.tableIndex)} row ${String(container.rowIndex)} cell ${String(container.cellIndex)}`
    : "the body";

/** The coordinates two cell placements differ in, each as got against expected. */
const containerDifference = (
  left: ProjectedTableContainer | undefined,
  right: ProjectedTableContainer | undefined,
): string => {
  if (!left || !right) return "";
  const differing = CONTAINER_COORDINATES.filter(
    (key) => left[key] !== right[key],
  ).map((key) => `${key} ${String(left[key])} against ${String(right[key])}`);
  return differing.length === 0 ? "" : ` (${differing.join(", ")})`;
};

/**
 * The same projection with each cell's blocks numbered by their place among
 * the cell's projected blocks.
 *
 * A cell's raw block index also counts the block-level range boundaries
 * (bookmarks, comment and move ranges) the cell holds beside its paragraphs.
 * No revision adds, removes or moves one, so where the revised document has
 * one the redline cannot follow, and the paragraphs themselves still sit
 * where they should.
 */
const withCellParagraphOrdinals = (
  entries: readonly ProjectedBlock[],
): ProjectedBlock[] => {
  const counts = new Map<string, number>();
  return entries.map((entry) => {
    const container = entry.table;
    if (!container) return entry;
    const cellKey = `${String(container.outerTableIndex)}:${String(container.tableIndex)}:${String(container.rowIndex)}:${String(container.cellIndex)}`;
    const paragraphIndex = counts.get(cellKey) ?? 0;
    counts.set(cellKey, paragraphIndex + 1);
    return paragraphIndex === container.paragraphIndex
      ? entry
      : { ...entry, table: { ...container, paragraphIndex } };
  });
};

const collapseWhitespace = (text: string): string =>
  text.replace(/\s+/gu, " ").trim();

const sameBlockProjection = (
  left: readonly ProjectedBlock[],
  right: readonly ProjectedBlock[],
): boolean =>
  left.length === right.length &&
  left.every((entry, index) => {
    const other = right[index];
    return other !== undefined && sameProjectedBlock(entry, other);
  });

const sameStringProjection = (
  left: readonly string[],
  right: readonly string[],
): boolean =>
  left.length === right.length &&
  left.every((entry, index) => entry === right[index]);

/**
 * The same projection with every table coordinate renumbered by first
 * appearance, so it counts the blocks the model holds rather than the
 * paragraphs the package contains.
 *
 * The snapshot skips a hidden row's whole subtree, so a table that hides a row
 * on one side only reports every later row one position along. No operation
 * can put a block at those coordinates, because none can create or remove the
 * hidden row that produces them. When two projections agree here and disagree
 * on the raw coordinates, the redline holds every block the other side does,
 * in order, and the difference is one the block model cannot see.
 */
const byVisibleOrdinal = (
  entries: readonly ProjectedBlock[],
): ProjectedBlock[] => {
  const ordinals = new Map<string, number>();
  const counts = new Map<string, number>();
  const ordinalWithin = (scope: string, index: string): number => {
    const key = `${scope}:${index}`;
    const existing = ordinals.get(key);
    if (existing !== undefined) {
      return existing;
    }
    const next = counts.get(scope) ?? 0;
    counts.set(scope, next + 1);
    ordinals.set(key, next);
    return next;
  };

  const paragraphCounts = new Map<string, number>();
  return entries.map((entry) => {
    const container = entry.table;
    if (!container) {
      return entry;
    }
    const outerTableOrdinal = ordinalWithin(
      "t",
      String(container.outerTableIndex),
    );
    const tableOrdinal = ordinalWithin("t", String(container.tableIndex));
    const rowScope = `r${String(tableOrdinal)}`;
    const rowOrdinal = ordinalWithin(rowScope, String(container.rowIndex));
    const cellScope = `c${String(tableOrdinal)}.${String(rowOrdinal)}`;
    const cellOrdinal = ordinalWithin(cellScope, String(container.cellIndex));
    const cellKey = `${cellScope}:${String(container.cellIndex)}`;
    const paragraphOrdinal = paragraphCounts.get(cellKey) ?? 0;
    paragraphCounts.set(cellKey, paragraphOrdinal + 1);
    return {
      ...entry,
      table: {
        ...container,
        outerTableIndex: outerTableOrdinal,
        tableIndex: tableOrdinal,
        rowIndex: rowOrdinal,
        cellIndex: cellOrdinal,
        paragraphIndex: paragraphOrdinal,
      },
    };
  });
};

/**
 * Where two projections first diverge, and what diverged there. A pair that
 * matches everywhere but in length diverges at the shorter one's end.
 */
const firstDivergence = (
  actual: readonly ProjectedBlock[],
  expected: readonly ProjectedBlock[],
): {
  index: number;
  actual: ProjectedBlock | null;
  expected: ProjectedBlock | null;
} => {
  const shared = Math.min(actual.length, expected.length);
  for (let index = 0; index < shared; index++) {
    const left = actual[index];
    const right = expected[index];
    if (
      left !== undefined &&
      right !== undefined &&
      !sameProjectedBlock(left, right)
    ) {
      return {
        index,
        actual: left,
        expected: right,
      };
    }
  }
  return {
    index: shared,
    actual: actual.at(shared) ?? null,
    expected: expected.at(shared) ?? null,
  };
};

type ClassifyOptions<T> = {
  invariant: CompareVerificationInvariant;
  story: FolioDocumentStoryHandle;
  /** What the redline actually leaves. */
  actual: readonly T[];
  /** What the invariant says it should leave. */
  expected: readonly T[];
};

/**
 * The failure two table-geometry projections describe, or `null` when they
 * agree. One line per table, so the detail names which table diverged and
 * whether the count itself did — never a property value, which could carry a
 * style name either document chose.
 */
export const classifyGeometryMismatch = ({
  invariant,
  story,
  actual,
  expected,
}: ClassifyOptions<string>): CompareVerificationFailure | null => {
  if (sameStringProjection(actual, expected)) {
    return null;
  }
  const detail =
    actual.length === expected.length
      ? `table ${String(actual.findIndex((entry, index) => entry !== expected[index]))} of ${String(actual.length)} carries different properties`
      : `${String(actual.length)} tables against ${String(expected.length)}`;
  return { invariant, cause: "table-geometry", story, detail };
};

/**
 * The failure two projections describe, or `null` when they agree.
 *
 * Total over the causes by construction: the last branch is unconditional, so
 * a divergence always produces a failure rather than being dropped.
 */
export const classifyProjectionMismatch = ({
  invariant,
  story,
  actual: actualBlocks,
  expected: expectedBlocks,
}: ClassifyOptions<ProjectedBlock>): CompareVerificationFailure | null => {
  const actual = withCellParagraphOrdinals(actualBlocks);
  const expected = withCellParagraphOrdinals(expectedBlocks);
  if (sameBlockProjection(actual, expected)) {
    return null;
  }
  const failure = (
    cause: CompareVerificationCause,
    detail: string,
  ): CompareVerificationFailure => ({
    invariant,
    cause,
    story,
    detail,
  });

  if (
    sameBlockProjection(byVisibleOrdinal(actual), byVisibleOrdinal(expected))
  ) {
    return failure(
      "invisible-structure",
      `every block matches once table coordinates count visible blocks (${String(expected.length)} blocks)`,
    );
  }

  const divergence = firstDivergence(actual, expected);
  const at = `at block ${String(divergence.index)}/${String(expected.length)}`;
  const counts = `${String(actual.length)} blocks against ${String(expected.length)}`;
  if (divergence.actual === null || divergence.expected === null) {
    const side = actual.length > expected.length ? "more" : "fewer";
    return failure(
      "block-count",
      `${side} blocks than expected (${counts}), diverging ${at}`,
    );
  }
  const { actual: left, expected: right } = divergence;
  if (!sameContainer(left.table, right.table)) {
    return failure(
      "container",
      `a block sits in ${describeContainer(left.table)} where it is expected in ${describeContainer(right.table)}${containerDifference(left.table, right.table)}, ${at} (${counts})`,
    );
  }
  if (
    left.kind === right.kind &&
    !sameProjectedStructuralBoundaries(left, right)
  ) {
    return failure(
      "inline-structure",
      `a block's zero-width inline structure does not match ${at} (${counts})`,
    );
  }
  if (left.text === right.text && left.styleId !== right.styleId) {
    return failure(
      "style",
      `the paragraph style did not move ${at} (${counts})`,
    );
  }
  if (
    left.kind === right.kind &&
    left.text === right.text &&
    !sameProjectedParagraphFormatting(left, right, (a, b) =>
      sameFolioContentOutlineLevel(a.directOutlineLevel, b.directOutlineLevel),
    )
  ) {
    return failure(
      "style",
      `the direct outline level did not move ${at}${directValues(left, right, (block) => block.directOutlineLevel)} (${counts})`,
    );
  }
  if (
    left.kind === right.kind &&
    left.text === right.text &&
    !sameProjectedListReference(left, right)
  ) {
    return failure(
      "list-level",
      `the numbering reference did not move ${at} (${counts})`,
    );
  }
  if (
    left.kind === right.kind &&
    left.text === right.text &&
    !sameProjectedNumbering(left, right)
  ) {
    return failure(
      "numbering-source",
      `the authored numbering state did not move ${at} (${counts})`,
    );
  }
  if (left.text === right.text && !sameClassification(left, right)) {
    return left.kind === "heading" || right.kind === "heading"
      ? failure(
          "style",
          `the heading classification did not move ${at} (${counts})`,
        )
      : failure(
          "list-level",
          `the list membership did not move ${at} (${counts})`,
        );
  }
  if (
    left.kind === right.kind &&
    left.text === right.text &&
    !sameProjectedParagraphFormatting(
      left,
      right,
      (a, b) => a.directAlignment === b.directAlignment,
    )
  ) {
    return failure(
      "alignment",
      `the direct paragraph alignment did not move ${at}${directValues(left, right, (block) => block.directAlignment)} (${counts})`,
    );
  }
  if (
    left.kind === right.kind &&
    left.text === right.text &&
    !sameProjectedParagraphFormatting(left, right, (a, b) =>
      paragraphSpacingEqual(a.directSpacing, b.directSpacing),
    )
  ) {
    return failure(
      "spacing",
      `the direct paragraph spacing did not move ${at}${directValues(left, right, (block) => block.directSpacing)} (${counts})`,
    );
  }
  if (
    left.kind === right.kind &&
    left.text === right.text &&
    !sameProjectedParagraphFormatting(left, right, (a, b) =>
      paragraphIndentationEqual(a.directIndentation, b.directIndentation),
    )
  ) {
    return failure(
      "indentation",
      `the direct paragraph indentation did not move ${at}${directValues(left, right, (block) => block.directIndentation)} (${counts})`,
    );
  }
  if (collapseWhitespace(left.text) === collapseWhitespace(right.text)) {
    return failure(
      "whitespace",
      `a block's text differs only in whitespace ${at} (${counts})`,
    );
  }
  if (actual.length !== expected.length) {
    return failure("block-count", `${counts}, first differing ${at}`);
  }
  return failure(
    "text",
    `a ${containerKind(left.table)} block's text does not match ${at}, ` +
      `length ${String(left.text.length)} against ${String(right.text.length)} (${counts})`,
  );
};

/**
 * A container whose last paragraph carries a revision on its mark.
 *
 * Structural facts only — a path through the package model and an index — so
 * the finding is safe to log, report or quote.
 */
export type FinalParagraphMarkRevision = {
  /** Where the container sits in the package model, e.g. `package.document.content`. */
  container: string;
  /** The paragraph's index among its container's children. */
  paragraphIndex: number;
  /** The mark kind found there, `moveFrom` / `moveTo` for a relocation's ends. */
  kind: ParagraphMarkChangeKind;
};

const isAParagraphMarkChangeKind = (
  value: unknown,
): value is ParagraphMarkChangeKind =>
  PARAGRAPH_MARK_CHANGE_KINDS.some((kind) => kind === value);

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null;

const isParagraph = (value: unknown): value is Record<string, unknown> =>
  isRecord(value) && value["type"] === "paragraph";

/**
 * The table row or cell the package adds or removes around a container: its
 * cells' marks come and go with it.
 *
 * A deleted row is written as `w:trPr/w:del` PLUS a deletion on every mark its
 * cells end with: accepting takes the whole row away, so those marks never
 * have to join anything. An inserted row or cell is written with an insertion
 * on those marks: rejecting takes it away whole, and accepting keeps it.
 */
type TableStructure = "none" | "removed" | "added";

const tableStructureOf = (
  value: Record<string, unknown>,
  enclosing: TableStructure,
): TableStructure => {
  const change = value["structuralChange"];
  const type = isRecord(change) ? change["type"] : undefined;
  if (type === "tableRowDeletion" || type === "tableCellDeletion")
    return "removed";
  if (type === "tableRowInsertion" || type === "tableCellInsertion")
    return enclosing === "removed" ? enclosing : "added";
  return enclosing;
};

/** Whether a final mark's change comes and goes with the structure holding it. */
const goesWithTableStructure = (
  structure: TableStructure,
  kind: ParagraphMarkChangeKind,
): boolean => {
  switch (structure) {
    case "none":
      return false;
    case "removed":
      return true;
    case "added":
      return kind === "ins";
    default: {
      const unreachable: never = structure;
      return unreachable;
    }
  }
};

/**
 * Every container in a package whose final paragraph mark carries a revision.
 *
 * A deleted paragraph mark says "join this paragraph with the one after it",
 * and an inserted one says that break was ADDED, so rejecting it closes the
 * paragraph back over the next one. The last paragraph of a body, a table
 * cell, a header or footer, a note or a text box has no paragraph after it, so
 * neither direction states an edit that can be carried out: a consumer refuses
 * the package, or opens it and leaves a revision standing that neither
 * accepting nor rejecting everything can clear. The exceptions are a cell of a
 * row the package is DELETING, where the mark leaves with its row, and an
 * insertion on the mark of a row or cell the package is INSERTING, which
 * comes and goes with it.
 *
 * The walk is over the package model rather than over a list of the containers
 * known today: a container is any sequence that ends in a paragraph, so a part
 * the model grows later is covered the day it arrives instead of the day
 * someone remembers this function.
 *
 * `since` scopes it to the revisions a comparison MINTED: a base may arrive
 * carrying one of these on a paragraph in a part no story mounts, which folio
 * preserves the way it preserves everything else it parses. What this proves
 * is that the comparison writes none of its own.
 */
export const revisedFinalParagraphMarks = (
  packageModel: unknown,
  { since = 0 }: { since?: number } = {},
): FinalParagraphMarkRevision[] => {
  const found: FinalParagraphMarkRevision[] = [];
  // The path is kept as a stack of raw keys and formatted only where something
  // is found. Building the string at every node instead made the walk cost
  // more than the serialization it guards, on a package where it never has
  // anything to report.
  const trail: (string | number)[] = ["package"];
  const pathOf = (): string => {
    let path = "";
    for (const segment of trail) {
      path +=
        typeof segment === "number" ? `[${String(segment)}]` : `.${segment}`;
    }
    return path.slice(1);
  };
  const visit = (value: unknown, structure: TableStructure): void => {
    if (Array.isArray(value)) {
      const last: unknown = value.at(-1);
      const mark = isParagraph(last) ? last["pPrMark"] : undefined;
      const kind = isRecord(mark) ? mark["kind"] : undefined;
      const info = isRecord(mark) ? mark["info"] : undefined;
      const revisionId = isRecord(info) ? info["id"] : undefined;
      const isOurs =
        typeof revisionId === "number" ? revisionId >= since : true;
      if (
        isAParagraphMarkChangeKind(kind) &&
        isOurs &&
        !goesWithTableStructure(structure, kind)
      ) {
        found.push({
          container: pathOf(),
          paragraphIndex: value.length - 1,
          kind,
        });
      }
      for (const [index, item] of value.entries()) {
        trail.push(index);
        visit(item, structure);
        trail.pop();
      }
      return;
    }
    if (value instanceof Map) {
      for (const [key, item] of value) {
        trail.push(String(key));
        visit(item, structure);
        trail.pop();
      }
      return;
    }
    if (
      !isRecord(value) ||
      value instanceof Date ||
      ArrayBuffer.isView(value)
    ) {
      return;
    }
    const inStructure = tableStructureOf(value, structure);
    for (const [key, item] of Object.entries(value)) {
      // Sections partition the body; their endpoints are not physical container ends.
      if (key === "sections" && Array.isArray(value["content"])) continue;
      trail.push(key);
      visit(item, inStructure);
      trail.pop();
    }
  };
  visit(packageModel, "none");
  return found;
};
