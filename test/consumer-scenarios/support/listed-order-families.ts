/**
 * Pairs of operations a batch does not yet apply as its operations one at a
 * time in the order listed, by the cause they share. Each entry lists exactly
 * the pairs that differ: the kinds, and where the second operation's
 * paragraph stands from the first one's. An entry goes when its pairs hold;
 * none is added for a pair that held before.
 */

export const LISTED_ORDER_KINDS = [
  "delete",
  "merge",
  "mergeSpaced",
  "mergeAligned",
  "properties",
  "insertBefore",
  "insertAfter",
  "tableBefore",
  "tableAfter",
  "replace",
  "empty",
  "find",
  "findRepeated",
  "comment",
  "split",
  "replaceRange",
  "formatRange",
  "commentRange",
] as const;
export type ListedOrderKind = (typeof LISTED_ORDER_KINDS)[number];

/** How a batch differs from its operations in turn. */
export type ListedOrderDifference =
  "keepsUnmapped" | "refuses" | "applies" | "reason" | "document";
type Distance = "same" | "next" | "previous" | "later" | "earlier";

export type ListedOrderFamily = {
  family: string;
  difference: ListedOrderDifference;
  /** "reviewed" for tracked and suggested edits alike. */
  mode: "direct" | "reviewed" | "tracked-changes" | "suggested";
  /** Where the pairs differ, when not in every container. */
  containers?: readonly ("body" | "cell" | "footnote")[];
  /** The second operations that differ, by the first and the distance. */
  pairs: Partial<
    Record<`${ListedOrderKind} ${Distance}`, readonly ListedOrderKind[]>
  >;
  /** One pair that differs: container, mode, first and second operation. */
  seen: readonly [
    "body" | "cell" | "footnote",
    "direct" | "tracked-changes" | "suggested",
    string,
    string,
  ];
};

/** Whether a family is about edits made in `mode`. */
export const coversMode = (family: ListedOrderFamily, mode: string): boolean =>
  family.mode === mode || (family.mode === "reviewed" && mode !== "direct");

/** Where the paragraph at `second` stands from the one at `first`. */
export const distanceOf = (first: number, second: number): Distance => {
  const steps = second - first;
  if (steps === 0) return "same";
  if (steps > 0) return steps === 1 ? "next" : "later";
  return steps === -1 ? "previous" : "earlier";
};

export const LISTED_ORDER_FAMILIES = [
  {
    family: "comment numbering order",
    difference: "document",
    mode: "direct",
    pairs: {
      "comment later": ["comment", "commentRange"],
      "comment next": ["comment", "commentRange"],
      "comment same": ["comment", "commentRange"],
      "commentRange later": ["comment", "commentRange"],
      "commentRange next": ["comment", "commentRange"],
      "commentRange same": ["comment"],
    },
    seen: ["body", "direct", "commentA", "commentA"],
  },
  {
    family: "comment numbering order",
    difference: "document",
    mode: "reviewed",
    pairs: {
      "comment later": ["comment", "commentRange"],
      "comment next": ["comment", "commentRange"],
      "comment same": ["comment", "commentRange"],
      "commentRange later": ["comment", "commentRange"],
      "commentRange next": ["comment", "commentRange"],
      "commentRange same": ["comment"],
    },
    seen: ["body", "tracked-changes", "commentA", "commentA"],
  },
  {
    family: "edit after a join reads the paragraphs before it",
    difference: "document",
    mode: "direct",
    pairs: {
      "merge next": [
        "comment",
        "delete",
        "empty",
        "insertAfter",
        "mergeAligned",
        "properties",
        "replace",
        "split",
      ],
      "mergeAligned next": [
        "comment",
        "delete",
        "empty",
        "insertAfter",
        "replace",
        "split",
      ],
      "mergeSpaced next": [
        "comment",
        "delete",
        "empty",
        "insertAfter",
        "mergeAligned",
        "properties",
        "replace",
        "split",
      ],
    },
    seen: ["body", "direct", "mergeA", "deleteB"],
  },
  {
    family: "edit after a join reads the paragraphs before it",
    difference: "document",
    mode: "reviewed",
    pairs: {
      "merge next": ["delete", "insertAfter", "split"],
      "mergeAligned next": ["delete", "insertAfter", "split"],
      "mergeSpaced next": ["delete", "insertAfter", "split"],
      "split next": ["delete"],
    },
    seen: ["body", "tracked-changes", "mergeA", "deleteB"],
  },
  {
    family: "edit inside text an earlier edit changed",
    difference: "document",
    mode: "direct",
    pairs: {
      "comment same": ["find", "replaceRange"],
      "commentRange same": ["commentRange"],
      "find same": ["comment"],
      "mergeSpaced same": ["formatRange"],
      "replaceRange same": ["comment"],
      "split same": ["comment"],
    },
    seen: ["body", "direct", "mergeSpacedA", "formatRangeA"],
  },
  {
    family: "edit inside text an earlier edit changed",
    difference: "document",
    mode: "reviewed",
    pairs: {
      "comment same": ["find", "replaceRange"],
      "commentRange same": [
        "commentRange",
        "find",
        "formatRange",
        "replaceRange",
      ],
      "empty same": ["merge"],
      "find same": ["comment", "split"],
      "findRepeated same": ["split"],
      "mergeSpaced same": ["comment", "empty", "formatRange", "replace"],
      "replaceRange same": ["comment", "split"],
      "split same": ["comment", "commentRange", "formatRange", "replaceRange"],
    },
    seen: ["body", "tracked-changes", "mergeSpacedA", "replaceA"],
  },
  {
    family: "edit inside text an earlier edit changed",
    difference: "document",
    mode: "tracked-changes",
    pairs: {
      "find same": ["mergeSpaced"],
      "replace same": ["mergeSpaced"],
      "replaceRange same": ["mergeSpaced"],
    },
    seen: ["body", "tracked-changes", "replaceA", "mergeSpacedA"],
  },
  {
    family: "edit of a removed paragraph",
    difference: "keepsUnmapped",
    mode: "direct",
    pairs: {
      "delete previous": [
        "comment",
        "delete",
        "empty",
        "find",
        "findRepeated",
        "insertAfter",
        "insertBefore",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "properties",
        "replace",
        "tableAfter",
        "tableBefore",
      ],
      "delete same": [
        "comment",
        "delete",
        "empty",
        "find",
        "findRepeated",
        "insertAfter",
        "insertBefore",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "properties",
        "replace",
        "tableAfter",
        "tableBefore",
      ],
      "merge same": [
        "comment",
        "delete",
        "empty",
        "find",
        "findRepeated",
        "insertAfter",
        "insertBefore",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "properties",
        "replace",
        "tableAfter",
        "tableBefore",
      ],
      "mergeAligned same": [
        "comment",
        "delete",
        "empty",
        "find",
        "findRepeated",
        "insertAfter",
        "insertBefore",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "properties",
        "replace",
        "tableAfter",
        "tableBefore",
      ],
      "mergeSpaced same": [
        "comment",
        "delete",
        "empty",
        "find",
        "findRepeated",
        "insertAfter",
        "insertBefore",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "properties",
        "replace",
        "tableAfter",
        "tableBefore",
      ],
    },
    seen: ["body", "direct", "deleteA", "deleteA"],
  },
  {
    family: "edit of replaced text",
    difference: "keepsUnmapped",
    mode: "direct",
    pairs: {
      "delete same": ["commentRange", "formatRange", "replaceRange", "split"],
      "empty same": ["commentRange", "formatRange", "replaceRange", "split"],
      "find same": ["commentRange", "formatRange", "replaceRange"],
      "replace same": ["commentRange", "formatRange", "replaceRange", "split"],
      "replaceRange same": ["commentRange", "formatRange", "replaceRange"],
      "split same": ["split"],
    },
    seen: ["body", "direct", "deleteA", "splitA"],
  },
  {
    family: "edit of replaced text",
    difference: "keepsUnmapped",
    mode: "reviewed",
    pairs: {
      "delete same": ["commentRange", "formatRange", "replaceRange", "split"],
      "empty same": ["commentRange", "formatRange", "replaceRange", "split"],
      "find same": ["commentRange", "formatRange", "replaceRange"],
      "replace same": ["commentRange", "formatRange", "replaceRange", "split"],
      "replaceRange same": ["commentRange", "formatRange", "replaceRange"],
      "split same": ["split"],
    },
    seen: ["body", "tracked-changes", "deleteA", "splitA"],
  },
  {
    family: "insertion after a split paragraph",
    difference: "document",
    mode: "direct",
    pairs: {
      "split same": ["insertAfter"],
    },
    seen: ["body", "direct", "splitA", "insertAfterA"],
  },
  {
    family: "insertion after a split paragraph",
    difference: "document",
    mode: "direct",
    containers: ["body", "footnote"],
    pairs: {
      "split same": ["tableAfter"],
    },
    seen: ["body", "direct", "splitA", "tableAfterA"],
  },
  {
    family: "insertion after a split paragraph",
    difference: "document",
    mode: "reviewed",
    pairs: {
      "split same": ["insertAfter"],
    },
    seen: ["body", "tracked-changes", "splitA", "insertAfterA"],
  },
  {
    family: "insertion after a split paragraph",
    difference: "document",
    mode: "tracked-changes",
    containers: ["body", "footnote"],
    pairs: {
      "split same": ["tableAfter"],
    },
    seen: ["body", "tracked-changes", "splitA", "tableAfterA"],
  },
  {
    family: "insertion beside a deleted paragraph",
    difference: "document",
    mode: "direct",
    containers: ["footnote"],
    pairs: {
      "delete next": ["insertBefore", "tableBefore"],
    },
    seen: ["footnote", "direct", "deleteA", "insertBeforeB"],
  },
  {
    family: "insertion beside a deleted paragraph",
    difference: "document",
    mode: "direct",
    pairs: {
      "delete same": ["insertAfter", "insertBefore", "tableBefore"],
    },
    seen: ["body", "direct", "deleteC", "insertBeforeC"],
  },
  {
    family: "insertion beside a deleted paragraph",
    difference: "document",
    mode: "direct",
    containers: ["body", "footnote"],
    pairs: {
      "delete same": ["tableAfter"],
    },
    seen: ["body", "direct", "deleteC", "tableAfterC"],
  },
  {
    family: "insertion beside a deleted paragraph",
    difference: "document",
    mode: "direct",
    containers: ["cell"],
    pairs: {
      "tableBefore same": ["delete"],
    },
    seen: ["cell", "direct", "tableBeforeB", "deleteB"],
  },
  {
    family: "insertion beside a deleted paragraph",
    difference: "document",
    mode: "reviewed",
    pairs: {
      "delete same": ["insertAfter", "insertBefore"],
      "insertBefore same": ["delete"],
    },
    seen: ["body", "tracked-changes", "deleteC", "insertBeforeC"],
  },
  {
    family: "insertion beside a deleted paragraph",
    difference: "document",
    mode: "tracked-changes",
    containers: ["cell"],
    pairs: {
      "delete same": ["tableBefore"],
      "tableBefore same": ["delete"],
    },
    seen: ["cell", "tracked-changes", "deleteB", "tableBeforeB"],
  },
  {
    family: "insertion copies properties before the batch",
    difference: "document",
    mode: "direct",
    pairs: {
      "insertBefore same": ["mergeAligned", "properties"],
      "properties same": ["insertAfter", "insertBefore"],
    },
    seen: ["body", "direct", "propertiesA", "insertBeforeA"],
  },
  {
    family: "insertion copies properties before the batch",
    difference: "document",
    mode: "reviewed",
    pairs: {
      "insertBefore same": ["mergeAligned", "properties"],
      "properties same": ["insertAfter", "insertBefore"],
    },
    seen: ["body", "tracked-changes", "propertiesA", "insertBeforeA"],
  },
  {
    family: "insertions into one gap from both sides",
    difference: "document",
    mode: "direct",
    pairs: {
      "insertBefore previous": ["insertAfter"],
    },
    seen: ["body", "direct", "insertBeforeB", "insertAfterA"],
  },
  {
    family: "insertions into one gap from both sides",
    difference: "document",
    mode: "direct",
    containers: ["body", "footnote"],
    pairs: {
      "insertBefore previous": ["tableAfter"],
      "tableBefore previous": ["insertAfter", "tableAfter"],
    },
    seen: ["body", "direct", "insertBeforeB", "tableAfterA"],
  },
  {
    family: "insertions into one gap from both sides",
    difference: "document",
    mode: "reviewed",
    pairs: {
      "insertBefore previous": ["insertAfter"],
    },
    seen: ["body", "tracked-changes", "insertBeforeB", "insertAfterA"],
  },
  {
    family: "insertions into one gap from both sides",
    difference: "document",
    mode: "tracked-changes",
    containers: ["body", "footnote"],
    pairs: {
      "insertBefore previous": ["tableAfter"],
      "tableBefore previous": ["insertAfter", "tableAfter"],
    },
    seen: ["body", "tracked-changes", "insertBeforeB", "tableAfterA"],
  },
  {
    family: "join read before the batch",
    difference: "refuses",
    mode: "direct",
    pairs: {
      "delete previous": ["split"],
      "merge next": ["delete"],
      "mergeAligned next": ["delete", "properties"],
      "mergeSpaced next": ["delete"],
      "split next": ["delete"],
    },
    seen: ["body", "direct", "mergeAlignedA", "propertiesB"],
  },
  {
    family: "join read before the batch",
    difference: "refuses",
    mode: "reviewed",
    pairs: {
      "merge later": ["delete"],
      "merge next": ["delete", "merge", "mergeAligned", "mergeSpaced"],
      "mergeAligned later": ["delete"],
      "mergeAligned next": ["delete", "merge", "mergeAligned", "mergeSpaced"],
      "mergeSpaced later": ["delete"],
      "mergeSpaced next": ["delete", "merge", "mergeAligned", "mergeSpaced"],
      "properties same": ["merge", "mergeSpaced"],
    },
    seen: ["body", "tracked-changes", "mergeA", "mergeB"],
  },
  {
    family: "join read before the batch",
    difference: "refuses",
    mode: "suggested",
    pairs: {
      "merge next": ["properties"],
      "mergeSpaced next": ["properties"],
    },
    seen: ["body", "suggested", "mergeA", "propertiesB"],
  },
  {
    family: "overlap named before the own reason",
    difference: "reason",
    mode: "direct",
    pairs: {
      "delete same": ["find"],
      "empty same": ["empty", "find", "findRepeated"],
      "find same": ["find"],
      "findRepeated same": ["findRepeated"],
      "replace same": ["find", "findRepeated"],
      "replaceRange same": ["find"],
    },
    seen: ["body", "direct", "replaceA", "findA"],
  },
  {
    family: "overlap named before the own reason",
    difference: "reason",
    mode: "direct",
    containers: ["body", "footnote"],
    pairs: {
      "tableAfter same": ["merge", "mergeAligned", "mergeSpaced"],
      "tableBefore previous": ["merge", "mergeAligned", "mergeSpaced"],
    },
    seen: ["body", "direct", "tableAfterA", "mergeA"],
  },
  {
    family: "overlap named before the own reason",
    difference: "reason",
    mode: "reviewed",
    pairs: {
      "delete same": [
        "delete",
        "empty",
        "find",
        "findRepeated",
        "merge",
        "properties",
        "replace",
      ],
      "empty same": ["empty", "find", "findRepeated"],
      "find same": ["find"],
      "findRepeated same": ["findRepeated"],
      "merge same": ["merge", "mergeAligned"],
      "mergeAligned next": ["properties"],
      "mergeAligned same": ["merge", "mergeAligned", "properties"],
      "mergeSpaced same": ["merge", "mergeAligned"],
      "replace same": ["find", "findRepeated"],
      "replaceRange same": ["find"],
    },
    seen: ["body", "tracked-changes", "deleteA", "deleteA"],
  },
  {
    family: "overlap named before the own reason",
    difference: "reason",
    mode: "suggested",
    pairs: {
      "delete same": ["comment"],
      "empty same": ["comment"],
      "properties previous": ["mergeAligned"],
      "properties same": ["delete", "properties"],
    },
    seen: ["body", "suggested", "deleteA", "commentA"],
  },
  {
    family: "overlap named before the own reason",
    difference: "reason",
    mode: "tracked-changes",
    containers: ["body", "footnote"],
    pairs: {
      "merge same": ["tableAfter"],
      "mergeAligned same": ["tableAfter"],
      "mergeSpaced same": ["tableAfter"],
      "tableAfter same": ["merge", "mergeAligned", "mergeSpaced"],
      "tableBefore previous": ["merge", "mergeAligned", "mergeSpaced"],
    },
    seen: ["body", "tracked-changes", "tableAfterA", "mergeA"],
  },
  {
    family: "overlapping edits refused",
    difference: "refuses",
    mode: "direct",
    pairs: {
      "comment same": ["delete", "empty", "replace"],
      "commentRange same": ["delete", "empty", "replace"],
      "delete same": [
        "comment",
        "delete",
        "empty",
        "findRepeated",
        "properties",
        "replace",
      ],
      "empty same": [
        "comment",
        "delete",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "replace",
      ],
      "find same": ["delete", "empty", "replace"],
      "findRepeated same": ["delete", "empty", "replace"],
      "formatRange same": ["delete", "empty", "replace"],
      "insertAfter same": ["merge", "mergeAligned", "mergeSpaced"],
      "insertBefore previous": ["merge", "mergeAligned", "mergeSpaced"],
      "merge next": ["insertBefore"],
      "merge same": ["split"],
      "mergeAligned next": ["insertBefore"],
      "mergeAligned same": ["split"],
      "mergeSpaced next": ["insertBefore"],
      "mergeSpaced same": ["split"],
      "properties previous": ["mergeAligned"],
      "properties same": ["delete", "mergeAligned", "properties", "split"],
      "replace same": [
        "comment",
        "delete",
        "empty",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "replace",
      ],
      "replaceRange same": ["delete", "empty", "replace"],
      "split same": [
        "delete",
        "empty",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "properties",
        "replace",
      ],
    },
    seen: ["body", "direct", "mergeA", "splitA"],
  },
  {
    family: "overlapping edits refused",
    difference: "refuses",
    mode: "direct",
    containers: ["body", "footnote"],
    pairs: {
      "merge next": ["tableBefore"],
      "mergeAligned next": ["tableBefore"],
      "mergeSpaced next": ["tableBefore"],
    },
    seen: ["body", "direct", "mergeA", "tableBeforeB"],
  },
  {
    family: "overlapping edits refused",
    difference: "refuses",
    mode: "reviewed",
    pairs: {
      "comment same": ["delete", "empty", "replace"],
      "commentRange same": ["delete", "empty", "replace"],
      "delete same": ["mergeAligned", "mergeSpaced", "replace"],
      "empty same": ["delete", "replace"],
      "find same": ["delete", "empty", "replace"],
      "findRepeated same": ["delete", "empty", "replace"],
      "formatRange same": ["delete", "empty", "replace"],
      "insertAfter same": ["merge", "mergeAligned", "mergeSpaced"],
      "insertBefore previous": ["merge", "mergeAligned", "mergeSpaced"],
      "merge next": ["insertBefore"],
      "merge same": ["delete", "insertAfter", "mergeSpaced", "split"],
      "mergeAligned next": ["insertBefore"],
      "mergeAligned same": ["delete", "insertAfter", "mergeSpaced", "split"],
      "mergeSpaced next": ["insertBefore"],
      "mergeSpaced same": ["delete", "insertAfter", "mergeSpaced", "split"],
      "properties same": ["mergeAligned", "split"],
      "replace same": ["comment", "delete", "empty", "replace"],
      "replaceRange same": ["delete", "empty", "replace"],
      "split same": [
        "delete",
        "empty",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "properties",
        "replace",
      ],
    },
    seen: ["body", "tracked-changes", "deleteA", "mergeSpacedA"],
  },
  {
    family: "overlapping edits refused",
    difference: "refuses",
    mode: "tracked-changes",
    pairs: {
      "delete same": ["comment"],
      "empty same": ["comment"],
      "properties previous": ["mergeAligned"],
      "properties same": ["delete", "properties"],
    },
    seen: ["body", "tracked-changes", "deleteA", "commentA"],
  },
  {
    family: "overlapping edits refused",
    difference: "refuses",
    mode: "tracked-changes",
    containers: ["body", "footnote"],
    pairs: {
      "merge next": ["tableBefore"],
      "merge same": ["tableAfter"],
      "mergeAligned next": ["tableBefore"],
      "mergeAligned same": ["tableAfter"],
      "mergeSpaced next": ["tableBefore"],
      "mergeSpaced same": ["tableAfter"],
    },
    seen: ["body", "tracked-changes", "mergeA", "tableAfterA"],
  },
  {
    family: "refusal in turn missed",
    difference: "applies",
    mode: "direct",
    pairs: {
      "merge next": ["findRepeated"],
      "mergeAligned next": ["findRepeated"],
      "mergeSpaced next": ["findRepeated"],
      "replaceRange same": ["findRepeated"],
      "split same": ["find"],
    },
    seen: ["body", "direct", "mergeA", "findRepeatedB"],
  },
  {
    family: "refusal in turn missed",
    difference: "applies",
    mode: "reviewed",
    pairs: {
      "delete previous": [
        "delete",
        "insertAfter",
        "merge",
        "mergeAligned",
        "mergeSpaced",
        "properties",
      ],
      "delete same": ["insertAfter", "properties"],
      "merge next": ["insertAfter"],
      "mergeAligned next": ["insertAfter"],
      "mergeSpaced next": ["insertAfter"],
      "replaceRange same": ["findRepeated"],
      "split same": ["find"],
    },
    seen: ["body", "tracked-changes", "deleteA", "propertiesA"],
  },
  {
    family: "refusal in turn missed",
    difference: "applies",
    mode: "tracked-changes",
    containers: ["body", "footnote"],
    pairs: {
      "delete previous": ["tableAfter"],
      "delete same": ["tableAfter", "tableBefore"],
      "merge next": ["tableAfter"],
      "mergeAligned next": ["tableAfter"],
      "mergeSpaced next": ["tableAfter"],
      "properties same": ["tableAfter"],
    },
    seen: ["body", "tracked-changes", "mergeB", "tableAfterC"],
  },
  {
    family: "refusal in turn missed",
    difference: "applies",
    mode: "tracked-changes",
    pairs: {
      "merge next": ["properties"],
      "mergeSpaced next": ["properties"],
    },
    seen: ["body", "tracked-changes", "mergeA", "propertiesB"],
  },
] as const satisfies readonly ListedOrderFamily[];

type GapRow = {
  id: string;
  text: string;
  table?: {
    tableIndex: number;
    rowIndex: number;
    gridColumnIndex: number;
    columnSpan: number;
    outerTableIndex?: number;
  };
};
type GapOperation = {
  id: string;
  type: string;
  blockId?: unknown;
  range?: { blockId?: unknown };
  text?: unknown;
  find?: unknown;
  comment?: unknown;
  position?: unknown;
  tablePlacement?: unknown;
  separator?: unknown;
  mergedParagraphProperties?: unknown;
};

/** The kind the families name an operation by, or `null` for one they do not cover. */
export const listedOrderKindOf = (
  operation: GapOperation,
  rows: readonly GapRow[],
): ListedOrderKind | null => {
  switch (operation.type) {
    case "deleteBlock":
      return "delete";
    case "mergeBlockWithNext":
      if (operation.mergedParagraphProperties !== undefined)
        return "mergeAligned";
      return operation.separator ? "mergeSpaced" : "merge";
    case "setBlockParagraphProperties":
      return "properties";
    case "insertBeforeBlock":
      return "insertBefore";
    case "insertAfterBlock":
      return "insertAfter";
    case "insertTable":
      return operation.position === "before" ? "tableBefore" : "tableAfter";
    case "replaceBlock":
      return operation.text === "" ? "empty" : "replace";
    case "replaceInBlock":
      // Text another paragraph holds too: an earlier join can bring it along.
      return rows.some(
        (row) =>
          row.id !== operation.blockId &&
          typeof operation.find === "string" &&
          row.text.includes(operation.find),
      )
        ? "findRepeated"
        : "find";
    case "commentOnBlock":
      return "comment";
    case "splitBlock":
      return "split";
    case "replaceRange":
      return "replaceRange";
    case "formatRange":
      return "formatRange";
    case "commentOnRange":
      return "commentRange";
    default:
      return null;
  }
};

/** The distance of two paragraphs that share no cell: never next to each other. */
const BEYOND = {
  same: "same",
  next: "later",
  later: "later",
  previous: "earlier",
  earlier: "earlier",
} as const satisfies Record<Distance, Distance>;

/** The cell a row stands in, so two cells' paragraphs are not next to each other. */
const cellOf = (row: GapRow | undefined): string =>
  row?.table === undefined
    ? ""
    : `${row.table.tableIndex} ${row.table.rowIndex} ${row.table.gridColumnIndex}`;

type ListedOrderGapOptions = {
  operations: readonly GapOperation[];
  rows: readonly GapRow[];
  mode: string;
  inBody: boolean;
  /**
   * Paragraphs whose pending insertion the batch took back: a tracked edit does
   * that at once, as a direct one removes a paragraph.
   */
  retracted: ReadonlySet<string>;
  /**
   * Paragraphs whose mark was pending insertion before the batch. A merge with
   * explicit properties across one runs in planned right-to-left order like
   * direct mode rather than refusing the second merge.
   */
  markInserted?: ReadonlySet<string>;
  /**
   * Paragraphs whose deletion was already pending before the batch: they do
   * not count toward the distance between two operations that span them.
   */
  pendingDeleted?: ReadonlySet<string>;
  difference: ListedOrderDifference;
};

/** Distance between `first` and `second`, skipping paragraphs already pending deletion before the batch. */
const effectiveDistance = (
  rows: readonly GapRow[],
  first: number,
  second: number,
  pendingDeleted?: ReadonlySet<string>,
): Distance => {
  if (first === second || !pendingDeleted?.size)
    return distanceOf(first, second);
  const lo = Math.min(first, second);
  const hi = Math.max(first, second);
  let liveBetween = 0;
  for (let i = lo + 1; i < hi; i += 1) {
    if (!pendingDeleted.has(rows[i]?.id ?? "")) liveBetween += 1;
  }
  const signed = first < second ? liveBetween + 1 : -(liveBetween + 1);
  return distanceOf(0, signed);
};

/** The pairs of `operations` known to differ as `difference` says. */
const knownPairs = ({
  operations,
  rows,
  mode,
  inBody,
  retracted,
  markInserted,
  pendingDeleted,
  difference,
}: ListedOrderGapOptions): { family: string; second: string }[] => {
  const placed: { id: string; kind: ListedOrderKind; at: number }[] = [];
  for (const operation of operations) {
    const kind = listedOrderKindOf(operation, rows);
    const block = operation.blockId ?? operation.range?.blockId;
    const at = rows.findIndex((row) => row.id === block);
    if (kind !== null && at >= 0) placed.push({ id: operation.id, kind, at });
  }
  const families: readonly ListedOrderFamily[] = LISTED_ORDER_FAMILIES;
  return placed.flatMap((first, index) => {
    const story = inBody ? "body" : "footnote";
    const container = rows[first.at]?.table === undefined ? story : "cell";
    const isRetracted = retracted.has(rows[first.at]?.id ?? "");
    return placed.slice(index + 1).flatMap((second) => {
      const apart = cellOf(rows[first.at]) !== cellOf(rows[second.at]);
      const steps = effectiveDistance(
        rows,
        first.at,
        second.at,
        pendingDeleted,
      );
      const pair = `${first.kind} ${apart ? BEYOND[steps] : steps}` as const;
      const directMergeChain =
        !apart &&
        steps === "next" &&
        (first.kind === "merge" || first.kind === "mergeSpaced") &&
        second.kind === "mergeAligned" &&
        markInserted?.has(rows[second.at]?.id ?? "") === true;
      // Not in LISTED_ORDER_FAMILIES because that table is pinned on paragraphs
      // that hold words.
      const deleteAfterTableBesideEmpty =
        difference === "document" &&
        mode === "tracked-changes" &&
        container === "body" &&
        !apart &&
        steps === "previous" &&
        first.kind === "delete" &&
        second.kind === "tableAfter" &&
        rows[second.at]?.text === "";
      if (deleteAfterTableBesideEmpty)
        return [
          {
            family: "insertion beside a deleted paragraph",
            second: second.id,
          },
        ];
      const known = families.find(
        (entry) =>
          entry.difference === difference &&
          (coversMode(entry, mode) ||
            ((isRetracted || directMergeChain) &&
              coversMode(entry, "direct"))) &&
          (entry.containers?.includes(container) ?? true) &&
          entry.pairs[pair]?.includes(second.kind) === true,
      );
      return known ? [{ family: known.family, second: second.id }] : [];
    });
  });
};

/**
 * Why a batch may differ from its operations in the order listed in the way
 * `difference` says: the family two of them are in for it, or an operation no
 * family covers.
 */
export const listedOrderGap = (
  options: ListedOrderGapOptions,
): string | null => {
  const uncovered = options.operations.find(
    (operation) => listedOrderKindOf(operation, options.rows) === null,
  );
  return uncovered === undefined
    ? (knownPairs(options).at(0)?.family ?? null)
    : `no listed-order family covers ${uncovered.type}`;
};

/** The operations a known family says a batch applies although they are refused in turn. */
export const knownRefusals = (
  options: Omit<ListedOrderGapOptions, "difference">,
): ReadonlySet<string> =>
  new Set(
    knownPairs({ ...options, difference: "applies" }).map(
      ({ second }) => second,
    ),
  );

/**
 * The pairs are known on paragraphs that hold words and no pending mark.
 * Beside one that was blank or had a mark pending, a batch can also leave the
 * same blocks in another order; that and nothing else is this family.
 */
export const BESIDE_PENDING_FAMILY =
  "order beside a paragraph blank or pending before it";

type EditsBesidePendingOptions = {
  operations: readonly GapOperation[];
  rows: readonly GapRow[];
  /** Paragraphs blank, or with their mark pending, before the batch. */
  unsettled: ReadonlySet<string>;
  /** Tables pending deletion, by index: each stands as one pending block. */
  struckTables: ReadonlySet<number>;
};

/** Whether an operation names an unsettled paragraph, or one directly beside it. */
export const editsBesidePending = ({
  operations,
  rows,
  unsettled,
  struckTables,
}: EditsBesidePendingOptions): boolean =>
  operations.some(({ blockId, range }) => {
    const at = rows.findIndex(({ id }) => id === (blockId ?? range?.blockId));
    const own = rows[at];
    if (own === undefined) return false;
    return [rows[at - 1], own, rows[at + 1]].some((row) => {
      if (row === undefined) return false;
      if (cellOf(row) === cellOf(own)) return unsettled.has(row.id);
      return (
        own.table === undefined &&
        row.table !== undefined &&
        struckTables.has(row.table.tableIndex)
      );
    });
  });

const INSERTION_TYPES: ReadonlySet<string> = new Set([
  "insertBeforeBlock",
  "insertAfterBlock",
  "insertTable",
  "insertSignatureTable",
  "insertTableRow",
  "insertTableColumn",
]);

/** The place an insertion's "after" anchor resolves to; `null` for any other operation. */
const placeAfter = (
  operation: GapOperation,
  rows: readonly GapRow[],
  afterAnchor: ReadonlyMap<string, string>,
): string | null => {
  if (
    operation.type === "insertBeforeBlock" ||
    operation.position === "before" ||
    !INSERTION_TYPES.has(operation.type)
  )
    return null;
  const id = String(operation.blockId);
  const block = `block ${operation.type === "insertAfterBlock" ? (afterAnchor.get(id) ?? id) : id}`;
  const table = rows.find((row) => row.id === operation.blockId)?.table;
  if (table === undefined) return block;
  switch (operation.type) {
    case "insertTableRow":
      return `row ${table.tableIndex} ${table.rowIndex}`;
    case "insertTableColumn":
      return `column ${table.tableIndex} ${table.gridColumnIndex + table.columnSpan}`;
    case "insertAfterBlock":
      return operation.tablePlacement === "besideTable"
        ? `table ${table.outerTableIndex ?? table.tableIndex}`
        : block;
    default:
      return `table ${table.outerTableIndex ?? table.tableIndex}`;
  }
};

/**
 * Whether sending `later` before `other` could change what either does, when
 * both insertions after one place stand around `other`.
 */
const reads = (
  later: GapOperation,
  other: GapOperation,
  rows: readonly GapRow[],
): boolean => {
  // New comments are numbered in the order their operations run.
  if (
    later.comment !== undefined &&
    (other.comment !== undefined || other.type.startsWith("commentOn"))
  )
    return true;
  const structural =
    other.type === "insertTableRow" || other.type === "insertTableColumn";
  if (INSERTION_TYPES.has(other.type) && !structural) return false;
  if (structural && other.type === later.type) return false;
  const id = other.blockId ?? other.range?.blockId;
  const at = rows.findIndex((row) => row.id === id);
  const anchor = rows.findIndex((row) => row.id === later.blockId);
  if (at < 0 || anchor < 0 || at === anchor) return true;
  // Either can hand its paragraph mark to the neighbour it removes or joins.
  if (
    Math.abs(at - anchor) === 1 &&
    (other.type === "mergeBlockWithNext" || other.type === "deleteBlock")
  )
    return true;
  const tables = [rows[at]?.table, rows[anchor]?.table].map(
    (table) => table && (table.outerTableIndex ?? table.tableIndex),
  );
  return tables[0] !== undefined && tables[0] === tables[1];
};

/**
 * The operations as they are sent one at a time to state the listed order. An
 * insertion after an anchor goes after what earlier ones inserted there; sent
 * alone it lands before them, right after the anchor, so a run of them is sent
 * last one first. Returns `null` when the later one reads what an operation
 * between them leaves.
 */
export const sentInListedOrder = <T extends GapOperation>(
  operations: readonly T[],
  rows: readonly GapRow[],
  afterAnchor: ReadonlyMap<string, string>,
): T[] | null => {
  const sent: T[] = [];
  for (const operation of operations) {
    const place = placeAfter(operation, rows, afterAnchor);
    const earlier =
      place === null
        ? -1
        : sent.findIndex(
            (other) => placeAfter(other, rows, afterAnchor) === place,
          );
    if (earlier < 0) {
      sent.push(operation);
      continue;
    }
    if (sent.slice(earlier).some((other) => reads(operation, other, rows)))
      return null;
    sent.splice(earlier, 0, operation);
  }
  return sent;
};
