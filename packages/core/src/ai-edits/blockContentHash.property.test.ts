/**
 * A block's content hash changes with every edit a deletion or rewrite of the
 * block would lose, and with nothing else: formatting, how runs are split, and
 * the editing bookmark `_GoBack`, which editors keep to mark the last edit and
 * nothing points at, leave it as it was. It reads the same from the snapshot
 * after a save and reopen.
 */
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { fixtureRelationshipId } from "../../../../test/relationshipId";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { createDocx } from "../docx/rezip";
import type {
  BlockContent,
  Comment,
  Footnote,
  Paragraph,
  ParagraphContent,
  Run,
  RunContent,
} from "../types/document";
import { FolioDocxReviewer } from "./headless";

const TARGET = "10000001";
const DATE = "2026-01-01T00:00:00Z";

const PICTURES = [
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=",
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
] as const;

const FOOTNOTE_ID = 10;

type Segment =
  | { kind: "text"; text: string; bold: boolean }
  | { kind: "tab" }
  | { kind: "lineBreak" }
  | { kind: "symbol"; char: "F04A" | "F04C" }
  | { kind: "picture"; picture: 0 | 1 }
  | { kind: "footnote" }
  | { kind: "field"; instruction: " PAGE " | " NUMPAGES " }
  | { kind: "hyperlink"; href: string; text: string }
  | { kind: "bookmark"; name: string }
  | { kind: "openBookmark"; name: string }
  | { kind: "comment"; text: string }
  | { kind: "insertion"; text: string; author: string }
  | { kind: "deletion"; text: string; author: string };

const WORDS = ["Alpha", "Bravo", "the Supplier", "shall"] as const;
const word = fc.constantFrom(...WORDS);

const segmentArbitrary: fc.Arbitrary<Segment> = fc.oneof(
  fc.record({
    kind: fc.constant("text" as const),
    text: word,
    bold: fc.boolean(),
  }),
  fc.constant({ kind: "tab" as const }),
  fc.constant({ kind: "lineBreak" as const }),
  fc.record({
    kind: fc.constant("symbol" as const),
    char: fc.constantFrom("F04A" as const, "F04C" as const),
  }),
  fc.record({
    kind: fc.constant("picture" as const),
    picture: fc.constantFrom(0 as const, 1 as const),
  }),
  fc.constant({ kind: "footnote" as const }),
  fc.record({
    kind: fc.constant("field" as const),
    instruction: fc.constantFrom(" PAGE " as const, " NUMPAGES " as const),
  }),
  fc.record({
    kind: fc.constant("hyperlink" as const),
    href: fc.constantFrom("https://example.com/a", "https://example.com/b"),
    text: word,
  }),
  fc.record({
    kind: fc.constant("bookmark" as const),
    name: fc.constantFrom("Clause", "Schedule"),
  }),
  fc.record({
    kind: fc.constant("openBookmark" as const),
    name: fc.constantFrom("Clause", "Schedule"),
  }),
  fc.record({ kind: fc.constant("comment" as const), text: word }),
  fc.record({
    kind: fc.constant("insertion" as const),
    text: word,
    author: fc.constantFrom("Ana", "Ben"),
  }),
  fc.record({
    kind: fc.constant("deletion" as const),
    text: word,
    author: fc.constantFrom("Ana", "Ben"),
  }),
);

const run = (content: RunContent, bold = false): Run => ({
  type: "run",
  ...(bold && { formatting: { bold: true } }),
  content: [content],
});
const textRun = (text: string, bold = false) =>
  run({ type: "text", text }, bold);

/**
 * `segments` as paragraph content, the first at position `first` of the
 * paragraph: a bookmark's id follows its position, a comment's id its count.
 */
const contentOf = (
  segments: readonly Segment[],
  first = 0,
): ParagraphContent[] => {
  let comment = 0;
  return segments.flatMap((segment, index): ParagraphContent[] => {
    const bookmark = 100 + first + index;
    switch (segment.kind) {
      case "text":
        return [textRun(segment.text, segment.bold)];
      case "tab":
        return [run({ type: "tab" })];
      case "lineBreak":
        return [run({ type: "break", breakType: "textWrapping" })];
      case "symbol":
        return [run({ type: "symbol", font: "Wingdings", char: segment.char })];
      case "picture":
        return [
          run({
            type: "drawing",
            image: {
              type: "image",
              rId: fixtureRelationshipId(`rId_img_${String(segment.picture)}`),
              src: PICTURES[segment.picture],
              size: { width: 914_400, height: 914_400 },
              wrap: { type: "inline" },
            },
          }),
        ];
      case "footnote":
        return [run({ type: "footnoteRef", id: FOOTNOTE_ID })];
      case "field":
        return [
          {
            type: "simpleField",
            instruction: segment.instruction,
            fieldType: segment.instruction === " PAGE " ? "PAGE" : "NUMPAGES",
            content: [textRun("1")],
          },
        ];
      case "hyperlink":
        return [
          {
            type: "hyperlink",
            href: segment.href,
            children: [textRun(segment.text)],
          },
        ];
      case "bookmark": {
        return [
          { type: "bookmarkStart", id: bookmark, name: segment.name },
          { type: "bookmarkEnd", id: bookmark },
        ];
      }
      case "openBookmark":
        // A start with no end anywhere: the paragraph carries it.
        return [{ type: "bookmarkStart", id: bookmark, name: segment.name }];
      case "comment": {
        const id = comment;
        comment += 1;
        return [
          { type: "commentRangeStart", id },
          textRun(segment.text),
          { type: "commentRangeEnd", id },
          { type: "commentReference", id },
        ];
      }
      case "insertion":
        return [
          {
            type: "insertion",
            info: { id: 900, author: segment.author, date: DATE },
            content: [textRun(segment.text)],
          },
        ];
      case "deletion":
        return [
          {
            type: "deletion",
            info: { id: 901, author: segment.author, date: DATE },
            content: [textRun(segment.text)],
          },
        ];
      default: {
        const unreachable: never = segment;
        return unreachable;
      }
    }
  });
};

const commentsOf = (segments: readonly Segment[]): Comment[] =>
  segments
    .filter((segment) => segment.kind === "comment")
    .map((_, id) => ({
      id,
      author: "Dana Lindqvist",
      initials: "DL",
      date: DATE,
      content: [
        { type: "paragraph", content: [textRun(`Note ${String(id)}`)] },
      ],
    }));

/** What an edit adds to the paragraphs around the target. */
type Neighbours = {
  previous: readonly ParagraphContent[];
  /** Body content between the previous paragraph and the target. */
  between: readonly BlockContent[];
  next: readonly ParagraphContent[];
};
const NO_NEIGHBOURS: Neighbours = { previous: [], between: [], next: [] };

const docxOf = (
  content: readonly ParagraphContent[],
  comments: Comment[],
  { previous, between, next }: Neighbours = NO_NEIGHBOURS,
) => {
  const paragraph = (paraId: string, body: readonly ParagraphContent[]) =>
    ({ type: "paragraph", paraId, content: [...body] }) satisfies Paragraph;
  const footnote: Footnote = {
    type: "footnote",
    id: FOOTNOTE_ID,
    noteType: "normal",
    content: [{ type: "paragraph", content: [textRun("A note.")] }],
  };
  return createDocx({
    package: {
      document: {
        content: [
          paragraph("10000000", [textRun("Before."), ...previous]),
          ...between,
          paragraph(TARGET, content),
          paragraph("10000002", [...next, textRun("After.")]),
        ],
        ...(comments.length > 0 && { comments }),
      },
      footnotes: [footnote],
    },
  });
};

const hashOf = async (bytes: ArrayBuffer): Promise<string> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Reader",
  });
  const hash = reviewer.snapshot().anchors[TARGET]?.contentHash;
  if (hash === undefined) throw new Error("The target block has no anchor");
  return hash;
};

const reopenedHashOf = async (bytes: ArrayBuffer): Promise<string> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Reader",
  });
  return hashOf(await reviewer.toBuffer());
};

/** Whether an edit guarded by `contentHash` applies to the target. */
const guardHolds = async (
  bytes: ArrayBuffer,
  contentHash: string,
): Promise<boolean> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Reader",
  });
  const { applied } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "suggested",
      operations: [
        {
          id: "guarded",
          type: "insertAfterBlock",
          blockId: TARGET,
          text: "Guarded.",
          precondition: { blockContentHash: contentHash },
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  return applied.length === 1;
};

/** An edit of the target's content: a reader loses it with the block. */
type ContentEdit =
  | { type: "insert"; at: number; segment: Segment }
  | { type: "remove"; at: number }
  | { type: "retext"; at: number }
  | { type: "repoint"; at: number }
  | { type: "annotate"; at: number };

/** An edit that leaves the content as it was. */
type FormattingEdit =
  | { type: "toggleBold"; at: number }
  | { type: "splitRun"; at: number; bold: boolean }
  | { type: "editingBookmark"; at: number; span: EditingBookmarkSpan }
  | { type: "reauthor"; at: number };

/**
 * Where the editing bookmark sits: a point in the target, or a range that
 * opens in the paragraph before it, between that paragraph and the target,
 * or closes in the one after it.
 */
type EditingBookmarkSpan = "point" | "fromPrevious" | "fromBetween" | "toNext";

/** The target's content and its neighbours' after a formatting edit. */
type FormattingEdited = {
  target: ParagraphContent[];
  neighbours: Neighbours;
};

/** `segments` with one content edit, or `null` when it does not apply. */
const withContentEdit = (
  segments: readonly Segment[],
  edit: ContentEdit,
): Segment[] | null => {
  const next = [...segments];
  const at = edit.at % Math.max(1, segments.length);
  const segment = segments[at];
  switch (edit.type) {
    case "insert":
      next.splice(edit.at % (segments.length + 1), 0, edit.segment);
      return next;
    case "remove":
      if (segment === undefined) return null;
      next.splice(at, 1);
      return next;
    case "retext":
      switch (segment?.kind) {
        case "text":
        case "hyperlink":
        case "comment":
        case "insertion":
        case "deletion":
          next[at] = { ...segment, text: `${segment.text}x` };
          return next;
        default:
          return null;
      }
    case "annotate":
      // A peer's comment on words already there: no text changes.
      if (segment?.kind !== "text") return null;
      next[at] = { kind: "comment", text: segment.text };
      return next;
    case "repoint":
      switch (segment?.kind) {
        case "picture":
          next[at] = { ...segment, picture: segment.picture === 0 ? 1 : 0 };
          return next;
        case "hyperlink":
          next[at] = { ...segment, href: `${segment.href}x` };
          return next;
        case "bookmark":
        case "openBookmark":
          next[at] = { ...segment, name: `${segment.name}X` };
          return next;
        case "symbol":
          next[at] = {
            ...segment,
            char: segment.char === "F04A" ? "F04C" : "F04A",
          };
          return next;
        case "field":
          next[at] = {
            ...segment,
            instruction:
              segment.instruction === " PAGE " ? " NUMPAGES " : " PAGE ",
          };
          return next;
        default:
          return null;
      }
    default: {
      const unreachable: never = edit;
      return unreachable;
    }
  }
};

/** The paragraphs after one formatting edit, or `null` when it does not apply. */
const withFormattingEdit = (
  segments: readonly Segment[],
  edit: FormattingEdit,
): FormattingEdited | null => {
  const target = withTargetFormattingEdit(segments, edit);
  if (target === null) return null;
  if (edit.type !== "editingBookmark")
    return { target, neighbours: NO_NEIGHBOURS };
  const start = { type: "bookmarkStart", id: 7, name: "_GoBack" } as const;
  const end = { type: "bookmarkEnd", id: 7 } as const;
  switch (edit.span) {
    case "point":
      return { target, neighbours: NO_NEIGHBOURS };
    case "fromPrevious":
      return { target, neighbours: { ...NO_NEIGHBOURS, previous: [start] } };
    case "fromBetween":
      return { target, neighbours: { ...NO_NEIGHBOURS, between: [start] } };
    case "toNext":
      return { target, neighbours: { ...NO_NEIGHBOURS, next: [end] } };
    default: {
      const unreachable: never = edit.span;
      return unreachable;
    }
  }
};

/** The target's content with one formatting edit, or `null`. */
const withTargetFormattingEdit = (
  segments: readonly Segment[],
  edit: FormattingEdit,
): ParagraphContent[] | null => {
  const at = edit.at % Math.max(1, segments.length);
  const segment = segments[at];
  const before = contentOf(segments.slice(0, at));
  const after = contentOf(segments.slice(at + 1), at + 1);
  // Comment ids restart per slice; only edits of plain text and revisions
  // keep the slices apart, so a document with comments takes none of them.
  if (segments.some(({ kind }) => kind === "comment")) return null;
  switch (edit.type) {
    case "toggleBold":
      if (segment?.kind !== "text") return null;
      return [...before, textRun(segment.text, !segment.bold), ...after];
    case "splitRun": {
      if (segment?.kind !== "text" || segment.text.length < 2) return null;
      const middle = Math.floor(segment.text.length / 2);
      return [
        ...before,
        textRun(segment.text.slice(0, middle), segment.bold),
        textRun(segment.text.slice(middle), edit.bold),
        ...after,
      ];
    }
    case "editingBookmark":
      return [
        ...before,
        ...(edit.span === "fromPrevious" || edit.span === "fromBetween"
          ? []
          : [{ type: "bookmarkStart", id: 7, name: "_GoBack" } as const]),
        ...(edit.span === "toNext"
          ? []
          : [{ type: "bookmarkEnd", id: 7 } as const]),
        ...contentOf(segments.slice(at), at),
      ];
    case "reauthor":
      if (segment?.kind !== "insertion" && segment?.kind !== "deletion")
        return null;
      return [
        ...before,
        ...contentOf(
          [{ ...segment, author: segment.author === "Ana" ? "Ben" : "Ana" }],
          at,
        ),
        ...after,
      ];
    default: {
      const unreachable: never = edit;
      return unreachable;
    }
  }
};

const segmentsArbitrary = fc.array(segmentArbitrary, {
  minLength: 1,
  maxLength: 6,
});

describe("block content hash", () => {
  test(
    "changes with every content edit and reads the same after a save",
    async () => {
      await assertProperty(
        fc.asyncProperty(
          segmentsArbitrary,
          fc.oneof(
            fc.record({
              type: fc.constant("insert" as const),
              at: fc.nat(8),
              segment: segmentArbitrary,
            }),
            fc.record({ type: fc.constant("remove" as const), at: fc.nat(8) }),
            fc.record({ type: fc.constant("retext" as const), at: fc.nat(8) }),
            fc.record({ type: fc.constant("repoint" as const), at: fc.nat(8) }),
            fc.record({
              type: fc.constant("annotate" as const),
              at: fc.nat(8),
            }),
          ),
          async (segments, edit) => {
            const edited = withContentEdit(segments, edit);
            fc.pre(edited !== null);
            const base = await docxOf(
              contentOf(segments),
              commentsOf(segments),
            );
            const editedBytes = await docxOf(
              contentOf(edited ?? []),
              commentsOf(edited ?? []),
            );
            const hash = await hashOf(base);
            expect(await reopenedHashOf(base)).toBe(hash);
            expect(await hashOf(editedBytes)).not.toBe(hash);
            // The snapshot's hash is the one apply checks, so a guard written
            // from it holds on the block it read and fails once a peer edits.
            expect(await guardHolds(base, hash)).toBe(true);
            expect(await guardHolds(editedBytes, hash)).toBe(false);
          },
        ),
        {
          id: "block content hash changes with every content edit",
          numRuns: 40,
        },
      );
    },
    propertyTestTimeout(60_000),
  );

  test(
    "keeps its value through formatting, run splits and the editing bookmark",
    async () => {
      await assertProperty(
        fc.asyncProperty(
          segmentsArbitrary,
          fc.oneof(
            fc.record({
              type: fc.constant("toggleBold" as const),
              at: fc.nat(8),
            }),
            fc.record({
              type: fc.constant("splitRun" as const),
              at: fc.nat(8),
              bold: fc.boolean(),
            }),
            fc.record({
              type: fc.constant("editingBookmark" as const),
              at: fc.nat(8),
              span: fc.constantFrom(
                "point" as const,
                "fromPrevious" as const,
                "fromBetween" as const,
                "toNext" as const,
              ),
            }),
            fc.record({
              type: fc.constant("reauthor" as const),
              at: fc.nat(8),
            }),
          ),
          async (segments, edit) => {
            const edited = withFormattingEdit(segments, edit);
            fc.pre(edited !== null);
            const comments = commentsOf(segments);
            if (edited === null) return;
            expect(
              await hashOf(
                await docxOf(edited.target, comments, edited.neighbours),
              ),
            ).toBe(await hashOf(await docxOf(contentOf(segments), comments)));
          },
        ),
        {
          id: "block content hash ignores formatting edits",
          numRuns: 40,
        },
      );
    },
    propertyTestTimeout(60_000),
  );
});
