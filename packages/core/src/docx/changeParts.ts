/**
 * The parts of a package a tracked change can stand in. The id census reads
 * every part {@link CHANGE_PART_PATH} matches and the change list lists every
 * record those parts state, each under its part kind or as a part of its own,
 * so the two read the same parts. Every field of the package model names the
 * kinds it is read from or why it holds no tracked change: a new field does
 * not compile until it says which, and a new kind not until it has a place in
 * the list's order.
 */
import type { DocxPackage, RecordField } from "../types/document";

/** The parts the id census reads and the change list lists: every XML part under `word/`. */
export const CHANGE_PART_PATH = /^word\/.+\.xml$/iu;

const SEPARATOR_NOTE = "a separator note, read for layout and never written";
const NO_CONTENT = "relationships name parts and hold no content";

/** Each field of the package model: the part kinds it is read from, or why it holds no tracked change. */
const PACKAGE_FIELD_CHANGE_PARTS = {
  conformanceClass: { none: "the namespace the main document is read in" },
  readerCaptures: { none: "markup the reader captured, never saved" },
  document: { kinds: ["main", "comment"] },
  settings: { none: "settings switch tracking on or off and record no change" },
  styles: { kinds: ["styles"] },
  theme: { none: "a DrawingML theme, outside the revision markup" },
  numbering: { kinds: ["numbering"] },
  fontTable: { none: "font declarations, outside the revision markup" },
  footnotes: { kinds: ["footnote"] },
  footnoteSeparator: { none: SEPARATOR_NOTE },
  footnoteContinuationSeparator: { none: SEPARATOR_NOTE },
  endnotes: { kinds: ["endnote"] },
  endnoteSeparator: { none: SEPARATOR_NOTE },
  endnoteContinuationSeparator: { none: SEPARATOR_NOTE },
  headers: { kinds: ["header"] },
  footers: { kinds: ["footer"] },
  relationships: { none: NO_CONTENT },
  media: { none: "binary parts" },
  copiedParts: { none: "binary and drawing parts pasted content names" },
  annotationRelationships: { none: NO_CONTENT },
  properties: { none: "document properties, outside the revision markup" },
  foreignNamespaces: {
    none: "namespace prefixes, outside the revision markup",
  },
} as const satisfies Record<
  RecordField<DocxPackage>,
  { kinds: readonly string[] } | { none: string }
>;

/** A kind of part a change is listed under. */
export type ChangePartKind = Extract<
  (typeof PACKAGE_FIELD_CHANGE_PARTS)[keyof typeof PACKAGE_FIELD_CHANGE_PARTS],
  { kinds: unknown }
>["kinds"][number];

/** `kinds`, which compiles only when it names every kind. */
const everyKind = <const Kinds extends readonly ChangePartKind[]>(
  kinds: Kinds &
    ([Exclude<ChangePartKind, Kinds[number]>] extends [never]
      ? unknown
      : never),
): Kinds => kinds;

/** Every kind of part a change is listed under, in the order the list keeps. */
export const CHANGE_PART_KINDS = everyKind([
  "main",
  "header",
  "footer",
  "footnote",
  "endnote",
  "comment",
  "numbering",
  "styles",
]);
