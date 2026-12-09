/**
 * Pure schema constants referenced by the CLI/MCP tool registry.
 *
 * Kept separate from the command implementations (`fill-template`, `numbering`,
 * `document-properties`, `placeholders`, `sanitize`) so loading the registry
 * for a read command does not pull in the write/rewrite module graph.
 */

export const DOCUMENT_PROPERTY_NAMES: readonly [
  "creator",
  "lastModifiedBy",
  "title",
  "subject",
  "keywords",
  "description",
  "company",
  "manager",
] = [
  "creator",
  "lastModifiedBy",
  "title",
  "subject",
  "keywords",
  "description",
  "company",
  "manager",
] as const;

export type DocumentPropertyName = (typeof DOCUMENT_PROPERTY_NAMES)[number];

/** The content constructs a style map can style. */
export const CONTENT_CONSTRUCTS: readonly [
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "paragraph",
  "numberedParagraph",
  "list",
  "quote",
  "table",
  "tableText",
  "footnoteText",
  "footnoteReference",
  "image",
  "caption",
  "tableHeader",
] = [
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "paragraph",
  "numberedParagraph",
  "list",
  "quote",
  "table",
  "tableText",
  "footnoteText",
  "footnoteReference",
  "image",
  "caption",
  "tableHeader",
] as const;

export const NUMBERING_ACTIONS: readonly ["literal", "apply"] = [
  "literal",
  "apply",
] as const;

export const LABEL_SOURCES: readonly ["displayed", "continuous"] = [
  "displayed",
  "continuous",
] as const;

/** The patterns a draft's placeholders usually take. */
export const DEFAULT_PLACEHOLDER_PATTERNS: readonly string[] = [
  String.raw`\[•\]`,
  String.raw`\[●\]`,
  String.raw`\[…\]`,
  String.raw`\[\.\.\.\]`,
  String.raw`\{\{\s*(?<name>[^{}]+?)\s*\}\}`,
  String.raw`\[\[\s*(?<name>[^[\]]+?)\s*\]\]`,
  // Drafting notes: a bracketed note with its author's initials
  // ([AB: DECIDE …]), or one led by an all-caps marker ([OVĚŘIT …]).
  String.raw`\[\p{Lu}{2,}:[^\]]*\]`,
  String.raw`\[(?:OVĚŘIT|ROZHODNOUT|DOPLNIT|ZKONTROLOVAT|TODO|TBD|CHECK|CONFIRM)(?=[\s:\]–-])[^\]]*\]`,
  String.raw`\bTODO\b`,
];

export const SANITIZE_TARGETS: readonly ["comments", "rsids", "properties"] = [
  "comments",
  "rsids",
  "properties",
] as const;

export type SanitizeTarget = (typeof SANITIZE_TARGETS)[number];

/** What `sanitize` removes when the caller names nothing. */
export const DEFAULT_SANITIZE_TARGETS: readonly SanitizeTarget[] = [
  "comments",
  "rsids",
];
