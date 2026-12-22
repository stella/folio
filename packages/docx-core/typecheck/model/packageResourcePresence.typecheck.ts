/** Exact resource restoration preserves explicitly undefined own fields. */
import { NO_READER_CAPTURES } from "../../src/model/content";
import type { DocxPackage } from "../../src/model/document";

const PACKAGE = {
  readerCaptures: NO_READER_CAPTURES,
  document: { content: [] },
  styles: undefined,
  relationships: undefined,
  media: undefined,
} satisfies DocxPackage;

export type PackageResourcePresenceProof = typeof PACKAGE;
