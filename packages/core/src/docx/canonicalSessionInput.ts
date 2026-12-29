import {
  type Err,
  type Ok,
  Result,
  TaggedError,
  type TaggedErrorClass,
} from "better-result";

import {
  documentStories,
  idKey,
  keepSourceIdCensus,
  packageParagraphIds,
  paragraphsThroughTextBoxes,
  type SourceIdCensus,
} from "@stll/docx-core/ops";
import { MalformedXmlReferenceError } from "@stll/docx-core/xml";

import type { Document } from "../types/document";
import { type DocxInput, toArrayBuffer } from "../utils/docxInput";
import {
  detectDocxContainerType,
  DOCX_CONTAINER_TYPES,
} from "./encryption/containerFormat";
import { LEGACY_CONTAINER_MESSAGE } from "./encryption/errors";
import {
  isDigitallySignedPackage,
  planPackageParaIds,
  signedPackageMutationError,
  writePackagePartsWithOriginals,
} from "./ensureParaIds";
import { uniqueControlIdUpdates } from "./ensureUniqueControlIds";
import { uniqueRevisionIdUpdates } from "./ensureUniqueRevisionIds";
import type { DocumentSourceBody } from "./headerFooterVerbatim";
import { keepNormalizedSourceParts } from "./normalizedSourceParts";
import { MalformedPackageRelationshipsError } from "./packageRelationshipsRoot";
import {
  parseDocx,
  parseDocxWithPreviewBudget,
  type ParseOptions,
} from "./parser";

const CanonicalDocxInputErrorBase: TaggedErrorClass<"CanonicalDocxInputError"> =
  TaggedError("CanonicalDocxInputError");

export class CanonicalDocxInputError extends CanonicalDocxInputErrorBase<{
  message: string;
  cause?: unknown;
}> {}

/** Why a package cannot seed a canonical session. */
export type CanonicalDocxInputFailure =
  | CanonicalDocxInputError
  | MalformedXmlReferenceError
  | MalformedPackageRelationshipsError;

/**
 * The malformation a normalization step refused a part for, if that is why:
 * a reference XML refuses, or package relationships that are not. Both
 * engines refuse a package with these errors.
 */
const malformedPartCause = (
  cause: unknown,
):
  | MalformedXmlReferenceError
  | MalformedPackageRelationshipsError
  | undefined => {
  for (let current = cause; current instanceof Error; current = current.cause) {
    if (
      current instanceof MalformedXmlReferenceError ||
      current instanceof MalformedPackageRelationshipsError
    )
      return current;
  }
  return undefined;
};

/**
 * Canonical seeding supports plaintext packages; refuse encryption before ZIP
 * normalization. A package that repeats a paragraph, content control or
 * revision id is given unique ones, every paragraph, control and revision
 * kept.
 */
export const prepareCanonicalDocxInput = async (
  input: DocxInput,
): Promise<
  | Err<ArrayBuffer, CanonicalDocxInputFailure>
  | Ok<Uint8Array<ArrayBufferLike>, CanonicalDocxInputFailure>
> => {
  const source = await prepareCanonicalDocxSource(input);
  return source.isErr()
    ? Result.err(source.error)
    : Result.ok(source.value.docx);
};

/** A canonical input package and the paragraph ids normalizing it minted. */
export type CanonicalDocxSource = {
  docx: Uint8Array<ArrayBufferLike>;
  /**
   * Ids written for paragraphs the package names none for, or names one
   * another paragraph already holds: they say nothing about the paragraph
   * across versions of the document.
   */
  mintedParaIds: ReadonlySet<string>;
  /** The ids its physical revision records and its annotations hold. */
  ids: SourceIdCensus | undefined;
};

/**
 * Every id normalization of a package over one read of its parts: paragraph
 * ids, then content control ids, then revision ids, each pass reading the
 * texts the one before wrote. The package is written once, if at all.
 */
const preparedOriginalParts = new WeakMap<
  Uint8Array,
  ReadonlyMap<string, Uint8Array<ArrayBuffer>>
>();

const normalizeCanonicalPackage = async (
  bytes: ArrayBuffer,
): Promise<CanonicalDocxSource> => {
  const paragraphs = await planPackageParaIds(bytes);
  const signed = isDigitallySignedPackage(paragraphs.entries);
  if (signed && paragraphs.updates.size > 0) throw signedPackageMutationError();
  const texts = new Map(paragraphs.partTexts);
  const updates = new Map(paragraphs.updates);
  for (const [path, text] of updates) texts.set(path, text);
  const apply = (rewritten: ReadonlyMap<string, string> | undefined): void => {
    for (const [path, text] of rewritten ?? []) {
      texts.set(path, text);
      updates.set(path, text);
    }
  };
  // A signed package keeps its control and revision ids as it holds them.
  if (!signed) apply(uniqueControlIdUpdates(texts)?.updates);
  const revisions = signed ? undefined : uniqueRevisionIdUpdates(texts);
  apply(revisions?.updates);
  if (updates.size === 0) {
    const docx = new Uint8Array(bytes);
    preparedOriginalParts.set(docx, new Map());
    return {
      docx,
      mintedParaIds: new Set(paragraphs.mintedParaIds),
      ids: revisions?.census,
    };
  }
  const written = await writePackagePartsWithOriginals(bytes, updates);
  if (written.standardMainDocumentPath) {
    preparedOriginalParts.set(written.docx, written.originalParts);
  }
  return {
    docx: written.docx,
    mintedParaIds: new Set(paragraphs.mintedParaIds),
    ids: revisions?.census,
  };
};

/** {@link prepareCanonicalDocxInput}, with the paragraph ids it minted. */
export const prepareCanonicalDocxSource = async (
  input: DocxInput,
): Promise<Result<CanonicalDocxSource, CanonicalDocxInputFailure>> => {
  const bytes = await Result.tryPromise({
    try: () => toArrayBuffer(input),
    catch: (cause) =>
      new CanonicalDocxInputError({
        message: "Cannot read canonical document bytes.",
        cause,
      }),
  });
  if (bytes.isErr()) return Result.err(bytes.error);
  if (detectDocxContainerType(bytes.value) === DOCX_CONTAINER_TYPES.CFB) {
    const reader = await Result.tryPromise({
      try: () => import("./encryption/compoundFile"),
      catch: (cause: unknown) =>
        new CanonicalDocxInputError({
          message: "Failed to load the compound document reader.",
          cause,
        }),
    });
    if (reader.isErr()) return Result.err(reader.error);
    const { compoundFileContents, COMPOUND_FILE_CONTENTS } = reader.value;
    return Result.err(
      new CanonicalDocxInputError({
        message:
          compoundFileContents(bytes.value) ===
          COMPOUND_FILE_CONTENTS.otherFormat
            ? LEGACY_CONTAINER_MESSAGE
            : "Password-protected documents are unavailable in the experimental canonical session.",
      }),
    );
  }
  return Result.tryPromise({
    // Paragraph ids, content control ids and revision ids, each unique in
    // the package as the model holds them.
    try: () => normalizeCanonicalPackage(bytes.value),
    catch: (cause): CanonicalDocxInputFailure =>
      malformedPartCause(cause) ??
      new CanonicalDocxInputError({
        message:
          cause instanceof Error
            ? cause.message
            : "Canonical document normalization failed.",
        cause,
      }),
  });
};

/** A package read for a canonical session. */
export type CanonicalDocx = {
  document: Document;
  /** The paragraph ids normalizing the package minted. */
  mintedParaIds: ReadonlySet<string>;
};

/**
 * How an editor parses a package it opens in a canonical session: no
 * template-variable scan, fonts loaded after the first render.
 */
export const CANONICAL_DOCX_PARSE_OPTIONS: Readonly<
  Pick<ParseOptions, "detectVariables" | "preloadFonts">
> = {
  detectVariables: false,
  preloadFonts: false,
};

/**
 * Read a package for a canonical session: normalize it
 * ({@link prepareCanonicalDocxSource}) and parse the result. A save of the
 * document writes each part the session leaves as read with the package's
 * own bytes, so normalizing changes no part an edit does not reach.
 */
export const openCanonicalDocx = (
  input: DocxInput,
  options: ParseOptions = {},
): Promise<Result<CanonicalDocx, CanonicalDocxInputFailure>> =>
  openCanonical(input, options, { sourceBody: "copy" });

const EDITOR_OPEN_FRAME_BUDGET_MS = 16;
// Bound the extra compressed bytes retained to let the browser run between
// normalization and parsing. Larger borrowed inputs yield only after parsing.
const MAX_OPEN_SNAPSHOT_BYTES = 1024 * 1024;

type OpenScheduler = {
  now: () => number;
  yield: () => Promise<void>;
};

const browserOpenScheduler = (): OpenScheduler | undefined => {
  const scheduler =
    typeof window === "undefined" ? undefined : window.scheduler;
  if (typeof scheduler?.yield !== "function") return undefined;
  return { now: () => performance.now(), yield: () => scheduler.yield() };
};

const resumeOpen = (scheduler: OpenScheduler) =>
  Result.tryPromise({
    try: () => scheduler.yield(),
    catch: (cause) =>
      new CanonicalDocxInputError({
        message: "Document opening was interrupted.",
        cause,
      }),
  });

type OpenMode = {
  sourceBody: DocumentSourceBody;
  scheduler?: OpenScheduler | undefined;
  checkBudget?: (() => void) | undefined;
};

const openCanonical = async (
  input: DocxInput,
  options: ParseOptions,
  { sourceBody, scheduler, checkBudget }: OpenMode,
): Promise<Result<CanonicalDocx, CanonicalDocxInputFailure>> => {
  let started = scheduler?.now() ?? 0;
  const bytes = await Result.tryPromise({
    try: async () => {
      const buffer = await toArrayBuffer(input);
      const borrowed =
        input === buffer ||
        (input instanceof Uint8Array && input.buffer === buffer);
      // A package with all its ids can pass through normalization unchanged.
      // Never resume a read from storage the caller could have reused.
      if (
        borrowed &&
        scheduler !== undefined &&
        buffer.byteLength <= MAX_OPEN_SNAPSHOT_BYTES
      ) {
        return {
          source: new Uint8Array(new Uint8Array(buffer)).buffer,
          borrowed: false,
        };
      }
      return { source: buffer, borrowed };
    },
    catch: (cause) =>
      new CanonicalDocxInputError({
        message: "Cannot read canonical document bytes.",
        cause,
      }),
  });
  if (bytes.isErr()) return Result.err(bytes.error);
  const { source, borrowed } = bytes.value;
  const prepared = await prepareCanonicalDocxSource(source);
  checkBudget?.();
  if (prepared.isErr()) return Result.err(prepared.error);
  if (
    !borrowed &&
    scheduler !== undefined &&
    scheduler.now() - started >= EDITOR_OPEN_FRAME_BUDGET_MS
  ) {
    const resumed = await resumeOpen(scheduler);
    if (resumed.isErr()) return Result.err(resumed.error);
    started = scheduler.now();
  }
  const parsed = await Result.tryPromise({
    try: async () => {
      const document = await parseDocxWithPreviewBudget(
        prepared.value.docx,
        options,
        {},
        sourceBody,
      );
      keepSourceIdCensus(document, prepared.value.ids);
      const sameBuffer = (left: Uint8Array, right: Uint8Array): boolean => {
        if (left.byteLength !== right.byteLength) return false;
        for (let i = 0; i < left.byteLength; i += 1)
          if (left[i] !== right[i]) return false;
        return true;
      };
      const originalParts =
        document.originalBuffer !== undefined &&
        sameBuffer(new Uint8Array(document.originalBuffer), prepared.value.docx)
          ? preparedOriginalParts.get(prepared.value.docx)
          : undefined;
      await keepNormalizedSourceParts({
        source,
        document,
        ...(originalParts === undefined ? {} : { originalParts }),
      });
      return document;
    },
    catch: (cause) =>
      malformedPartCause(cause) ??
      new CanonicalDocxInputError({
        message:
          cause instanceof Error
            ? cause.message
            : "Cannot open the canonical document.",
        cause,
      }),
  });
  if (parsed.isErr()) return Result.err(parsed.error);
  if (
    scheduler !== undefined &&
    scheduler.now() - started >= EDITOR_OPEN_FRAME_BUDGET_MS
  ) {
    const resumed = await resumeOpen(scheduler);
    if (resumed.isErr()) return Result.err(resumed.error);
  }
  return Result.ok({
    document: parsed.value,
    mintedParaIds: prepared.value.mintedParaIds,
  });
};

/** Documents an editor opened for itself, which no one else holds to write. */
const ownedDocuments = new WeakSet<object>();

/**
 * {@link openCanonicalDocx} for an editor that keeps the document it opens to
 * itself, so the first session it seeds may take the document without a copy.
 */
export const openOwnedCanonicalDocx = async (
  input: DocxInput,
  options: ParseOptions = {},
  scheduler = browserOpenScheduler(),
  checkBudget?: () => void,
): Promise<Result<CanonicalDocx, CanonicalDocxInputFailure>> => {
  // No one writes the document in place, so the save compares against the
  // parsed body itself rather than a copy of it.
  const opened = await openCanonical(input, options, {
    sourceBody: "itself",
    scheduler,
    checkBudget,
  });
  if (opened.isErr()) return opened;
  ownedDocuments.add(opened.value.document);
  return opened;
};

/**
 * Whether `document` is one an editor opened for itself and no session has
 * taken yet; asking takes it, so only the first session shares it.
 */
export const takeOwnedDocument = (document: object): boolean =>
  ownedDocuments.delete(document);

/**
 * Whether each story paragraph holds a paraId and no two paragraphs hold the
 * same one: the ids a canonical session addresses paragraphs by.
 */
export const holdsUniqueParagraphIds = (document: Document): boolean => {
  // A text box's paragraphs are addressed through the story drawing it.
  const paragraphs = documentStories(document).flatMap((story) =>
    paragraphsThroughTextBoxes(document, story),
  );
  if (paragraphs.some(({ paragraph }) => paragraph.paraId === undefined))
    return false;
  const ids = packageParagraphIds(document.package).map(idKey);
  return new Set(ids).size === ids.length;
};

/**
 * Whether no two revision records of the model carry one id: a tracked
 * change or property change names itself by its `info.id`, as the package's
 * `w:id`.
 */
const holdsUniqueRevisionIds = (document: Document): boolean => {
  const seen = new Set<number>();
  // Every occurrence counts, as the package census counts it: a record held
  // in two places is two records. Only the section view, which restates the
  // body's paragraphs, is left out, as the census leaves it out.
  const open = new Set<object>();
  const visit = (value: unknown): boolean => {
    if (typeof value !== "object" || value === null || open.has(value))
      return true;
    open.add(value);
    const unique = visitRecord(value);
    open.delete(value);
    return unique;
  };
  const visitRecord = (value: object): boolean => {
    if (value instanceof Map) return [...value.values()].every(visit);
    if (Array.isArray(value)) return value.every(visit);
    if (
      "info" in value &&
      typeof value.info === "object" &&
      value.info !== null &&
      "id" in value.info &&
      typeof value.info.id === "number" &&
      "author" in value.info &&
      typeof value.info.author === "string"
    ) {
      if (seen.has(value.info.id)) return false;
      seen.add(value.info.id);
    }
    return Object.values(value).every(visit);
  };
  return visit({
    ...document.package,
    document: { ...document.package.document, sections: undefined },
  });
};

/**
 * Whether a model already holds the ids a canonical session addresses its
 * paragraphs and revisions by, each once.
 */
export const holdsUniqueSeedIds = (document: Document): boolean =>
  holdsUniqueParagraphIds(document) && holdsUniqueRevisionIds(document);

/**
 * A host's document model, ready to seed a canonical session. A model whose
 * paragraphs and revisions already hold unique ids opens as it is. Any other is written to
 * its package and read back through {@link prepareCanonicalDocxInput}, so its
 * paragraphs get exactly the ids that package gets when it is opened as
 * bytes: one owner establishes ids for both entry points.
 */
export const prepareCanonicalDocumentInput = async (
  document: Document,
): Promise<
  | Err<Document, CanonicalDocxInputFailure>
  | Ok<Document, CanonicalDocxInputFailure>
> => {
  if (holdsUniqueSeedIds(document)) return Result.ok(document);
  const written = await Result.tryPromise({
    try: async () => {
      const { createDocx } = await import("./rezip");
      return createDocx(document);
    },
    catch: (cause) =>
      new CanonicalDocxInputError({
        message:
          cause instanceof Error
            ? cause.message
            : "Cannot write the document to establish paragraph ids.",
        cause,
      }),
  });
  if (written.isErr()) return written;
  const prepared = await prepareCanonicalDocxInput(written.value);
  if (prepared.isErr()) return prepared;
  return Result.tryPromise({
    try: () =>
      parseDocx(prepared.value, {
        detectVariables: false,
        preloadFonts: false,
      }),
    catch: (cause) =>
      new CanonicalDocxInputError({
        message:
          cause instanceof Error
            ? cause.message
            : "Cannot read the document back with its paragraph ids.",
        cause,
      }),
  });
};
