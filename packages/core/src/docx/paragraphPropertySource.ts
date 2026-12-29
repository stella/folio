import { panic, TaggedError, type TaggedErrorClass } from "better-result";
import type {
  Fragment,
  Mark,
  Node as PMNode,
  NodeType,
} from "prosemirror-model";
import type { Transaction } from "prosemirror-state";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";
import {
  paragraphStatesItsFormatting,
  transferParagraphPropertySnapshot,
} from "@stll/docx-core/ops";

import {
  type ModeledParagraphFormattingEmission,
  modelParagraphFormattingEmission,
} from "../internal/paragraphFormattingSerialization";
import { recordDocumentBuilt } from "../layout-engine/layoutInstrumentation";
import type { Comment } from "../types/content";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  ParagraphFormatting,
  RunContent,
  TableCell,
} from "../types/document";
import { readModel, type ReadonlyDocument } from "../types/documentModel";
import { canonicalJson } from "../utils/canonicalJson";
import {
  copyHeaderFooterBaselineHandles,
  copyHeaderFooterPackageBaselines,
} from "./headerFooterVerbatim";
import { copyNormalizedSourceParts } from "./normalizedSourceParts";
import { parseParagraphProperties } from "./paragraphProperties";
import { visitDocxParagraphs } from "./paragraphTraversal";
import { isProtectedDocument, protectDocument } from "./protectedDocument";
import {
  copyPositionalParagraphId,
  copyProsePositionalParagraphId,
  linkProsePositionalParagraphId,
} from "./unnamedParagraphIds";
import { parseXmlDocument } from "./xmlParser";

/**
 * Paragraphs whose facts a reader has kept, as a converted block or a list
 * record keeps them. Every table read by `paragraphPropertySourceState` is
 * written through `KeptFacts` or `KeptFlags`, every handle a paragraph
 * carries through `keepHandle`, and its formatting here only by the
 * indentation projection; each of them refuses a kept paragraph, so it reads
 * the facts it was kept with. A writer that has to change one makes a new
 * paragraph instead (`carryParagraphPropertySource`).
 */
const sealedFacts = new WeakSet<object>();

const refuseFactChange = (what: string): void => {
  panic(`A paragraph fact (${what}) changed after a reader kept it.`);
};

/** Fix the facts of `paragraph`: a reader keeps them. */
export const sealParagraphFacts = (paragraph: Paragraph): void => {
  sealedFacts.add(paragraph);
};

/** A weak table whose writes refuse a sealed key. */
class KeptFacts<Key extends object, Value> {
  private readonly table = new WeakMap<Key, Value>();

  get(key: Key): Value | undefined {
    return this.table.get(key);
  }

  has(key: Key): boolean {
    return this.table.has(key);
  }

  set(key: Key, value: Value): void {
    if (this.table.has(key) && this.table.get(key) === value) return;
    if (sealedFacts.has(key)) refuseFactChange("table entry");
    this.table.set(key, value);
  }
}

/** A weak set whose writes refuse a sealed key. */
class KeptFlags<Key extends object> {
  private readonly flags = new WeakSet<Key>();

  has(key: Key): boolean {
    return this.flags.has(key);
  }

  add(key: Key): void {
    if (this.flags.has(key)) return;
    if (sealedFacts.has(key)) refuseFactChange("flag");
    this.flags.add(key);
  }
}

/** Set or remove (`undefined`) the handle a paragraph carries under `key`. */
const keepHandle = (
  paragraph: Paragraph,
  key: symbol,
  descriptor: PropertyDescriptor | undefined,
): void => {
  const current = Object.getOwnPropertyDescriptor(paragraph, key);
  if (descriptor === undefined) {
    if (current === undefined) return;
    if (sealedFacts.has(paragraph))
      refuseFactChange(`handle removal ${String(key.description)}`);
    Reflect.deleteProperty(paragraph, key);
  } else {
    if (current !== undefined && current.value === descriptor.value) return;
    if (sealedFacts.has(paragraph))
      refuseFactChange(`handle ${String(key.description)}`);
    Object.defineProperty(paragraph, key, descriptor);
  }
};

// The private symbol makes a source factory-only at the type boundary. Keep it
// enumerable so sanctioned immutable object copies retain the exact fingerprint.
const paragraphPropertySourceEmissionFingerprint: unique symbol = Symbol(
  "paragraphPropertySourceEmissionFingerprint",
);

const paragraphPropertySourceIndentationBaseline: unique symbol = Symbol(
  "paragraphPropertySourceIndentationBaseline",
);
const INDENTATION_FIELDS = [
  "indentLeft",
  "indentRight",
  "indentFirstLine",
  "hangingIndent",
] as const;

type ParagraphPropertySource = Readonly<{
  xml: string;
  [paragraphPropertySourceEmissionFingerprint]: string;
  [paragraphPropertySourceIndentationBaseline]: Readonly<
    Pick<ParagraphFormatting, (typeof INDENTATION_FIELDS)[number]>
  >;
}>;

const paragraphPropertyCapture = Symbol("paragraphPropertyCapture");
const paragraphIndentationProjection = Symbol("paragraphIndentationProjection");

/** The room carries paragraph data, including explicit undefined fields.
 * Leave the editor's bindings on its own history and copy only paths to
 * those bindings. Other symbol keys still reach the batch validator. */
export function withoutParagraphBindings<T>(value: T): T;
export function withoutParagraphBindings(value: unknown): unknown {
  if (value === null || typeof value !== "object") return value;
  const descriptors = Object.getOwnPropertyDescriptors(value);
  let changed = false;
  for (const key of [
    paragraphPropertyCapture,
    paragraphIndentationProjection,
  ]) {
    if (Object.hasOwn(descriptors, key)) {
      Reflect.deleteProperty(descriptors, key);
      changed = true;
    }
  }
  for (const field of Object.values(descriptors)) {
    if (!("value" in field)) continue;
    const child: unknown = field.value;
    const copy = withoutParagraphBindings(child);
    if (!Object.is(copy, child)) {
      field.value = copy;
      changed = true;
    }
  }
  if (!changed) return value;
  const target: object = Array.isArray(value) ? [] : {};
  Reflect.setPrototypeOf(target, Reflect.getPrototypeOf(value));
  return Object.defineProperties(target, descriptors);
}
type IndentationFormatting = Pick<
  ParagraphFormatting,
  (typeof INDENTATION_FIELDS)[number]
>;
type ParagraphIndentationProjection = Readonly<{
  effective: Readonly<IndentationFormatting>;
  authored: Readonly<IndentationFormatting>;
}>;
const indentationProjections = new KeptFacts<
  object,
  ParagraphIndentationProjection
>();
// An explicit clear must not be overwritten when source captures follow a derivation.
const assignedIndentationProjections = new KeptFlags<Paragraph>();

const indentationProjectionFor = (paragraph: Paragraph) => {
  const handle: unknown = Object.getOwnPropertyDescriptor(
    paragraph,
    paragraphIndentationProjection,
  )?.value;
  return typeof handle === "object" && handle !== null
    ? indentationProjections.get(handle)
    : undefined;
};

type SameParagraphIndentationProjectionOptions = {
  left: Paragraph;
  right: Paragraph;
};

/** Fixed points retain both authored indentation and its effective baseline. */
export const sameParagraphIndentationProjection = ({
  left,
  right,
}: SameParagraphIndentationProjectionOptions): boolean => {
  const a = indentationProjectionFor(left);
  const b = indentationProjectionFor(right);
  if (a === undefined || b === undefined) return a === b;
  return INDENTATION_FIELDS.every(
    (key) =>
      a.effective[key] === b.effective[key] &&
      a.authored[key] === b.authored[key],
  );
};

type CopyParagraphIndentationProjectionOptions = {
  target: Paragraph;
  source: Paragraph;
};

/** Retain effective-value provenance without copying a durable source identity. */
export const copyParagraphIndentationProjection = ({
  target,
  source,
}: CopyParagraphIndentationProjectionOptions): void => {
  if (
    assignedIndentationProjections.has(target) ||
    Object.hasOwn(target, paragraphIndentationProjection)
  )
    return;
  const descriptor = Object.getOwnPropertyDescriptor(
    source,
    paragraphIndentationProjection,
  );
  if (descriptor && indentationProjectionFor(source)) {
    keepHandle(target, paragraphIndentationProjection, descriptor);
  }
};

/** History restores its captured authored/effective baseline before normalization. */
export const restoreParagraphIndentationProjection = ({
  target,
  source,
}: CopyParagraphIndentationProjectionOptions): void => {
  // Read before writing: the source may be the target.
  const descriptor =
    indentationProjectionFor(source) === undefined
      ? undefined
      : Object.getOwnPropertyDescriptor(source, paragraphIndentationProjection);
  keepHandle(target, paragraphIndentationProjection, descriptor);
  assignedIndentationProjections.add(target);
};

const indentationFields = (
  formatting: ParagraphFormatting | undefined,
): IndentationFormatting => ({
  indentLeft: formatting?.indentLeft,
  indentRight: formatting?.indentRight,
  indentFirstLine: formatting?.indentFirstLine,
  hangingIndent: formatting?.hangingIndent,
});

type AssignParagraphIndentationProjectionOptions = {
  paragraph: Paragraph;
  authored: ParagraphFormatting | undefined;
  inherited: IndentationFormatting;
};

/** Keep the model's effective indentation without making inherited values authored. */
export const assignParagraphIndentationProjection = ({
  paragraph,
  authored,
  inherited,
}: AssignParagraphIndentationProjectionOptions): void => {
  assignedIndentationProjections.add(paragraph);
  const effective = { ...inherited, ...indentationFields(authored) };
  // Absent authored fields inherit; explicit zero and false override.
  for (const key of INDENTATION_FIELDS) {
    if (authored?.[key] === undefined) {
      const value = inherited[key];
      if (value === undefined) Reflect.deleteProperty(effective, key);
      else Object.assign(effective, { [key]: value });
    }
  }
  if (
    authored?.indentFirstLine !== undefined &&
    authored.hangingIndent === undefined
  ) {
    Reflect.deleteProperty(effective, "hangingIndent");
  }
  if (sealedFacts.has(paragraph)) refuseFactChange("indentation formatting");
  paragraph.formatting = { ...authored, ...effective };
  if (Object.keys(paragraph.formatting).length === 0)
    delete paragraph.formatting;
  if (
    Object.values(effective).every((value) => value === undefined) ||
    (getParagraphPropertySource(paragraph) === undefined &&
      INDENTATION_FIELDS.every((key) => effective[key] === authored?.[key]))
  ) {
    keepHandle(paragraph, paragraphIndentationProjection, undefined);
    return;
  }
  const handle = Object.freeze({});
  indentationProjections.set(
    handle,
    Object.freeze({
      effective: Object.freeze(indentationFields(paragraph.formatting)),
      authored: Object.freeze(indentationFields(authored)),
    }),
  );
  keepHandle(paragraph, paragraphIndentationProjection, {
    value: handle,
    enumerable: true,
    configurable: true,
  });
};

type ParagraphPropertyCapture = Readonly<{
  source: ParagraphPropertySource;
  owner: Paragraph;
}>;
const paragraphPropertyCaptures = new KeptFacts<
  object,
  ParagraphPropertyCapture
>();
type ParagraphSourceRecordKind = "durable" | "capture-only";
const paragraphSourceRecordKinds = new KeptFacts<
  Paragraph,
  ParagraphSourceRecordKind
>();

// Opaque handles follow immutable model operations without giving copies a
// durable paragraph identity. JSON and structuredClone omit this private symbol.
const captureForParagraph = (
  paragraph: Paragraph,
): ParagraphPropertyCapture | undefined => {
  const handle: unknown = Object.getOwnPropertyDescriptor(
    paragraph,
    paragraphPropertyCapture,
  )?.value;
  if (!Object.hasOwn(paragraph, paragraphPropertyCapture))
    return paragraphPropertyCaptures.get(paragraph);
  return typeof handle === "object" && handle !== null
    ? paragraphPropertyCaptures.get(handle)
    : undefined;
};

const attachParagraphCapture = (
  paragraph: Paragraph,
  capture: ParagraphPropertyCapture,
): void => {
  const handle = Object.freeze({});
  paragraphPropertyCaptures.set(handle, capture);
  keepHandle(paragraph, paragraphPropertyCapture, {
    value: handle,
    enumerable: true,
    configurable: true,
  });
};

const paragraphFormattingEmissionFingerprint = (
  emission: ModeledParagraphFormattingEmission,
): string => canonicalJson(emission);

const ownedParagraphPropertySource = (
  paragraph: Paragraph,
  xml: string,
): ParagraphPropertySource => {
  return Object.freeze({
    xml,
    [paragraphPropertySourceIndentationBaseline]: Object.freeze({
      indentLeft: paragraph.formatting?.indentLeft,
      indentRight: paragraph.formatting?.indentRight,
      indentFirstLine: paragraph.formatting?.indentFirstLine,
      hangingIndent: paragraph.formatting?.hangingIndent,
    }),
    [paragraphPropertySourceEmissionFingerprint]:
      paragraphFormattingEmissionFingerprint(
        modelParagraphFormattingEmission(paragraph.formatting),
      ),
  } satisfies ParagraphPropertySource);
};

const proseParagraphSourceOwners = new WeakMap<PMNode, Paragraph>();
const paragraphPropertySourceCandidates = new KeptFacts<Paragraph, Paragraph>();
const paragraphPropertySourceTransferIds = new KeptFacts<Paragraph, string>();
const paragraphPropertySourceTokens = new KeptFacts<Paragraph, string>();
const documentParagraphPropertySourceBindingBrand = Symbol(
  "documentParagraphPropertySourceBinding",
);
// Enumerable symbols follow ordinary immutable `{ ...document }` derivations,
// while JSON and other string-key serialization cannot expose the contract.
// `structuredClone` deliberately drops symbols, so the one sanctioned deep
// clone path transfers this value explicitly below.
const documentParagraphPropertySourceBinding = Symbol(
  "paragraphPropertySourceBinding",
);

type DocumentParagraphPropertySourceBinding = Readonly<{
  [documentParagraphPropertySourceBindingBrand]: true;
  contract: string;
  sourceOwners: ReadonlySet<Paragraph>;
  sources: ReadonlyMap<string, Paragraph>;
}>;

export const PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR = "_docxParagraphSourceToken";
/**
 * Where a paragraph-mark join takes the source attributes from: the next
 * paragraph, whose mark stays. The joins then record the source transfer.
 * Built on call, so a bundle without joins does not carry it.
 */
export const paragraphSourceJoinRules = (): Readonly<
  Record<typeof PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR, "next">
> => ({
  [PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR]: "next",
});
export const PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR =
  "_docxParagraphSourceContract";
/** Durable identity nested inside opaque collapsed-cell ProseMirror attrs; stripped on restore. */
export const TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR =
  "_docxParagraphSourceBinding";

const PARAGRAPH_SOURCE_TOKEN_VERSION = "folio-ppr-v1";
const PARAGRAPH_SOURCE_TOKEN_PREFIX = "p1d";
const SHA256_HEX = /^[0-9a-f]{64}$/;
const SOURCE_TOKEN = /^p1d:([0-9a-f]{32}):(0|[1-9a-z][0-9a-z]*)$/;

export const PARAGRAPH_PROPERTY_SOURCE_VALIDATION_CODES = [
  "contract_mismatch",
  "duplicate_token",
  "invalid_token",
  "unknown_token",
] as const;

export type ParagraphPropertySourceValidationCode =
  (typeof PARAGRAPH_PROPERTY_SOURCE_VALIDATION_CODES)[number];

export const TABLE_CELL_PARAGRAPH_SOURCE_PAYLOAD_ERROR_CLASSIFICATIONS = [
  "complexity_limit",
  "cyclic_or_aliased_graph",
  "depth_limit",
  "expected_array",
  "expected_block",
  "expected_cell",
  "expected_inline_content",
  "expected_paragraph",
  "expected_record",
  "expected_row",
  "invalid_binding",
  "invalid_block_type",
  "invalid_cell_type",
  "invalid_graph_value",
  "invalid_inline_content_type",
  "invalid_paragraph_type",
  "invalid_row_type",
  "malformed_source_token",
] as const;

export type TableCellParagraphSourcePayloadErrorClassification =
  (typeof TABLE_CELL_PARAGRAPH_SOURCE_PAYLOAD_ERROR_CLASSIFICATIONS)[number];

const ParagraphPropertySourceValidationErrorBase: TaggedErrorClass<"ParagraphPropertySourceValidationError"> =
  TaggedError("ParagraphPropertySourceValidationError");

export class ParagraphPropertySourceValidationError extends ParagraphPropertySourceValidationErrorBase<{
  code: ParagraphPropertySourceValidationCode;
  classification?: TableCellParagraphSourcePayloadErrorClassification;
  message: string;
  path?: string;
}> {}

const contractForDigest = (sourceDigest: string): string => {
  if (!SHA256_HEX.test(sourceDigest)) {
    panic("Paragraph-property source digest must be lowercase SHA-256 hex");
  }
  return `${PARAGRAPH_SOURCE_TOKEN_VERSION}:${sourceDigest}`;
};

const fingerprintFromContract = (contract: string): string | null => {
  const prefix = `${PARAGRAPH_SOURCE_TOKEN_VERSION}:`;
  const digest = contract.startsWith(prefix)
    ? contract.slice(prefix.length)
    : "";
  return SHA256_HEX.test(digest) ? digest.slice(0, 32) : null;
};

const tokenForOrdinal = (contract: string, ordinal: number): string => {
  const fingerprint = fingerprintFromContract(contract);
  if (!fingerprint) {
    panic(
      "Cannot mint a paragraph-property token for an invalid source contract",
    );
  }
  return `${PARAGRAPH_SOURCE_TOKEN_PREFIX}:${fingerprint}:${ordinal.toString(36)}`;
};

const isDocumentParagraphPropertySourceBinding = (
  value: unknown,
): value is DocumentParagraphPropertySourceBinding =>
  typeof value === "object" &&
  value !== null &&
  documentParagraphPropertySourceBindingBrand in value &&
  value[documentParagraphPropertySourceBindingBrand] === true &&
  "contract" in value &&
  typeof value.contract === "string" &&
  "sourceOwners" in value &&
  value.sourceOwners instanceof Set &&
  "sources" in value &&
  value.sources instanceof Map;

const setDocumentParagraphPropertySourceBinding = (
  document: Document,
  binding: DocumentParagraphPropertySourceBinding,
): void => {
  if (!fingerprintFromContract(binding.contract)) {
    panic("Cannot attach an invalid paragraph-property source contract");
  }
  const existing: unknown = Object.hasOwn(
    document,
    documentParagraphPropertySourceBinding,
  )
    ? Reflect.get(document, documentParagraphPropertySourceBinding)
    : undefined;
  if (existing === binding) {
    return;
  }
  if (
    !Reflect.defineProperty(document, documentParagraphPropertySourceBinding, {
      enumerable: true,
      value: binding,
    })
  ) {
    panic(
      "Cannot attach the paragraph-property source contract to the document",
    );
  }
};

export const isParagraphPropertySourceToken = (
  token: unknown,
): token is string => typeof token === "string" && SOURCE_TOKEN.test(token);

/** True only for a body-story token derived from the exact source contract. */
export const paragraphPropertySourceTokenMatchesContract = (
  token: unknown,
  contract: string,
): token is string => {
  if (!isParagraphPropertySourceToken(token)) {
    return false;
  }
  const match = SOURCE_TOKEN.exec(token);
  const fingerprint = fingerprintFromContract(contract);
  return match !== null && fingerprint !== null && match[1] === fingerprint;
};

/** Visit the v1 provenance scope in canonical OOXML body-story order. */
export const visitDocumentStoryParagraphs = (
  content: Document["package"]["document"]["content"],
  visit: (paragraph: Paragraph) => void,
): void => {
  visitDocxParagraphs({ documentBody: { content } }, visit);
};

export const assignParagraphPropertySource = (
  paragraph: Paragraph,
  xml: string,
): void => {
  attachParagraphCapture(paragraph, {
    source: ownedParagraphPropertySource(paragraph, xml),
    owner: paragraph,
  });
};

export const getParagraphPropertySource = (
  paragraph: Paragraph,
): ParagraphPropertySource | undefined =>
  captureForParagraph(paragraph)?.source;

const directFormattingBySource = new WeakMap<
  ParagraphPropertySource,
  { formatting: ParagraphFormatting | undefined }
>();

/** The authored indentation the paragraph's baseline reads its values as. */
const formattingWithBaselineIndentation = (
  paragraph: Paragraph,
): ParagraphFormatting | undefined => {
  const source = getParagraphPropertySource(paragraph);
  const projection = indentationProjectionFor(paragraph);
  if (source === undefined && projection === undefined)
    return paragraph.formatting;
  let direct =
    source === undefined ? undefined : directFormattingBySource.get(source);
  if (source !== undefined && direct === undefined) {
    direct = {
      formatting: parseParagraphProperties(parseXmlDocument(source.xml), null),
    };
    directFormattingBySource.set(source, direct);
  }
  const result = { ...paragraph.formatting };
  const baseline =
    projection?.effective ??
    source?.[paragraphPropertySourceIndentationBaseline];
  if (baseline === undefined) return paragraph.formatting;
  const authored = projection?.authored ?? direct?.formatting;
  const firstLineChanged =
    paragraph.formatting?.indentFirstLine !== baseline.indentFirstLine ||
    paragraph.formatting?.hangingIndent !== baseline.hangingIndent;
  for (const key of INDENTATION_FIELDS) {
    if (
      (key === "indentFirstLine" || key === "hangingIndent") &&
      firstLineChanged
    )
      continue;
    if (paragraph.formatting?.[key] !== baseline[key]) continue;
    Reflect.deleteProperty(result, key);
    const value = authored?.[key];
    if (value !== undefined) Object.assign(result, { [key]: value });
  }
  return Object.keys(result).length === 0 ? undefined : result;
};

/**
 * Read authored indentation while preserving edits to the parsed effective
 * values. Formatting registered as stated, as a rejected property change
 * restores it, is authored as it stands: an indentation baseline projected
 * before no longer describes it, even where a value coincides.
 */
export const paragraphFormattingWithAuthoredIndentation = (
  paragraph: Paragraph,
): ParagraphFormatting | undefined =>
  paragraphStatesItsFormatting(paragraph)
    ? paragraph.formatting
    : formattingWithBaselineIndentation(paragraph);

/** Equal effective values must not replay a capture that lacks newly authored indentation. */
export const paragraphPropertySourceMatchesAuthoredIndentation = (
  paragraph: Paragraph,
): boolean => {
  const source = getParagraphPropertySource(paragraph);
  if (source === undefined) return true;
  const authored = paragraphFormattingWithAuthoredIndentation(paragraph);
  const original = directFormattingBySource.get(source)?.formatting;
  const indentationEmission = (formatting: ParagraphFormatting | undefined) => {
    const indentation: ParagraphFormatting = {};
    for (const key of INDENTATION_FIELDS) {
      const value = formatting?.[key];
      if (value !== undefined) Object.assign(indentation, { [key]: value });
    }
    return modelParagraphFormattingEmission(indentation);
  };
  return (
    canonicalJson(indentationEmission(authored)) ===
    canonicalJson(indentationEmission(original))
  );
};

export const paragraphPropertySourceMatchesEmission = (
  source: ParagraphPropertySource,
  emission: ModeledParagraphFormattingEmission,
): boolean =>
  source[paragraphPropertySourceEmissionFingerprint] ===
  paragraphFormattingEmissionFingerprint(emission);

/** Copy the captured `w:pPr` without claiming the source paragraph's durable identity. */
export const copyParagraphPropertyCapture = (
  target: Paragraph,
  source: Paragraph,
): void => {
  copyParagraphIndentationProjection({ target, source });
  const capture = captureForParagraph(source);
  if (capture) {
    // The handle names the capture: share it rather than mint an equal one.
    const handle = Object.getOwnPropertyDescriptor(
      source,
      paragraphPropertyCapture,
    );
    if (handle !== undefined)
      keepHandle(target, paragraphPropertyCapture, handle);
    else if (captureForParagraph(target) !== capture)
      attachParagraphCapture(target, capture);
  }
  const kind =
    paragraphPropertySourceTokens.has(source) ||
    paragraphSourceRecordKinds.get(source) === "durable"
      ? "durable"
      : "capture-only";
  if (!paragraphSourceRecordKinds.has(target))
    paragraphSourceRecordKinds.set(target, kind);
};

const copyParagraphCaptureForTransport = (
  target: Paragraph,
  source: Paragraph,
): void => {
  // Transport graphs contain string keys only; keep this in-memory capture
  // off the wire while the explicit token carries its durable identity.
  const capture = captureForParagraph(source);
  if (capture) paragraphPropertyCaptures.set(target, capture);
};

export const copyParagraphPropertySource = (
  target: Paragraph,
  source: Paragraph,
): void => {
  copyParagraphPropertyCapture(target, source);
  copyPositionalParagraphId(target, source);
  const transferId = paragraphPropertySourceTransferIds.get(source);
  if (transferId) {
    paragraphPropertySourceTransferIds.set(target, transferId);
  }
  const candidate = paragraphPropertySourceCandidates.get(source);
  if (candidate) {
    paragraphPropertySourceCandidates.set(target, candidate);
  }
  const token = paragraphPropertySourceTokens.get(source);
  if (token) {
    paragraphPropertySourceTokens.set(target, token);
  }
};

/**
 * A new paragraph with the fields and every kept fact of `paragraph`, which
 * no reader has kept yet.
 */
const reopenParagraph = (paragraph: Paragraph): Paragraph => {
  // The spread carries the capture and indentation handles.
  const copy: Paragraph = { ...paragraph };
  const token = paragraphPropertySourceTokens.get(paragraph);
  if (token !== undefined) paragraphPropertySourceTokens.set(copy, token);
  const candidate = paragraphPropertySourceCandidates.get(paragraph);
  if (candidate !== undefined)
    paragraphPropertySourceCandidates.set(copy, candidate);
  const transferId = paragraphPropertySourceTransferIds.get(paragraph);
  if (transferId !== undefined)
    paragraphPropertySourceTransferIds.set(copy, transferId);
  const kind = paragraphSourceRecordKinds.get(paragraph);
  if (kind !== undefined) paragraphSourceRecordKinds.set(copy, kind);
  const capture = paragraphPropertyCaptures.get(paragraph);
  if (capture !== undefined) paragraphPropertyCaptures.set(copy, capture);
  if (assignedIndentationProjections.has(paragraph))
    assignedIndentationProjections.add(copy);
  const payload = decodedTableCellParagraphSourcePayloads.get(paragraph);
  if (payload !== undefined)
    decodedTableCellParagraphSourcePayloads.set(copy, payload);
  // The copy states what its original states: a property change it records
  // later records those properties, never the effective values over them.
  transferParagraphPropertySnapshot({ source: paragraph, target: copy });
  return copy;
};

const sameFacts = (left: Paragraph, right: Paragraph): boolean => {
  const a = paragraphPropertySourceState(left);
  const b = paragraphPropertySourceState(right);
  return a.length === b.length && a.every((fact, index) => fact === b[index]);
};

type CarryFactsOptions = {
  target: Paragraph;
  source: Paragraph;
  indentation: "derive" | "restore";
  /** Copy the facts of `source` a paragraph takes. */
  copy: (paragraph: Paragraph) => void;
};

/** `target` with what `copy` gives it, on a new paragraph where a reader kept it. */
const withCarriedFacts = ({
  target,
  source,
  indentation,
  copy,
}: CarryFactsOptions): Paragraph => {
  const carry = (paragraph: Paragraph): void => {
    copy(paragraph);
    if (indentation === "restore")
      restoreParagraphIndentationProjection({ target: paragraph, source });
  };
  if (!sealedFacts.has(target)) {
    carry(target);
    return target;
  }
  const reopened = reopenParagraph(target);
  carry(reopened);
  return sameFacts(reopened, target) ? target : reopened;
};

type CarryParagraphPropertySourceOptions = {
  target: Paragraph;
  source: Paragraph;
  /** Also give `target` the indentation projection `source` held, as history restores it. */
  indentation?: "derive" | "restore";
};

/**
 * `target` with the facts of `source` copied onto it, as
 * `copyParagraphPropertySource` copies them. A paragraph a reader has kept
 * keeps its facts, so when the copy would change one of them the result is a
 * new paragraph carrying the change, and the caller puts it in `target`'s
 * place; otherwise it is `target`.
 */
export const carryParagraphPropertySource = ({
  target,
  source,
  indentation = "derive",
}: CarryParagraphPropertySourceOptions): Paragraph =>
  withCarriedFacts({
    target,
    source,
    indentation,
    copy: (paragraph) => copyParagraphPropertySource(paragraph, source),
  });

/**
 * {@link carryParagraphPropertySource} for a paragraph derived from `source`,
 * as a split's new half: it reads its properties from the same source, and
 * takes neither the durable token nor the transfer identity that name
 * `source` alone.
 */
export const deriveParagraphPropertySource = ({
  target,
  source,
  indentation = "derive",
}: CarryParagraphPropertySourceOptions): Paragraph =>
  withCarriedFacts({
    target,
    source,
    indentation,
    copy: (paragraph) => {
      if (!paragraphSourceRecordKinds.has(paragraph))
        paragraphSourceRecordKinds.set(paragraph, "capture-only");
      copyParagraphPropertyCapture(paragraph, source);
    },
  });

/** Bind parsed body paragraphs to one exact source package. */
export const assignDocumentParagraphPropertySourceContract = (
  document: Document,
  sourceDigest: string,
): void => {
  const contract = contractForDigest(sourceDigest);
  const sources = new Map<string, Paragraph>();
  let ordinal = 0;
  // The traversal is part of the v1 durable identity contract. Any ordering
  // change requires a token-version bump and collaboration reseed.
  visitDocumentStoryParagraphs(
    document.package.document.content,
    (paragraph) => {
      const token = tokenForOrdinal(contract, ordinal);
      paragraphPropertySourceTokens.set(paragraph, token);
      paragraphSourceRecordKinds.set(paragraph, "durable");
      sources.set(token, paragraph);
      ordinal += 1;
    },
  );
  setDocumentParagraphPropertySourceBinding(
    document,
    Object.freeze({
      [documentParagraphPropertySourceBindingBrand]: true,
      contract,
      sourceOwners: new Set(sources.values()),
      sources,
    } satisfies DocumentParagraphPropertySourceBinding),
  );
};

const getDocumentParagraphPropertySourceBinding = (
  document: Document,
): DocumentParagraphPropertySourceBinding | undefined => {
  if (!Object.hasOwn(document, documentParagraphPropertySourceBinding)) {
    return undefined;
  }
  const binding: unknown = Reflect.get(
    document,
    documentParagraphPropertySourceBinding,
  );
  if (
    !isDocumentParagraphPropertySourceBinding(binding) ||
    !fingerprintFromContract(binding.contract)
  ) {
    panic("The document carries an invalid paragraph-property source contract");
  }
  return binding;
};

export const getDocumentParagraphPropertySourceContract = (
  document: Document,
): string | undefined =>
  getDocumentParagraphPropertySourceBinding(document)?.contract;

export const copyDocumentParagraphPropertySources = (
  document: Document,
): Map<string, Paragraph> | undefined => {
  const sources = getDocumentParagraphPropertySourceBinding(document)?.sources;
  return sources ? new Map(sources) : undefined;
};

export const paragraphPropertySourceBelongsToDocument = (
  paragraph: Paragraph,
  document: Document,
): boolean => {
  const owner = captureForParagraph(paragraph)?.owner;
  const binding = getDocumentParagraphPropertySourceBinding(document);
  return (
    owner !== undefined &&
    binding !== undefined &&
    binding.sourceOwners.has(owner)
  );
};

export const getProseDocumentParagraphPropertySourceContract = (
  document: PMNode,
): string | null => {
  const contract = document.attrs[PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR];
  return typeof contract === "string" && fingerprintFromContract(contract)
    ? contract
    : null;
};

export const getProseParagraphPropertySourceToken = (
  paragraph: PMNode,
): unknown => paragraph.attrs[PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR];

export const copyDocumentParagraphPropertySourceContract = (
  target: Document,
  source: Document,
): void => {
  const binding = getDocumentParagraphPropertySourceBinding(source);
  if (binding) {
    setDocumentParagraphPropertySourceBinding(target, binding);
  }
};

/**
 * Every fact this module keeps for a paragraph outside its fields, by
 * identity. A conversion of the paragraph may read any of them, so a
 * converted paragraph is reused only while they are the ones it was
 * converted with.
 */
export const paragraphPropertySourceState = (
  paragraph: Paragraph,
): readonly unknown[] => [
  paragraphPropertySourceTokens.get(paragraph),
  paragraphPropertySourceCandidates.get(paragraph),
  paragraphPropertySourceTransferIds.get(paragraph),
  paragraphSourceRecordKinds.get(paragraph),
  // Captures and indentation projections are kept by a handle the paragraph
  // carries, replaced in place when a projection is restored or assigned.
  captureForParagraph(paragraph),
  indentationProjectionFor(paragraph),
  assignedIndentationProjections.has(paragraph),
  decodedTableCellParagraphSourcePayloads.get(paragraph),
];

export const getParagraphPropertySourceToken = (
  paragraph: Paragraph,
): string | undefined => paragraphPropertySourceTokens.get(paragraph);

type ParagraphSourceIdentity =
  | { type: "durable"; token: string }
  | { type: "capture-only" }
  | { type: "authored" }
  | { type: "missing-token" }
  | { type: "invalid" };

/** Byte captures can follow derivations; only explicit copies carry durable tokens. */
export const inspectParagraphSourceIdentity = (
  paragraph: Paragraph,
  document: Document,
): ParagraphSourceIdentity => {
  const binding = getDocumentParagraphPropertySourceBinding(document);
  if (!binding) return { type: "invalid" };
  const capture = captureForParagraph(paragraph);
  if (Object.hasOwn(paragraph, paragraphPropertyCapture) && !capture)
    return { type: "invalid" };
  const token = getParagraphPropertySourceToken(paragraph);
  if (token !== undefined) {
    if (capture && !binding.sourceOwners.has(capture.owner))
      return { type: "invalid" };
    return { type: "durable", token };
  }
  const kind = paragraphSourceRecordKinds.get(paragraph);
  if (kind === "durable" || binding.sourceOwners.has(paragraph))
    return { type: "missing-token" };
  if (!capture) return { type: "authored" };
  if (kind === "capture-only" || binding.sourceOwners.has(capture.owner))
    return { type: "capture-only" };
  return { type: "invalid" };
};

type ParagraphCloneOverrides = Omit<Partial<Paragraph>, "type">;

/** Clone a paragraph while deliberately retaining its parsed `w:pPr` owner. */
export const cloneParagraphWithPropertySource = (
  paragraph: Paragraph,
  overrides: ParagraphCloneOverrides,
): Paragraph => {
  const cloned: Paragraph = { ...paragraph, ...overrides };
  copyParagraphPropertySource(cloned, paragraph);
  transferParagraphPropertySnapshot({ source: paragraph, target: cloned });
  return cloned;
};

/** Clone a paragraph whose formatting provenance is deliberately no longer applicable. */
export const cloneParagraphWithoutPropertySource = (
  paragraph: Paragraph,
  overrides: ParagraphCloneOverrides,
): Paragraph => {
  const cloned = { ...paragraph, ...overrides };
  keepHandle(cloned, paragraphPropertyCapture, undefined);
  keepHandle(cloned, paragraphIndentationProjection, undefined);
  return cloned;
};

/**
 * `paragraph`, or a copy whose indentation baseline is the indentation it
 * states, when its formatting is registered as stated and the baseline it
 * carries reads that formatting otherwise. The registration names this
 * paragraph object only; the copy keeps stating its formatting through any
 * later edit.
 */
export const withStatedIndentationBaseline = (
  paragraph: Paragraph,
): Paragraph => {
  if (
    !paragraphStatesItsFormatting(paragraph) ||
    canonicalJson(formattingWithBaselineIndentation(paragraph)) ===
      canonicalJson(paragraph.formatting)
  )
    return paragraph;
  const rebased = cloneParagraphWithPropertySource(paragraph, {});
  assignParagraphIndentationProjection({
    paragraph: rebased,
    authored: paragraph.formatting,
    inherited: {},
  });
  return rebased;
};

const paragraphsIn = (document: Document): Paragraph[] => {
  const paragraphs: Paragraph[] = [];
  visitDocxParagraphs(
    {
      documentBody: document.package.document,
      headers: document.package.headers,
      footers: document.package.footers,
      footnotes: document.package.footnotes,
      endnotes: document.package.endnotes,
    },
    (paragraph) => paragraphs.push(paragraph),
  );
  return paragraphs;
};

/**
 * Deep-clone a document and transfer each private paragraph capture across the
 * exact graph clone. `structuredClone` preserves graph topology, so any count
 * mismatch is an internal invariant failure rather than a position heuristic.
 */
export const cloneDocumentWithParagraphPropertySources = (
  model: ReadonlyDocument,
): Document => {
  recordDocumentBuilt("copy");
  const document = readModel(model);
  const cloned = structuredClone(document);
  if (isProtectedDocument(model)) protectDocument(cloned);
  const sources = paragraphsIn(document);
  const targets = paragraphsIn(cloned);
  if (sources.length !== targets.length) {
    panic("The cloned document changed paragraph graph ownership.");
  }
  for (const [index, source] of sources.entries()) {
    const target = targets.at(index);
    if (!target) {
      panic("The cloned document lost a paragraph owner.");
    }
    copyParagraphPropertySource(target, source);
  }
  copyDocumentParagraphPropertySourceContract(cloned, document);
  copyHeaderFooterBaselineHandles(cloned, document);
  copyHeaderFooterPackageBaselines(cloned, document);
  copyNormalizedSourceParts(cloned, document);
  return cloned;
};

/**
 * Deep-clone a document's comments, keeping each comment paragraph's parsed
 * `w:pPr` owner, for a holder that writes its own comment list.
 */
export const cloneCommentsWithParagraphPropertySources = (
  comments: ReadonlyDocument["package"]["document"]["comments"],
): Comment[] => {
  const source = readModel({
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: { content: [], ...(comments && { comments }) },
    },
  }).package.document.comments;
  if (!source) return [];
  const cloned = structuredClone(source);
  const holder = (list: Comment[]): Document => ({
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: { content: [], comments: list },
    },
  });
  const sources = paragraphsIn(holder(source));
  const targets = paragraphsIn(holder(cloned));
  if (sources.length !== targets.length) {
    panic("The cloned comments changed paragraph graph ownership.");
  }
  for (const [index, paragraph] of sources.entries()) {
    const target = targets.at(index);
    if (!target) {
      panic("The cloned comments lost a paragraph owner.");
    }
    copyParagraphPropertySource(target, paragraph);
  }
  return cloned;
};

const isParagraphObject = (value: object): value is Paragraph =>
  "type" in value && value.type === "paragraph";

/**
 * Carry the parse facts this module keeps by identity for `source`, a
 * paragraph, over to `target`, an object rebuilt from it with the same
 * content: for an adapter that rebuilds a host's objects without copying
 * them, as unwrapping a framework's proxies does. A document's own facts are
 * own properties, which a rebuild that keeps the property descriptors keeps.
 */
export const carryParseFacts = (target: object, source: object): void => {
  if (isParagraphObject(source) && isParagraphObject(target)) {
    copyParagraphPropertySource(target, source);
  }
};

const paragraphsInTableCells = (cells: readonly TableCell[]): Paragraph[] => {
  const paragraphs: Paragraph[] = [];
  for (const cell of cells) {
    visitDocxParagraphs(
      { documentBody: { content: cell.content } },
      (paragraph) => paragraphs.push(paragraph),
    );
  }
  return paragraphs;
};

export type TableCellParagraphPropertySourceBinding =
  Readonly<{ type: "authored" }> | Readonly<{ token: string; type: "source" }>;

type TableCellParagraphPropertySourceBindingInspection =
  | { status: "absent" }
  | { binding: Readonly<{ type: "authored" }>; status: "authored" }
  | { binding: Readonly<{ token: string; type: "source" }>; status: "source" }
  | { status: "invalid" };

const isPropertySourceBindingRecord = (
  value: unknown,
): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const inspectTableCellParagraphPropertySourceBinding = (
  paragraph: Paragraph,
): TableCellParagraphPropertySourceBindingInspection => {
  if (!Object.hasOwn(paragraph, TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR)) {
    return { status: "absent" };
  }
  const value: unknown = Reflect.get(
    paragraph,
    TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR,
  );
  if (!isPropertySourceBindingRecord(value)) {
    return { status: "invalid" };
  }
  const keys = Reflect.ownKeys(value);
  if (
    keys.length === 1 &&
    keys[0] === "type" &&
    Object.hasOwn(value, "type") &&
    value["type"] === "authored"
  ) {
    return { binding: { type: "authored" }, status: "authored" };
  }
  if (
    keys.length === 2 &&
    keys.includes("type") &&
    keys.includes("token") &&
    Object.hasOwn(value, "type") &&
    value["type"] === "source" &&
    Object.hasOwn(value, "token") &&
    typeof value["token"] === "string"
  ) {
    return {
      binding: { token: value["token"], type: "source" },
      status: "source",
    };
  }
  return { status: "invalid" };
};

const TABLE_CELL_PARAGRAPH_SOURCE_MAX_DEPTH = 128;
const TABLE_CELL_PARAGRAPH_SOURCE_MAX_VALUES = 100_000;
const ARRAY_INDEX = /^(?:0|[1-9][0-9]*)$/;

const tableCellParagraphSourcePayloadMessages = {
  complexity_limit:
    "The hidden table-cell payload exceeds its complexity limit.",
  cyclic_or_aliased_graph:
    "The hidden table-cell payload contains a cyclic or aliased graph.",
  depth_limit: "The hidden table-cell payload exceeds its nesting limit.",
  expected_array: "The hidden table-cell payload field must be an array.",
  expected_block: "The hidden table-cell payload contains a malformed block.",
  expected_cell: "The hidden table-cell payload contains a malformed cell.",
  expected_inline_content:
    "The hidden table-cell payload contains malformed inline content.",
  expected_paragraph:
    "The hidden table-cell payload contains a malformed paragraph.",
  expected_record: "The hidden table-cell payload contains a malformed object.",
  expected_row: "The hidden table-cell payload contains a malformed row.",
  invalid_binding:
    "A hidden table-cell paragraph has an invalid source binding.",
  invalid_block_type:
    "The hidden table-cell payload contains an unsupported block type.",
  invalid_cell_type:
    "The hidden table-cell payload contains an invalid cell type.",
  invalid_graph_value:
    "The hidden table-cell payload contains an invalid graph value.",
  invalid_inline_content_type:
    "The hidden table-cell payload contains an unsupported inline content type.",
  invalid_paragraph_type:
    "The hidden table-cell payload contains an invalid paragraph type.",
  invalid_row_type:
    "The hidden table-cell payload contains an invalid row type.",
  malformed_source_token:
    "A hidden table-cell paragraph has a malformed source token.",
} as const satisfies Record<
  TableCellParagraphSourcePayloadErrorClassification,
  string
>;
const tableCellParagraphSourceValidationErrors =
  new WeakSet<ParagraphPropertySourceValidationError>();

const invalidTableCellParagraphSourcePayload = (
  classification: TableCellParagraphSourcePayloadErrorClassification,
  path: string,
): never => {
  const error = new ParagraphPropertySourceValidationError({
    code: "invalid_token",
    classification,
    message: tableCellParagraphSourcePayloadMessages[classification],
    path,
  });
  tableCellParagraphSourceValidationErrors.add(error);
  throw error;
};

type TableCellParagraphSourceDecodeContext = {
  paragraphs: Array<{
    binding: TableCellParagraphPropertySourceBinding;
    paragraph: Paragraph;
    path: string;
  }>;
};

type TableCellParagraphSourceGraphContext = {
  objects: object[];
  seen: WeakSet<object>;
  values: number;
};

type TableCellBlockTraversal = "blockSdt" | "leaf" | "paragraph" | "table";

const tableCellBlockTraversalByType = {
  blockSdt: "blockSdt",
  blockCustomXml: "blockSdt",
  bookmarkEnd: "leaf",
  bookmarkStart: "leaf",
  commentRangeEnd: "leaf",
  commentRangeStart: "leaf",
  moveFromRangeEnd: "leaf",
  moveFromRangeStart: "leaf",
  moveToRangeEnd: "leaf",
  moveToRangeStart: "leaf",
  paragraph: "paragraph",
  preservedBlock: "leaf",
  table: "table",
} as const satisfies Record<BlockContent["type"], TableCellBlockTraversal>;

type TableCellParagraphContentTraversal =
  "children" | "complexField" | "content" | "leaf" | "run";

const tableCellParagraphContentTraversalByType = {
  inlineWrapper: "content",
  bookmarkEnd: "leaf",
  bookmarkStart: "leaf",
  commentRangeEnd: "leaf",
  commentRangeStart: "leaf",
  commentReference: "leaf",
  complexField: "complexField",
  deletion: "content",
  hyperlink: "children",
  inlineSdt: "content",
  insertion: "content",
  mathEquation: "leaf",
  moveFrom: "content",
  moveFromRangeEnd: "leaf",
  moveFromRangeStart: "leaf",
  moveTo: "content",
  moveToRangeEnd: "leaf",
  moveToRangeStart: "leaf",
  preservedInline: "leaf",
  run: "run",
  simpleField: "content",
} as const satisfies Record<
  ParagraphContent["type"],
  TableCellParagraphContentTraversal
>;

type TableCellRunContentTraversal = "leaf" | "shape";

const tableCellRunContentTraversalByType = {
  break: "leaf",
  drawing: "leaf",
  endnoteRef: "leaf",
  fieldChar: "leaf",
  footnoteRef: "leaf",
  instrText: "leaf",
  noBreakHyphen: "leaf",
  noteMarker: "leaf",
  preservedXml: "leaf",
  renderedPageBreak: "leaf",
  shape: "shape",
  softHyphen: "leaf",
  symbol: "leaf",
  tab: "leaf",
  text: "leaf",
} as const satisfies Record<RunContent["type"], TableCellRunContentTraversal>;

const isTableCellBlockContentType = (
  value: unknown,
): value is keyof typeof tableCellBlockTraversalByType =>
  typeof value === "string" &&
  Object.hasOwn(tableCellBlockTraversalByType, value);

const isTableCellParagraphContentType = (
  value: unknown,
): value is keyof typeof tableCellParagraphContentTraversalByType =>
  typeof value === "string" &&
  Object.hasOwn(tableCellParagraphContentTraversalByType, value);

const isTableCellRunContentType = (
  value: unknown,
): value is keyof typeof tableCellRunContentTraversalByType =>
  typeof value === "string" &&
  Object.hasOwn(tableCellRunContentTraversalByType, value);

const inspectTableCellParagraphSourceGraph = (
  value: unknown,
  path: string,
  depth: number,
  context: TableCellParagraphSourceGraphContext,
): void => {
  if (depth > TABLE_CELL_PARAGRAPH_SOURCE_MAX_DEPTH) {
    invalidTableCellParagraphSourcePayload("depth_limit", path);
  }
  context.values += 1;
  if (context.values > TABLE_CELL_PARAGRAPH_SOURCE_MAX_VALUES) {
    invalidTableCellParagraphSourcePayload("complexity_limit", path);
  }
  if (
    value === null ||
    value === undefined ||
    typeof value === "boolean" ||
    typeof value === "number" ||
    typeof value === "string"
  ) {
    return;
  }
  if (typeof value !== "object") {
    return invalidTableCellParagraphSourcePayload("invalid_graph_value", path);
  }
  if (context.seen.has(value)) {
    return invalidTableCellParagraphSourcePayload(
      "cyclic_or_aliased_graph",
      path,
    );
  }
  context.seen.add(value);
  context.objects.push(value);

  const prototype = Object.getPrototypeOf(value);
  if (
    !Array.isArray(value) &&
    prototype !== Object.prototype &&
    prototype !== null
  ) {
    return invalidTableCellParagraphSourcePayload("invalid_graph_value", path);
  }

  for (const key of Reflect.ownKeys(value)) {
    if (Array.isArray(value) && key === "length") {
      if (value.length > TABLE_CELL_PARAGRAPH_SOURCE_MAX_VALUES) {
        invalidTableCellParagraphSourcePayload("complexity_limit", path);
      }
      continue;
    }
    let childPath = `${path}.*`;
    if (Array.isArray(value)) {
      if (typeof key !== "string" || !ARRAY_INDEX.test(key)) {
        return invalidTableCellParagraphSourcePayload(
          "invalid_graph_value",
          `${path}[*]`,
        );
      }
      childPath = `${path}[${key}]`;
    }
    if (typeof key !== "string") {
      return invalidTableCellParagraphSourcePayload(
        "invalid_graph_value",
        childPath,
      );
    }
    const descriptor = Object.getOwnPropertyDescriptor(value, key);
    if (
      descriptor === undefined ||
      !descriptor.enumerable ||
      !("value" in descriptor)
    ) {
      return invalidTableCellParagraphSourcePayload(
        "invalid_graph_value",
        childPath,
      );
    }
    inspectTableCellParagraphSourceGraph(
      descriptor.value,
      childPath,
      depth + 1,
      context,
    );
  }
};

const tableCellParagraphSourceArray = (
  value: unknown,
  path: string,
): unknown[] => {
  if (!Array.isArray(value)) {
    return invalidTableCellParagraphSourcePayload("expected_array", path);
  }
  return value;
};

const tableCellParagraphSourceRecord = (
  value: unknown,
  path: string,
  classification: Extract<
    TableCellParagraphSourcePayloadErrorClassification,
    | "expected_block"
    | "expected_cell"
    | "expected_inline_content"
    | "expected_paragraph"
    | "expected_record"
    | "expected_row"
  >,
): PMNode["attrs"] => {
  if (!isPropertySourceBindingRecord(value)) {
    return invalidTableCellParagraphSourcePayload(classification, path);
  }
  return value;
};

const isDecodedTableCellParagraph = (value: unknown): value is Paragraph =>
  isPropertySourceBindingRecord(value) &&
  value["type"] === "paragraph" &&
  Array.isArray(value["content"]);

const isDecodedTableCell = (value: unknown): value is TableCell =>
  isPropertySourceBindingRecord(value) &&
  value["type"] === "tableCell" &&
  Array.isArray(value["content"]);

const visitDecodedTableCellRunContent = (
  value: unknown,
  path: string,
  context: TableCellParagraphSourceDecodeContext,
): void => {
  const content = tableCellParagraphSourceRecord(
    value,
    path,
    "expected_inline_content",
  );
  const contentType = content["type"];
  if (!isTableCellRunContentType(contentType)) {
    return invalidTableCellParagraphSourcePayload(
      "invalid_inline_content_type",
      path,
    );
  }
  const traversal = tableCellRunContentTraversalByType[contentType];
  switch (traversal) {
    case "shape": {
      const shapePath = `${path}.shape`;
      const shape = tableCellParagraphSourceRecord(
        content["shape"],
        shapePath,
        "expected_record",
      );
      const rawTextBody = shape["textBody"];
      if (rawTextBody === undefined || rawTextBody === null) {
        return;
      }
      const textBodyPath = `${shapePath}.textBody`;
      const textBody = tableCellParagraphSourceRecord(
        rawTextBody,
        textBodyPath,
        "expected_record",
      );
      const blocks = tableCellParagraphSourceArray(
        textBody["content"],
        `${textBodyPath}.content`,
      );
      for (const [index, block] of blocks.entries()) {
        visitDecodedTableCellBlock(
          block,
          `${textBodyPath}.content[${index}]`,
          context,
        );
      }
      return;
    }
    case "leaf":
      return;
    default: {
      const exhaustiveTraversal: never = traversal;
      return exhaustiveTraversal;
    }
  }
};

const visitDecodedTableCellRun = (
  run: Record<string, unknown>,
  path: string,
  context: TableCellParagraphSourceDecodeContext,
): void => {
  const content = tableCellParagraphSourceArray(
    run["content"],
    `${path}.content`,
  );
  for (const [index, item] of content.entries()) {
    visitDecodedTableCellRunContent(item, `${path}.content[${index}]`, context);
  }
};

const visitDecodedTableCellInlineContent = (
  value: unknown,
  path: string,
  context: TableCellParagraphSourceDecodeContext,
): void => {
  const content = tableCellParagraphSourceRecord(
    value,
    path,
    "expected_inline_content",
  );
  const contentType = content["type"];
  if (!isTableCellParagraphContentType(contentType)) {
    return invalidTableCellParagraphSourcePayload(
      "invalid_inline_content_type",
      path,
    );
  }
  const traversal = tableCellParagraphContentTraversalByType[contentType];
  switch (traversal) {
    case "run":
      visitDecodedTableCellRun(content, path, context);
      return;
    case "children": {
      const children = tableCellParagraphSourceArray(
        content["children"],
        `${path}.children`,
      );
      for (const [index, child] of children.entries()) {
        visitDecodedTableCellInlineContent(
          child,
          `${path}.children[${index}]`,
          context,
        );
      }
      return;
    }
    case "content": {
      const children = tableCellParagraphSourceArray(
        content["content"],
        `${path}.content`,
      );
      for (const [index, child] of children.entries()) {
        visitDecodedTableCellInlineContent(
          child,
          `${path}.content[${index}]`,
          context,
        );
      }
      return;
    }
    case "complexField": {
      for (const field of ["fieldCode", "fieldResult"] as const) {
        const runs = tableCellParagraphSourceArray(
          content[field],
          `${path}.${field}`,
        );
        for (const [index, runValue] of runs.entries()) {
          const runPath = `${path}.${field}[${index}]`;
          const run = tableCellParagraphSourceRecord(
            runValue,
            runPath,
            "expected_inline_content",
          );
          if (run["type"] !== "run") {
            return invalidTableCellParagraphSourcePayload(
              "invalid_inline_content_type",
              runPath,
            );
          }
          visitDecodedTableCellRun(run, runPath, context);
        }
      }
      return;
    }
    case "leaf":
      return;
    default: {
      const exhaustiveTraversal: never = traversal;
      return exhaustiveTraversal;
    }
  }
};

const visitDecodedTableCellParagraph = (
  paragraph: Record<string, unknown>,
  path: string,
  context: TableCellParagraphSourceDecodeContext,
): void => {
  if (paragraph["type"] !== "paragraph") {
    return invalidTableCellParagraphSourcePayload(
      "invalid_paragraph_type",
      path,
    );
  }
  if (!isDecodedTableCellParagraph(paragraph)) {
    return invalidTableCellParagraphSourcePayload("expected_paragraph", path);
  }
  const inspection = inspectTableCellParagraphPropertySourceBinding(paragraph);
  switch (inspection.status) {
    case "authored":
    case "source":
      if (
        inspection.status === "source" &&
        !isParagraphPropertySourceToken(inspection.binding.token)
      ) {
        invalidTableCellParagraphSourcePayload(
          "malformed_source_token",
          `${path}.${TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR}.token`,
        );
      }
      context.paragraphs.push({
        binding: inspection.binding,
        paragraph,
        path,
      });
      break;
    case "absent":
    case "invalid":
      return invalidTableCellParagraphSourcePayload(
        "invalid_binding",
        `${path}.${TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR}`,
      );
    default: {
      const exhaustiveInspection: never = inspection;
      return exhaustiveInspection;
    }
  }
  const content = tableCellParagraphSourceArray(
    paragraph.content,
    `${path}.content`,
  );
  for (const [index, item] of content.entries()) {
    visitDecodedTableCellInlineContent(
      item,
      `${path}.content[${index}]`,
      context,
    );
  }
};

const visitDecodedTableCell = (
  value: unknown,
  path: string,
  context: TableCellParagraphSourceDecodeContext,
): TableCell => {
  const cell = tableCellParagraphSourceRecord(value, path, "expected_cell");
  if (cell["type"] !== "tableCell") {
    return invalidTableCellParagraphSourcePayload("invalid_cell_type", path);
  }
  const content = tableCellParagraphSourceArray(
    cell["content"],
    `${path}.content`,
  );
  for (const [index, block] of content.entries()) {
    visitDecodedTableCellBlock(block, `${path}.content[${index}]`, context);
  }
  if (!isDecodedTableCell(cell)) {
    return invalidTableCellParagraphSourcePayload("expected_cell", path);
  }
  return cell;
};

const visitDecodedTableCellRow = (
  value: unknown,
  path: string,
  context: TableCellParagraphSourceDecodeContext,
): void => {
  const row = tableCellParagraphSourceRecord(value, path, "expected_row");
  if (row["type"] !== "tableRow") {
    return invalidTableCellParagraphSourcePayload("invalid_row_type", path);
  }
  const cells = tableCellParagraphSourceArray(row["cells"], `${path}.cells`);
  for (const [index, cell] of cells.entries()) {
    visitDecodedTableCell(cell, `${path}.cells[${index}]`, context);
  }
};

function visitDecodedTableCellBlock(
  value: unknown,
  path: string,
  context: TableCellParagraphSourceDecodeContext,
): void {
  const block = tableCellParagraphSourceRecord(value, path, "expected_block");
  const blockType = block["type"];
  if (!isTableCellBlockContentType(blockType)) {
    return invalidTableCellParagraphSourcePayload("invalid_block_type", path);
  }
  const traversal = tableCellBlockTraversalByType[blockType];
  switch (traversal) {
    case "paragraph":
      visitDecodedTableCellParagraph(block, path, context);
      return;
    case "table": {
      const rows = tableCellParagraphSourceArray(block["rows"], `${path}.rows`);
      for (const [index, row] of rows.entries()) {
        visitDecodedTableCellRow(row, `${path}.rows[${index}]`, context);
      }
      return;
    }
    case "blockSdt": {
      const content = tableCellParagraphSourceArray(
        block["content"],
        `${path}.content`,
      );
      for (const [index, child] of content.entries()) {
        visitDecodedTableCellBlock(child, `${path}.content[${index}]`, context);
      }
      return;
    }
    case "leaf":
      visitDecodedTableCellLeafBlock(block, blockType, path);
      return;
    default: {
      const exhaustiveTraversal: never = traversal;
      return exhaustiveTraversal;
    }
  }
}

type TableCellLeafBlockType = {
  [
    Type in keyof typeof tableCellBlockTraversalByType
  ]: (typeof tableCellBlockTraversalByType)[Type] extends "leaf" ? Type : never;
}[keyof typeof tableCellBlockTraversalByType];

/**
 * The fields each leaf block needs before the serializer can write it. A
 * payload is untrusted: a marker short of one is refused here, not met by
 * the writer.
 */
const TABLE_CELL_LEAF_BLOCK_FIELDS = {
  bookmarkStart: { id: "number", name: "string" },
  bookmarkEnd: { id: "number" },
  commentRangeStart: { id: "number" },
  commentRangeEnd: { id: "number" },
  moveFromRangeStart: { id: "number", name: "string", author: "string" },
  moveFromRangeEnd: { id: "number" },
  moveToRangeStart: { id: "number", name: "string", author: "string" },
  moveToRangeEnd: { id: "number" },
  preservedBlock: { xml: "string" },
} as const satisfies Record<
  TableCellLeafBlockType,
  Readonly<Record<string, "number" | "string">>
>;

const isTableCellLeafBlockType = (
  type: BlockContent["type"],
): type is TableCellLeafBlockType =>
  Object.hasOwn(TABLE_CELL_LEAF_BLOCK_FIELDS, type);

function visitDecodedTableCellLeafBlock(
  block: Record<string, unknown>,
  blockType: BlockContent["type"],
  path: string,
): void {
  if (!isTableCellLeafBlockType(blockType))
    return invalidTableCellParagraphSourcePayload("invalid_block_type", path);
  for (const [field, kind] of Object.entries(
    TABLE_CELL_LEAF_BLOCK_FIELDS[blockType],
  )) {
    if (typeof block[field] !== kind)
      return invalidTableCellParagraphSourcePayload("expected_block", path);
  }
}

const decodedTableCellParagraphSourcePayloadBrand: unique symbol = Symbol(
  "decodedTableCellParagraphSourcePayload",
);

export type DecodedTableCellParagraphSourcePayload = Readonly<{
  [decodedTableCellParagraphSourcePayloadBrand]: true;
  cells: readonly TableCell[];
}>;

type DecodedTableCellParagraphSourcePayloadState = Readonly<{
  paragraphs: readonly Readonly<{
    binding: TableCellParagraphPropertySourceBinding;
    paragraph: Paragraph;
    path: string;
  }>[];
}>;

const decodedTableCellParagraphSourcePayloadStates = new WeakMap<
  DecodedTableCellParagraphSourcePayload,
  DecodedTableCellParagraphSourcePayloadState
>();
const decodedTableCellParagraphSourcePayloads = new KeptFacts<
  object,
  DecodedTableCellParagraphSourcePayload
>();

const decodedTableCellParagraphSourcePayloadState = (
  payload: DecodedTableCellParagraphSourcePayload,
): DecodedTableCellParagraphSourcePayloadState => {
  const state = decodedTableCellParagraphSourcePayloadStates.get(payload);
  if (!state) {
    panic("A collapsed-cell paragraph source payload bypassed its decoder.");
  }
  return state;
};

const decodeTableCellParagraphSourcePayloadUnchecked = (
  value: unknown,
): DecodedTableCellParagraphSourcePayload => {
  const graphContext: TableCellParagraphSourceGraphContext = {
    objects: [],
    seen: new WeakSet(),
    values: 0,
  };
  inspectTableCellParagraphSourceGraph(
    value,
    "continuationCells",
    0,
    graphContext,
  );

  const context: TableCellParagraphSourceDecodeContext = {
    paragraphs: [],
  };
  const rawCells = tableCellParagraphSourceArray(value, "continuationCells");
  const cells: TableCell[] = [];
  for (const [index, rawCell] of rawCells.entries()) {
    cells.push(
      visitDecodedTableCell(rawCell, `continuationCells[${index}]`, context),
    );
  }

  let object = graphContext.objects.pop();
  while (object) {
    Object.freeze(object);
    object = graphContext.objects.pop();
  }
  const payload = Object.freeze({
    [decodedTableCellParagraphSourcePayloadBrand]: true,
    cells: Object.freeze(cells),
  } satisfies DecodedTableCellParagraphSourcePayload);
  decodedTableCellParagraphSourcePayloadStates.set(
    payload,
    Object.freeze({
      paragraphs: Object.freeze(
        context.paragraphs.map((entry) => Object.freeze(entry)),
      ),
    } satisfies DecodedTableCellParagraphSourcePayloadState),
  );
  decodedTableCellParagraphSourcePayloads.set(payload.cells, payload);
  return payload;
};

/** Decode and freeze the opaque collapsed-cell wire payload before typed use. */
export const decodeTableCellParagraphSourcePayload = (
  value: unknown,
): DecodedTableCellParagraphSourcePayload => {
  if (typeof value === "object" && value !== null) {
    const decoded = decodedTableCellParagraphSourcePayloads.get(value);
    if (decoded) {
      return decoded;
    }
  }
  try {
    const decoded = decodeTableCellParagraphSourcePayloadUnchecked(value);
    if (typeof value === "object" && value !== null) {
      decodedTableCellParagraphSourcePayloads.set(value, decoded);
    }
    return decoded;
  } catch (error) {
    if (
      error instanceof ParagraphPropertySourceValidationError &&
      tableCellParagraphSourceValidationErrors.has(error)
    ) {
      throw error;
    }
    return invalidTableCellParagraphSourcePayload(
      "invalid_graph_value",
      "continuationCells",
    );
  }
};

const setTableCellParagraphPropertySourceBinding = (
  paragraph: Paragraph,
  binding: TableCellParagraphPropertySourceBinding,
): void => {
  if (
    !Reflect.set(
      paragraph,
      TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR,
      Object.freeze(binding),
    )
  ) {
    panic(
      "Cannot attach paragraph-property transport identity to a table cell.",
    );
  }
};

const tableCellParagraphPropertySourceBindingForTransport = (
  paragraph: Paragraph,
  inspection: TableCellParagraphPropertySourceBindingInspection,
): TableCellParagraphPropertySourceBinding => {
  const directToken = paragraphPropertySourceTokens.get(paragraph);
  if (directToken !== undefined) {
    if (!isParagraphPropertySourceToken(directToken)) {
      panic(
        "Cannot transport a malformed private paragraph-property source token.",
      );
    }
    switch (inspection.status) {
      case "absent":
        return { token: directToken, type: "source" };
      case "authored":
        panic(
          "A hidden paragraph-property source binding conflicts with its private owner.",
        );
      case "source":
        if (inspection.binding.token !== directToken) {
          panic(
            "A hidden paragraph-property source binding conflicts with its private owner.",
          );
        }
        return inspection.binding;
      case "invalid":
        panic(
          "Cannot transport a malformed hidden paragraph-property source binding.",
        );
      default: {
        const exhaustiveInspection: never = inspection;
        return exhaustiveInspection;
      }
    }
  }
  switch (inspection.status) {
    case "absent":
      // Transport is the construction boundary where an unbound paragraph is
      // explicitly classified as newly authored.
      return { type: "authored" };
    case "authored":
      return inspection.binding;
    case "source":
      if (!isParagraphPropertySourceToken(inspection.binding.token)) {
        panic(
          "Cannot transport a malformed hidden paragraph-property source token.",
        );
      }
      return inspection.binding;
    case "invalid":
      panic(
        "Cannot transport a malformed hidden paragraph-property source binding.",
      );
    default: {
      const exhaustiveInspection: never = inspection;
      return exhaustiveInspection;
    }
  }
};

/** Give each place under `owner` that states an object already in `seen` its own copy. */
const unshareGraph = (owner: object, seen: WeakSet<object>): void => {
  for (const key of Reflect.ownKeys(owner)) {
    const value: unknown = Reflect.get(owner, key);
    if (typeof value !== "object" || value === null) continue;
    const own = seen.has(value) ? structuredClone(value) : value;
    if (own !== value) Reflect.set(owner, key, own);
    seen.add(own);
    unshareGraph(own, seen);
  }
};

/** Prepare opaque continuation cells for ProseMirror and Yjs transport. */
export const transportTableCellsWithParagraphPropertySources = (
  cells: TableCell[],
): TableCell[] => {
  // The model may state one immutable record in several places, across cells
  // or within one: a cell's formatting and the snapshot of its property
  // change. The transported graph is a tree, so each place owns a copy.
  const cloned = structuredClone(cells);
  unshareGraph(cloned, new WeakSet());
  const sources = paragraphsInTableCells(cells);
  const targets = paragraphsInTableCells(cloned);
  if (sources.length !== targets.length) {
    panic("The cloned table cells changed paragraph graph ownership.");
  }
  for (const [index, source] of sources.entries()) {
    const target = targets.at(index);
    if (!target) {
      panic("The cloned table cells lost a paragraph owner.");
    }
    copyParagraphCaptureForTransport(target, source);
    const inspection = inspectTableCellParagraphPropertySourceBinding(source);
    setTableCellParagraphPropertySourceBinding(
      target,
      tableCellParagraphPropertySourceBindingForTransport(source, inspection),
    );
  }
  return cloned;
};

/** Restore decoded identities privately and remove them from the document model. */
export const restoreTableCellsWithParagraphPropertySources = (
  payload: DecodedTableCellParagraphSourcePayload,
): TableCell[] => {
  const sourceEntries =
    decodedTableCellParagraphSourcePayloadState(payload).paragraphs;
  const cloned = structuredClone([...payload.cells]);
  const targets = paragraphsInTableCells(cloned);
  if (sourceEntries.length !== targets.length) {
    panic("The cloned table cells changed paragraph graph ownership.");
  }
  for (const [index, sourceEntry] of sourceEntries.entries()) {
    const target = targets.at(index);
    if (!target) {
      panic("The cloned table cells lost a paragraph owner.");
    }
    const { paragraph: source } = sourceEntry;
    copyParagraphPropertyCapture(target, source);
    if (
      !Reflect.deleteProperty(target, TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR)
    ) {
      panic(
        "Cannot detach paragraph-property transport identity from a table cell.",
      );
    }
    switch (sourceEntry.binding.type) {
      case "authored":
        paragraphSourceRecordKinds.set(target, "capture-only");
        break;
      case "source":
        paragraphSourceRecordKinds.set(target, "durable");
        paragraphPropertySourceTokens.set(target, sourceEntry.binding.token);
        break;
      default: {
        const exhaustiveBinding: never = sourceEntry.binding;
        return exhaustiveBinding;
      }
    }
  }
  return cloned;
};

/** Visit every transported hidden paragraph in canonical cell-story order. */
export const visitTableCellParagraphPropertySourceBindings = (
  payload: DecodedTableCellParagraphSourcePayload,
  visit: (
    binding: TableCellParagraphPropertySourceBinding,
    path: string,
  ) => void,
): void => {
  for (const { binding, path } of decodedTableCellParagraphSourcePayloadState(
    payload,
  ).paragraphs) {
    visit(binding, path);
  }
};

/**
 * Clone package-crossing vertical-merge payloads with their captured `w:pPr`,
 * but without the durable paragraph tokens owned by the source package.
 */
export const cloneTableCellsWithParagraphPropertyCaptures = (
  payload: DecodedTableCellParagraphSourcePayload,
): TableCell[] => {
  const sourceEntries =
    decodedTableCellParagraphSourcePayloadState(payload).paragraphs;
  const cloned = structuredClone([...payload.cells]);
  const targets = paragraphsInTableCells(cloned);
  if (sourceEntries.length !== targets.length) {
    panic("The cloned table cells changed paragraph graph ownership.");
  }
  for (const [index, sourceEntry] of sourceEntries.entries()) {
    const target = targets.at(index);
    if (!target) {
      panic("The cloned table cells lost a paragraph owner.");
    }
    copyParagraphCaptureForTransport(target, sourceEntry.paragraph);
    setTableCellParagraphPropertySourceBinding(target, { type: "authored" });
  }
  return cloned;
};

export const linkProseParagraphPropertySource = (
  proseParagraph: PMNode,
  sourceParagraph: Paragraph,
): void => {
  const capture = captureForParagraph(sourceParagraph);
  if (capture) proseParagraphSourceOwners.set(proseParagraph, capture.owner);
};

type CreateProseParagraphOptions = {
  attrs?: PMNode["attrs"];
  content?: Fragment | PMNode | readonly PMNode[] | null;
  marks?: readonly Mark[];
};

/** Create a parsed paragraph with both its same-process owner and durable body token. */
export const createProseParagraphWithPropertySource = (
  nodeType: NodeType | undefined,
  sourceParagraph: Paragraph,
  options: CreateProseParagraphOptions = {},
): PMNode => {
  if (!nodeType || nodeType.name !== "paragraph") {
    panic("Paragraph-property provenance can only seed a paragraph node");
  }
  const paragraph = nodeType.create(
    {
      ...options.attrs,
      [PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR]:
        paragraphPropertySourceTokens.get(sourceParagraph) ?? null,
    },
    options.content,
    options.marks,
  );
  linkProseParagraphPropertySource(paragraph, sourceParagraph);
  linkProsePositionalParagraphId(paragraph, sourceParagraph);
  return paragraph;
};

export type ParagraphPropertySourceTransfer = {
  displacedToken: string | null;
  selectedToken: string | null;
};

const paragraphPropertySourceTransfersKey =
  "stll.folio.meta.paragraphPropertySourceTransfers";

type JoinProseParagraphsWithRightPropertySourceOptions = {
  attrs: PMNode["attrs"];
  pos: number;
  transaction: Transaction;
};

/** Join adjacent paragraphs when revision semantics deliberately select the right owner. */
export const joinProseParagraphsWithRightPropertySource = ({
  attrs,
  pos,
  transaction,
}: JoinProseParagraphsWithRightPropertySourceOptions): Transaction => {
  const $pos = transaction.doc.resolve(pos);
  const left = $pos.nodeBefore;
  const right = $pos.nodeAfter;
  if (
    !left ||
    !right ||
    left.type.name !== "paragraph" ||
    right.type.name !== "paragraph"
  ) {
    panic("Paragraph-property ownership can only join adjacent paragraphs");
  }
  const leftToken = getProseParagraphPropertySourceToken(left);
  const rightToken = getProseParagraphPropertySourceToken(right);
  const leftPos = pos - left.nodeSize;
  transaction.join(pos);
  const joined = transaction.doc.nodeAt(leftPos);
  if (!joined || joined.type.name !== "paragraph") {
    panic("Joining paragraphs did not produce a paragraph");
  }
  transaction.setNodeMarkup(
    leftPos,
    undefined,
    { ...attrs, [PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR]: rightToken ?? null },
    joined.marks,
  );
  const transfers =
    transaction.getMeta(paragraphPropertySourceTransfersKey) ?? [];
  transaction.setMeta(paragraphPropertySourceTransfersKey, [
    ...transfers,
    {
      displacedToken: typeof leftToken === "string" ? leftToken : null,
      selectedToken: typeof rightToken === "string" ? rightToken : null,
    },
  ]);
  return transaction;
};

/** Record the property owners deliberately selected by a batch of paragraph joins. */
export const markParagraphPropertySourceTransfers = (
  transaction: Transaction,
  transfers: readonly ParagraphPropertySourceTransfer[],
): void => {
  if (transfers.length === 0) return;
  transaction.setMeta(paragraphPropertySourceTransfersKey, [
    ...(transaction.getMeta(paragraphPropertySourceTransfersKey) ?? []),
    ...transfers,
  ]);
};

export const getExplicitParagraphPropertySourceTransfers = (
  transaction: Transaction,
): readonly ParagraphPropertySourceTransfer[] =>
  transaction.getMeta(paragraphPropertySourceTransfersKey) ?? [];

/** Carry a parser-linked paragraph owner across an immutable PM node rebuild. */
const copyProseParagraphPropertySource = (
  target: PMNode,
  source: PMNode,
): void => {
  if (target.type.name !== "paragraph" || source.type.name !== "paragraph") {
    return;
  }
  copyProsePositionalParagraphId(target, source);
  const sourceOwner = proseParagraphSourceOwners.get(source);
  if (sourceOwner) {
    proseParagraphSourceOwners.set(target, sourceOwner);
  }
};

type RecreateProseNodeOptions = {
  attrs?: PMNode["attrs"];
  content?: Fragment | PMNode | readonly PMNode[] | null;
  marks?: readonly Mark[];
};

/** Rebuild a PM node and retain paragraph provenance when the node is one. */
export const recreateProseNodeWithParagraphPropertySource = (
  source: PMNode,
  options: RecreateProseNodeOptions = {},
): PMNode => {
  const target = source.type.create(
    options.attrs ?? source.attrs,
    options.content === undefined ? source.content : options.content,
    options.marks ?? source.marks,
  );
  copyProseParagraphPropertySource(target, source);
  return target;
};

/**
 * Rebuild a PM node that is crossing from another package: retain its
 * same-process paragraph-property capture, but detach the durable token that
 * can only name a paragraph in the package it came from.
 */
export const recreateProseNodeWithDetachedParagraphPropertySource = (
  source: PMNode,
  options: RecreateProseNodeOptions = {},
): PMNode => {
  const attrs = options.attrs ?? source.attrs;
  return recreateProseNodeWithParagraphPropertySource(source, {
    ...options,
    attrs:
      source.type.name === "paragraph"
        ? { ...attrs, [PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR]: null }
        : attrs,
  });
};

/**
 * A paragraph's attributes without its durable source token, for a copy of
 * them that is carried by another node and must not claim the paragraph.
 */
export const proseParagraphAttrsWithoutPropertySource = (
  attrs: PMNode["attrs"],
): PMNode["attrs"] => {
  const { [PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR]: _token, ...rest } = attrs;
  return rest;
};

type SetProseParagraphMarkupOptions = {
  attrs: PMNode["attrs"];
  ownership: "preserve" | "transfer-allocated-id";
  pos: number;
  transaction: Transaction;
};

/** Replace paragraph markup without losing its private parser-owner link. */
export const setProseParagraphMarkupWithPropertySource = ({
  attrs,
  ownership,
  pos,
  transaction,
}: SetProseParagraphMarkupOptions): void => {
  const source = transaction.doc.nodeAt(pos);
  // Write only the attributes that change. Replacing the whole node would, in
  // a transaction kept out of history, restore every other attribute as it was
  // then over an undo of the edit that set it (a tracked paragraph mark).
  if (source) {
    for (const [name, value] of Object.entries(attrs)) {
      if (source.attrs[name] !== value) {
        transaction.setNodeAttribute(pos, name, value);
      }
    }
  } else {
    transaction.setNodeMarkup(pos, undefined, attrs);
  }
  const target = transaction.doc.nodeAt(pos);
  if (!source || !target) {
    return;
  }
  if (ownership === "preserve") {
    copyProseParagraphPropertySource(target, source);
    return;
  }
  const paraId = target.attrs["paraId"];
  if (typeof paraId === "string") {
    transferProseParagraphPropertySource(target, source, paraId);
  }
};

/**
 * Carry the parser-owned source identity across load-time paraId allocation.
 * The generated id is safe to use later because it was assigned while the
 * ProseMirror node still had an unambiguous source paragraph owner.
 */
export const transferProseParagraphPropertySource = (
  target: PMNode,
  source: PMNode,
  paraId: string,
): void => {
  const sourceOwner = proseParagraphSourceOwners.get(source);
  if (!sourceOwner) {
    return;
  }
  proseParagraphSourceOwners.set(target, sourceOwner);
  paragraphPropertySourceTransferIds.set(sourceOwner, paraId);
};

export const linkParagraphPropertySourceCandidate = (
  target: Paragraph,
  source: PMNode,
): void => {
  const token = source.attrs[PROSE_PARAGRAPH_SOURCE_TOKEN_ATTR];
  if (typeof token === "string") {
    paragraphPropertySourceTokens.set(target, token);
    paragraphSourceRecordKinds.set(target, "durable");
  } else {
    paragraphSourceRecordKinds.set(target, "capture-only");
  }
  const sourceOwner = proseParagraphSourceOwners.get(source);
  if (sourceOwner) {
    paragraphPropertySourceCandidates.set(target, sourceOwner);
  }
};

export const getParagraphPropertySourceCandidate = (
  paragraph: Paragraph,
): Paragraph | undefined => paragraphPropertySourceCandidates.get(paragraph);

export const getParagraphPropertySourceTransferId = (
  paragraph: Paragraph,
): string | undefined => paragraphPropertySourceTransferIds.get(paragraph);
