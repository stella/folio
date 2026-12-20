/**
 * Apply a letterhead DOCX's headers, footers, and page setup onto a target DOCX
 * without altering the target document's body content or body styles.
 */
import { Result, TaggedError, type TaggedErrorClass } from "better-result";

import { parseStreamingXmlWithSourceRanges } from "@stll/docx-core/xml";
import { readDocxZip } from "@stll/docx-core/zip";

import type { Relationship } from "../types/document";
import {
  readContentTypes,
  registerContentTypeParts,
} from "./contentTypeRegistry";
import {
  decodedTarget,
  relationshipsPartOf,
  relationshipTargetPath,
  relativeTarget,
} from "./copiedPackageParts";
import { parseHeaderFooterType } from "./headerFooterRefParser";
import {
  applyLetterheadSection,
  captureLetterheadFragment,
  letterheadRelationshipNamespace,
  type LetterheadSectionRef,
} from "./letterheadSection";
import { EMPTY_RELS_XML, relationshipAppender } from "./partRelationships";
import { RELATIONSHIP_TYPES, relationshipsFromRoot } from "./relsParser";
import { updateEvenAndOddHeaders } from "./settingsHeaderFooterUpdate";
import {
  findChildByNamespaceUri,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  NAMESPACES,
  OFFICE_RELATIONSHIP_NAMESPACE_URIS,
  parseBooleanElement,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";
import { appendToXmlRoot } from "./xmlRootInsertion";

export const LETTERHEAD_ERROR_CODES: {
  readonly invalidDocument: "invalid_document";
  readonly invalidLetterhead: "invalid_letterhead";
  readonly unsupportedMultipleSections: "unsupported_multiple_sections";
  readonly unsupportedLinkedMedia: "unsupported_linked_media";
} = {
  invalidDocument: "invalid_document",
  invalidLetterhead: "invalid_letterhead",
  unsupportedMultipleSections: "unsupported_multiple_sections",
  unsupportedLinkedMedia: "unsupported_linked_media",
};

export type LetterheadErrorCode =
  (typeof LETTERHEAD_ERROR_CODES)[keyof typeof LETTERHEAD_ERROR_CODES];

const LetterheadErrorBase: TaggedErrorClass<"LetterheadError"> =
  TaggedError("LetterheadError");

export class LetterheadError extends LetterheadErrorBase<{
  code: LetterheadErrorCode;
  message: string;
}> {}

export type ApplyLetterheadOptions = {
  /** Target DOCX package bytes. */
  document: Uint8Array;
  /** Letterhead DOCX package bytes supplying headers, footers, and page setup. */
  letterhead: Uint8Array;
  /**
   * Behavior when the target document already declares a header or footer:
   * - `"skip-if-present"` (default): return the target untouched (`applied: false`).
   * - `"generated-footer"`: for a freshly generated target whose only story
   *   is its default page-number footer. Keep it on every enabled page kind
   *   unless the letterhead supplies footers. Skip any other existing stories.
   *   The caller must know the footer was generated, never infer it from its name.
   * - `"replace"`: replace existing header/footer references in the target section.
   */
  ifDocumentHasHeaders?: "skip-if-present" | "generated-footer" | "replace";
};

export type ApplyLetterheadResult = {
  docx: Uint8Array;
  applied: boolean;
  reason?: "document_has_headers" | "letterhead_has_no_headers";
  copiedParts: {
    headers: number;
    footers: number;
    media: number;
  };
};

const PACKAGE_RELS_PATH = "_rels/.rels";
const CONTENT_TYPES_PATH = "[Content_Types].xml";
const DEFAULT_DOCUMENT_PATH = "word/document.xml";

const HEADER_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const FOOTER_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";

const {
  invalidDocument,
  invalidLetterhead,
  unsupportedLinkedMedia,
  unsupportedMultipleSections,
} = LETTERHEAD_ERROR_CODES;
const invalid = (code: LetterheadErrorCode, message: string) =>
  new LetterheadError({ code, message });

const wordChild = (root: XmlElement, localName: string) =>
  findChildByNamespaceUri(root, WORDPROCESSINGML_NAMESPACE_URIS, localName) ??
  undefined;
const wordAttr = (node: XmlElement, localName: string) =>
  getAttributeByNamespaceUri(node, WORDPROCESSINGML_NAMESPACE_URIS, localName);
const isWord = (node: XmlElement) =>
  WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(node) ?? "");

const readPackage = async (data: Uint8Array, code: LetterheadErrorCode) => {
  const zip = await readDocxZip(data);
  const text = async (path: string) => {
    const entry = zip.entry(path);
    if (!entry) return undefined;
    const result = await Result.tryPromise({
      try: () => entry.text(),
      catch: () => invalid(code, `Unreadable DOCX part: ${path}`),
    });
    if (result.isErr()) throw result.error;
    return result.value;
  };
  const rootOf = (xml: string, name: string) => {
    const parsed = parseStreamingXmlWithSourceRanges(xml);
    if (parsed.status !== "parsed")
      throw invalid(code, `Unreadable ${name} XML`);
    const [root, extra] = getChildElements(parsed.value);
    if (extra) throw invalid(code, `Unexpected second ${name} root`);
    if (!root || !isWord(root) || getLocalName(root.name) !== name)
      throw invalid(code, `Expected a ${name} part`);
    return root;
  };
  const relations = async (path: string) => {
    const writer = relationshipAppender((await text(path)) ?? EMPTY_RELS_XML);
    if (!writer) throw invalid(code, `Invalid relationships in ${path}`);
    const entries = relationshipsFromRoot(writer.root);
    if (entries.size !== getChildElements(writer.root).length)
      throw invalid(code, `Incomplete relationships in ${path}`);
    return { writer, entries };
  };
  const rootRels = await relations(PACKAGE_RELS_PATH);
  const officeDoc = [...rootRels.entries.values()].find(
    (rel) => rel.type === RELATIONSHIP_TYPES.officeDocument,
  );
  if (officeDoc?.targetMode === "External")
    throw invalid(code, "Expected an embedded main document");
  const path = officeDoc
    ? decodedTarget(officeDoc.target).replace(/^\/+/, "")
    : DEFAULT_DOCUMENT_PATH;
  const xml = await text(path);
  if (xml === undefined) throw invalid(code, `Missing ${path}`);
  const root = rootOf(xml, "document");
  const body = wordChild(root, "body");
  if (!body) throw invalid(code, "Missing document body");
  if (hasParagraphSectPr(body))
    throw invalid(
      unsupportedMultipleSections,
      "Letterheads support only single-section documents",
    );
  const section = wordChild(body, "sectPr");
  const rels = await relations(relationshipsPartOf(path));
  const contentTypesXml = await text(CONTENT_TYPES_PATH);
  if (contentTypesXml === undefined)
    throw invalid(code, "Missing content type registry");
  const registry = readContentTypes(contentTypesXml);
  const related = async (type: string) => {
    const rel = [...rels.entries.values()].find((item) => item.type === type);
    if (!rel) return undefined;
    if (rel.targetMode === "External")
      throw invalid(code, "Expected an embedded document part");
    const partPath = relationshipTargetPath(path, rel.target);
    const partXml = await text(partPath);
    if (partXml === undefined) throw invalid(code, `Missing ${partPath}`);
    return { path: partPath, xml: partXml };
  };
  return {
    zip,
    path,
    xml,
    root,
    body,
    section,
    rels,
    related,
    relations,
    rootOf,
    text,
    contentTypesXml,
    registry,
  };
};
type PackageParts = Awaited<ReturnType<typeof readPackage>>;

const hasParagraphSectPr = (body: XmlElement): boolean => {
  const stack = getChildElements(body);
  while (stack.length > 0) {
    const node = stack.pop();
    if (!node) continue;
    const local = getLocalName(node.name ?? "");
    if (local === "pPr") {
      if (wordChild(node, "sectPr") !== undefined) {
        return true;
      }
      continue;
    }
    if (local === "sectPr") {
      continue;
    }
    stack.push(...getChildElements(node));
  }
  return false;
};

const readHeaderFooterRefs = (
  sectPr: XmlElement,
  code: LetterheadErrorCode,
): LetterheadSectionRef[] => {
  const refs = new Map<string, LetterheadSectionRef>();
  for (const child of getChildElements(sectPr)) {
    if (!isWord(child)) continue;
    const local = getLocalName(child.name);
    if (local !== "headerReference" && local !== "footerReference") continue;
    const family = local === "headerReference" ? "header" : "footer";
    const type = parseHeaderFooterType(wordAttr(child, "type"));
    const rId = getAttributeByNamespaceUri(
      child,
      OFFICE_RELATIONSHIP_NAMESPACE_URIS,
      "id",
    );
    if (!rId) throw invalid(code, "Invalid header or footer reference");
    const slot = `${family}/${type}`;
    const prior = refs.get(slot);
    if (prior && prior.rId !== rId)
      throw invalid(code, `Conflicting references for ${slot}`);
    refs.set(slot, { family, type, rId });
  }
  return [...refs.values()];
};

const collectReferencedStyleIds = (root: XmlElement): Set<string> => {
  const ids = new Set<string>();
  const stack = [root];
  while (stack.length > 0) {
    const node = stack.pop();
    if (!node) continue;
    const local = getLocalName(node.name ?? "");
    if (local === "pStyle" || local === "rStyle" || local === "tblStyle") {
      const val = wordAttr(node, "val");
      if (val) ids.add(val);
    }
    stack.push(...getChildElements(node));
  }
  return ids;
};

const createPartWriter = (target: PackageParts) => {
  const additions: Relationship[] = [];
  const namespace = letterheadRelationshipNamespace(target.root);
  const localize = (rel: Relationship): Relationship => ({
    ...rel,
    type: rel.type.replace(NAMESPACES.r, namespace),
  });
  const occupied = new Set(
    target.zip.paths().map((path) => path.toLowerCase()),
  );
  const available = (path: string) =>
    !occupied.has(path.toLowerCase()) &&
    !occupied.has(relationshipsPartOf(path).toLowerCase());
  const counters = new Map<string, number>();
  const allocate = (stem: string, ext: string) => {
    const prefix = dir + stem;
    let index = counters.get(prefix) ?? 1;
    while (!available(`${prefix}${index}.${ext}`)) index += 1;
    counters.set(prefix, index + 1);
    const path = `${prefix}${index}.${ext}`;
    occupied.add(path.toLowerCase());
    return path;
  };
  const overrides: { partName: string; contentType: string }[] = [];
  const dir = target.path.slice(0, target.path.lastIndexOf("/") + 1);
  const register = (path: string, contentType: string) => {
    overrides.push({ partName: `/${path}`, contentType });
  };
  const relate = (path: string, type: string, contentType: string) => {
    const id = target.rels.writer.nextId();
    additions.push({ id, type, target: relativeTarget(target.path, path) });
    register(path, contentType);
    return id;
  };
  const newPath = (kind: "styles" | "settings") => {
    const standard = `${dir}${kind}.xml`;
    const path = available(standard)
      ? standard
      : allocate(`${kind}_lh_`, "xml");
    relate(
      path,
      RELATIONSHIP_TYPES[kind],
      `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`,
    );
    return path;
  };
  const commit = () => {
    target.zip.set(
      relationshipsPartOf(target.path),
      target.rels.writer.withEntries(additions.map(localize)),
    );
    target.zip.set(
      CONTENT_TYPES_PATH,
      registerContentTypeParts(target.contentTypesXml, overrides),
    );
  };
  return { target, register, relate, newPath, commit, allocate, localize };
};
type LetterheadParts = ReturnType<typeof createPartWriter>;

const copyMissingStyles = async (
  writer: LetterheadParts,
  source: PackageParts,
  referencedStyleIds: ReadonlySet<string>,
) => {
  if (!referencedStyleIds.size) return;
  const { target } = writer;
  const sourcePart = await source.related(RELATIONSHIP_TYPES.styles);
  if (!sourcePart) return;
  const sourceStyles = source.rootOf(sourcePart.xml, "styles");
  const targetPart = await target.related(RELATIONSHIP_TYPES.styles);
  const targetXml =
    targetPart?.xml ?? `<w:styles xmlns:w="${getNamespaceUri(target.root)}"/>`;
  const targetStyles = target.rootOf(targetXml, "styles");
  const byId = (root: XmlElement) => {
    const styles = new Map<string, XmlElement>();
    for (const style of getChildElements(root)) {
      if (!isWord(style) || getLocalName(style.name) !== "style") continue;
      const id = wordAttr(style, "styleId");
      if (id) styles.set(id, style);
    }
    return styles;
  };
  const existing = byId(targetStyles);
  const available = byId(sourceStyles);
  const additions: string[] = [];
  const pending = new Set(referencedStyleIds);
  for (const id of pending) {
    if (existing.has(id)) continue;
    const style = available.get(id);
    if (!style) continue;
    additions.push(captureLetterheadFragment(style, targetStyles));
    for (const name of ["basedOn", "next", "link"]) {
      const link = wordChild(style, name);
      const ref = link && wordAttr(link, "val");
      if (ref) pending.add(ref);
    }
  }
  if (!additions.length) return;
  if (!targetStyles.name) throw invalid(invalidDocument, "Missing styles root");
  target.zip.set(
    targetPart?.path ?? writer.newPath("styles"),
    appendToXmlRoot(targetXml, {
      rootName: targetStyles.name,
      markup: additions.join(""),
    }),
  );
};

const copyHeaderSetting = async (
  writer: LetterheadParts,
  source: PackageParts,
) => {
  const { target } = writer;
  const [from, to] = await Promise.all([
    source.related(RELATIONSHIP_TYPES.settings),
    target.related(RELATIONSHIP_TYPES.settings),
  ]);
  const enabled =
    from !== undefined &&
    parseBooleanElement(
      wordChild(source.rootOf(from.xml, "settings"), "evenAndOddHeaders"),
    );
  if (!to && !enabled) return false;
  const xml =
    to?.xml ?? `<w:settings xmlns:w="${getNamespaceUri(target.root)}"/>`;
  const updated = updateEvenAndOddHeaders(xml, enabled || undefined);
  if (updated === null)
    throw invalid(invalidDocument, "Cannot update header settings");
  target.zip.set(to?.path ?? writer.newPath("settings"), updated);
  return enabled;
};

const copyStoryRelationships = async ({
  source,
  writer,
  sourcePath,
  destination,
  media,
}: {
  source: PackageParts;
  writer: LetterheadParts;
  sourcePath: string;
  destination: string;
  media: Map<string, string>;
}) => {
  const { entries } = await source.relations(relationshipsPartOf(sourcePath));
  if (!entries.size) return;
  const rewritten: Relationship[] = [];
  for (const rel of entries.values()) {
    const external = rel.targetMode === "External";
    if (external && rel.type === RELATIONSHIP_TYPES.hyperlink) {
      rewritten.push(rel);
      continue;
    }
    if (external || rel.type !== RELATIONSHIP_TYPES.image)
      throw invalid(
        unsupportedLinkedMedia,
        "Only embedded images and external hyperlinks are supported in letterhead stories",
      );
    const path = relationshipTargetPath(sourcePath, rel.target);
    let output = media.get(path);
    if (!output) {
      const image = source.zip.entry(path);
      const contentType = source.registry.contentTypeOf(path);
      if (!image || !contentType?.startsWith("image/"))
        throw invalid(
          invalidLetterhead,
          `Missing image or content type: ${path}`,
        );
      const extension =
        /\.(?<suffix>[a-z0-9]{1,16})$/iu.exec(path)?.groups?.["suffix"] ??
        "bin";
      output = writer.allocate("media/letterhead_", extension);
      // oxlint-disable-next-line no-await-in-loop -- one decompressed image at a time
      const bytes = await image.bytes();
      writer.target.zip.set(output, bytes);
      writer.register(output, contentType);
      media.set(path, output);
    }
    rewritten.push({ ...rel, target: relativeTarget(destination, output) });
  }
  const empty = relationshipAppender(EMPTY_RELS_XML);
  if (!empty)
    throw invalid(invalidLetterhead, "Cannot create story relationships");
  writer.target.zip.set(
    relationshipsPartOf(destination),
    empty.withEntries(rewritten.map(writer.localize)),
  );
};

const open = async (data: Uint8Array, code: LetterheadErrorCode) => {
  const result = await Result.tryPromise({
    try: () => readPackage(data, code),
    catch: (cause: unknown) =>
      cause instanceof LetterheadError
        ? cause
        : invalid(code, "Cannot read DOCX package"),
  });
  if (result.isErr()) throw result.error;
  return result.value;
};

const apply = async ({
  document,
  letterhead,
  ifDocumentHasHeaders = "skip-if-present",
}: ApplyLetterheadOptions): Promise<ApplyLetterheadResult> => {
  const target = await open(document, invalidDocument);
  const skipped = (
    reason: "document_has_headers" | "letterhead_has_no_headers",
  ): ApplyLetterheadResult => ({
    docx: document,
    applied: false,
    reason,
    copiedParts: { headers: 0, footers: 0, media: 0 },
  });
  const existing =
    target.section && ifDocumentHasHeaders !== "replace"
      ? readHeaderFooterRefs(target.section, invalidDocument)
      : [];
  const footer = existing.at(0);
  if (
    footer &&
    (ifDocumentHasHeaders !== "generated-footer" ||
      existing.length !== 1 ||
      footer.family !== "footer" ||
      footer.type !== parseHeaderFooterType(null))
  )
    return skipped("document_has_headers");

  const source = await open(letterhead, invalidLetterhead);
  if (!source.section) return skipped("letterhead_has_no_headers");
  const refs = readHeaderFooterRefs(source.section, invalidLetterhead);
  if (!refs.length) return skipped("letterhead_has_no_headers");

  const writer = createPartWriter(target);
  const media = new Map<string, string>();
  const styles = new Set<string>();
  const stories = new Map<string, string>();
  const copiedParts = { headers: 0, footers: 0, media: 0 };
  const outputRefs: LetterheadSectionRef[] = [];
  for (const ref of refs) {
    const rel = source.rels.entries.get(ref.rId);
    if (
      !rel ||
      rel.type !== RELATIONSHIP_TYPES[ref.family] ||
      rel.targetMode === "External"
    )
      throw invalid(invalidLetterhead, `Invalid ${ref.family} relationship`);
    const path = relationshipTargetPath(source.path, rel.target);
    const key = `${ref.family}:${path}`;
    let id = stories.get(key);
    if (!id) {
      // oxlint-disable-next-line no-await-in-loop -- bounded by the six independent story slots
      const story = await source.text(path);
      if (story === undefined)
        throw invalid(invalidLetterhead, `Missing ${ref.family} part`);
      const header = ref.family === "header";
      const partRoot = source.rootOf(story, header ? "hdr" : "ftr");
      for (const style of collectReferencedStyleIds(partRoot))
        styles.add(style);
      const destination = writer.allocate(ref.family, "xml");
      target.zip.set(
        destination,
        getNamespaceUri(target.root) === getNamespaceUri(partRoot)
          ? story
          : captureLetterheadFragment(partRoot, target.root),
      );
      // oxlint-disable-next-line no-await-in-loop -- stories share a media map and allocate target names in document order
      await copyStoryRelationships({
        source,
        writer,
        sourcePath: path,
        destination,
        media,
      });
      id = writer.relate(
        destination,
        rel.type,
        header ? HEADER_CONTENT_TYPE : FOOTER_CONTENT_TYPE,
      );
      stories.set(key, id);
      if (header) copiedParts.headers += 1;
      else copiedParts.footers += 1;
    }
    outputRefs.push({ ...ref, rId: id });
  }

  const evenPages = await copyHeaderSetting(writer, source);
  if (footer && copiedParts.footers === 0) {
    const rel = target.rels.entries.get(footer.rId);
    if (
      !rel ||
      rel.type !== RELATIONSHIP_TYPES.footer ||
      rel.targetMode === "External" ||
      !target.zip.entry(relationshipTargetPath(target.path, rel.target))
    )
      throw invalid(invalidDocument, "Missing generated footer");
    outputRefs.push(footer);
    if (parseBooleanElement(wordChild(source.section, "titlePg")))
      outputRefs.push({ ...footer, type: "first" });
    if (evenPages) outputRefs.push({ ...footer, type: "even" });
  }

  const xml = applyLetterheadSection({
    targetDocXml: target.xml,
    targetBody: target.body,
    targetSectPr: target.section,
    lhDocXml: source.xml,
    lhSectPr: source.section,
    refs: outputRefs,
  });
  if (xml === undefined)
    throw invalid(invalidDocument, "Cannot update document section");
  target.zip.set(target.path, xml);
  await copyMissingStyles(writer, source, styles);
  copiedParts.media = media.size;
  const output = await Result.tryPromise({
    try: async () => {
      writer.commit();
      return await target.zip.generate();
    },
    catch: () => invalid(invalidDocument, "Cannot write the target document"),
  });
  if (output.isErr()) throw output.error;
  return { docx: output.value, applied: true, copiedParts };
};

/** Apply one single-section letterhead without exposing a partial package on read failure. */
export const applyLetterhead = (
  input: ApplyLetterheadOptions,
): Promise<Result<ApplyLetterheadResult, LetterheadError>> =>
  Result.tryPromise({
    try: () => apply(input),
    catch: (cause: unknown) =>
      cause instanceof LetterheadError
        ? cause
        : invalid(invalidLetterhead, "Cannot read a letterhead part"),
  });
