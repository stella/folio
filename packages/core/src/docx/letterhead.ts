/**
 * Apply a letterhead DOCX's headers, footers, and page setup onto a target DOCX
 * without altering the target document's body content or body styles.
 */
import { Result, TaggedError, type TaggedErrorClass } from "better-result";

import { escapeXmlAttribute } from "@stll/docx-core";
import {
  getXmlSourceRange,
  parseStreamingXmlWithSourceRanges,
} from "@stll/docx-core/xml";
import { readDocxZip, type ZipArchive } from "@stll/docx-core/zip";

import {
  parseRelationships,
  RELATIONSHIP_TYPES,
  resolveRelativePath,
} from "./relsParser";
import { spliceXml, type XmlSplice } from "./selectiveXmlPatch";
import { getLocalName, type XmlElement } from "./xmlParser";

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
   * - `"replace"`: replace existing header/footer references in the target section.
   */
  ifDocumentHasHeaders?: "skip-if-present" | "replace";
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

const RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const EMPTY_RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${RELS_NS}"/>`;

const MEDIA_CONTENT_TYPES: Readonly<Record<string, string>> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  tif: "image/tiff",
  tiff: "image/tiff",
  webp: "image/webp",
  svg: "image/svg+xml",
  emf: "image/x-emf",
  wmf: "image/x-wmf",
};

const relationshipsPathFor = (partPath: string): string => {
  const slash = partPath.lastIndexOf("/");
  const dir = slash === -1 ? "" : `${partPath.slice(0, slash)}/`;
  return `${dir}_rels/${partPath.slice(slash + 1)}.rels`;
};

const elementChildren = (el: XmlElement): XmlElement[] =>
  (el.elements ?? []).filter(
    (child): child is XmlElement => child.type === "element",
  );

const findChildByLocalName = (
  el: XmlElement,
  localName: string,
): XmlElement | undefined =>
  elementChildren(el).find(
    (child) => getLocalName(child.name ?? "") === localName,
  );

const attrByLocalName = (
  el: XmlElement,
  localName: string,
): string | undefined => {
  for (const [key, value] of Object.entries(el.attributes ?? {})) {
    if (getLocalName(key) === localName && value !== undefined) {
      return String(value);
    }
  }
  return undefined;
};

const parseXmlRoot = (
  xml: string,
  code: LetterheadErrorCode,
  label: string,
): Result<XmlElement, LetterheadError> => {
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  if (parsed.status !== "parsed") {
    return Result.err(
      new LetterheadError({
        code,
        message: `Failed to parse ${label} XML`,
      }),
    );
  }
  const root = parsed.value.elements?.find(
    (node): node is XmlElement => node.type === "element",
  );
  if (root === undefined) {
    return Result.err(
      new LetterheadError({
        code,
        message: `Missing root element in ${label} XML`,
      }),
    );
  }
  return Result.ok(root);
};

const resolveDocumentPath = async (zip: ZipArchive): Promise<string> => {
  const pkgRelsEntry = zip.entry(PACKAGE_RELS_PATH);
  if (!pkgRelsEntry) {
    return DEFAULT_DOCUMENT_PATH;
  }
  const rels = parseRelationships(await pkgRelsEntry.text());
  const officeDoc = [...rels.values()].find(
    ({ type }) => type === RELATIONSHIP_TYPES.officeDocument,
  );
  if (!officeDoc) {
    return DEFAULT_DOCUMENT_PATH;
  }
  return officeDoc.target.replace(/^\/+/u, "");
};

const hasParagraphSectPr = (body: XmlElement): boolean => {
  const stack = elementChildren(body);
  while (stack.length > 0) {
    const node = stack.pop();
    if (!node) continue;
    const local = getLocalName(node.name ?? "");
    if (local === "pPr") {
      if (findChildByLocalName(node, "sectPr") !== undefined) {
        return true;
      }
      continue;
    }
    if (local === "sectPr") {
      continue;
    }
    stack.push(...elementChildren(node));
  }
  return false;
};

type HeaderFooterRef = {
  family: "header" | "footer";
  type: "default" | "first" | "even";
  rId: string;
};

const readHeaderFooterRefs = (sectPr: XmlElement): HeaderFooterRef[] => {
  const refs: HeaderFooterRef[] = [];
  for (const child of elementChildren(sectPr)) {
    const local = getLocalName(child.name ?? "");
    if (local !== "headerReference" && local !== "footerReference") {
      continue;
    }
    const rId = attrByLocalName(child, "id");
    const rawType = attrByLocalName(child, "type") ?? "default";
    if (!rId) continue;
    const type =
      rawType === "first" || rawType === "even" ? rawType : "default";
    refs.push({
      family: local === "headerReference" ? "header" : "footer",
      type,
      rId,
    });
  }
  return refs;
};

const nextUniquePath = (
  zip: ZipArchive,
  dir: string,
  prefix: string,
  ext: string,
): string => {
  let index = 1;
  while (true) {
    const candidate = `${dir}${prefix}${index}.${ext}`;
    if (!zip.has(candidate)) {
      return candidate;
    }
    index += 1;
  }
};

const nextUniqueRId = (usedIds: Set<string>, prefix: string): string => {
  let index = 1;
  while (true) {
    const candidate = `${prefix}${index}`;
    if (!usedIds.has(candidate)) {
      usedIds.add(candidate);
      return candidate;
    }
    index += 1;
  }
};

const relativeTarget = (fromPart: string, toPart: string): string => {
  const fromParts = fromPart.split("/").slice(0, -1);
  const toParts = toPart.split("/");
  let common = 0;
  while (
    common < fromParts.length &&
    common < toParts.length - 1 &&
    fromParts[common] === toParts[common]
  ) {
    common += 1;
  }
  const up = Array.from({ length: fromParts.length - common }, () => "..");
  return [...up, ...toParts.slice(common)].join("/");
};

const appendRelationships = (
  existingRelsXml: string,
  additions: ReadonlyArray<{
    id: string;
    type: string;
    target: string;
    targetMode?: "External" | "Internal";
  }>,
): string => {
  if (additions.length === 0) {
    return existingRelsXml;
  }
  const nodes = additions
    .map(({ id, type, target, targetMode }) => {
      const modeAttr =
        targetMode === "External" ? ' TargetMode="External"' : "";
      return `<Relationship Id="${escapeXmlAttribute(id)}" Type="${escapeXmlAttribute(type)}" Target="${escapeXmlAttribute(target)}"${modeAttr}/>`;
    })
    .join("");
  const selfClosing = /<Relationships\b([^>]*)\/>/u;
  if (selfClosing.test(existingRelsXml)) {
    return existingRelsXml.replace(
      selfClosing,
      `<Relationships$1>${nodes}</Relationships>`,
    );
  }
  const closingIdx = existingRelsXml.lastIndexOf("</Relationships>");
  if (closingIdx === -1) {
    return `${EMPTY_RELS_XML.replace("/>", `>${nodes}</Relationships>`)}`;
  }
  return `${existingRelsXml.slice(0, closingIdx)}${nodes}${existingRelsXml.slice(closingIdx)}`;
};

const updateContentTypes = (
  contentTypesXml: string,
  overrides: ReadonlyArray<{ partName: string; contentType: string }>,
  extensions: ReadonlySet<string>,
): string => {
  let xml = contentTypesXml;
  const additions: string[] = [];

  for (const ext of extensions) {
    const lower = ext.toLowerCase();
    const mime = MEDIA_CONTENT_TYPES[lower];
    if (!mime) continue;
    const extPattern = new RegExp(
      `<Default\\b[^>]*\\bExtension="${lower}"`,
      "iu",
    );
    if (!extPattern.test(xml)) {
      additions.push(
        `<Default Extension="${escapeXmlAttribute(lower)}" ContentType="${escapeXmlAttribute(mime)}"/>`,
      );
    }
  }

  for (const { partName, contentType } of overrides) {
    const normalized = partName.startsWith("/") ? partName : `/${partName}`;
    if (!xml.includes(`PartName="${normalized}"`)) {
      additions.push(
        `<Override PartName="${escapeXmlAttribute(normalized)}" ContentType="${escapeXmlAttribute(contentType)}"/>`,
      );
    }
  }

  if (additions.length === 0) {
    return xml;
  }
  const closingIdx = xml.lastIndexOf("</Types>");
  if (closingIdx === -1) {
    return xml;
  }
  xml = `${xml.slice(0, closingIdx)}${additions.join("")}${xml.slice(closingIdx)}`;
  return xml;
};

const collectReferencedStyleIds = (root: XmlElement): Set<string> => {
  const ids = new Set<string>();
  const stack = [root];
  while (stack.length > 0) {
    const node = stack.pop();
    if (!node) continue;
    const local = getLocalName(node.name ?? "");
    if (local === "pStyle" || local === "rStyle" || local === "tblStyle") {
      const val = attrByLocalName(node, "val");
      if (val) ids.add(val);
    }
    stack.push(...elementChildren(node));
  }
  return ids;
};

const copyMissingStyles = async ({
  targetZip,
  targetDocPath,
  letterheadZip,
  letterheadDocPath,
  referencedStyleIds,
}: {
  targetZip: ZipArchive;
  targetDocPath: string;
  letterheadZip: ZipArchive;
  letterheadDocPath: string;
  referencedStyleIds: ReadonlySet<string>;
}): Promise<void> => {
  if (referencedStyleIds.size === 0) return;

  const resolveStylesPath = async (zip: ZipArchive, docPath: string) => {
    const relsEntry = zip.entry(relationshipsPathFor(docPath));
    if (!relsEntry) return null;
    const rels = parseRelationships(await relsEntry.text());
    const rel = [...rels.values()].find(
      ({ type }) => type === RELATIONSHIP_TYPES.styles,
    );
    return rel ? resolveRelativePath(docPath, rel.target) : null;
  };

  const [targetStylesPath, lhStylesPath] = await Promise.all([
    resolveStylesPath(targetZip, targetDocPath),
    resolveStylesPath(letterheadZip, letterheadDocPath),
  ]);
  if (!targetStylesPath || !lhStylesPath) return;

  const targetEntry = targetZip.entry(targetStylesPath);
  const lhEntry = letterheadZip.entry(lhStylesPath);
  if (!targetEntry || !lhEntry) return;

  const [targetStylesXml, lhStylesXml] = await Promise.all([
    targetEntry.text(),
    lhEntry.text(),
  ]);
  const targetParsed = parseXmlRoot(
    targetStylesXml,
    LETTERHEAD_ERROR_CODES.invalidDocument,
    targetStylesPath,
  );
  const lhParsed = parseXmlRoot(
    lhStylesXml,
    LETTERHEAD_ERROR_CODES.invalidLetterhead,
    lhStylesPath,
  );
  if (Result.isError(targetParsed) || Result.isError(lhParsed)) return;

  const existingIds = new Set<string>();
  for (const child of elementChildren(targetParsed.value)) {
    if (getLocalName(child.name ?? "") === "style") {
      const id = attrByLocalName(child, "styleId");
      if (id) existingIds.add(id);
    }
  }

  const lhStylesById = new Map<string, XmlElement>();
  for (const child of elementChildren(lhParsed.value)) {
    if (getLocalName(child.name ?? "") === "style") {
      const id = attrByLocalName(child, "styleId");
      if (id) lhStylesById.set(id, child);
    }
  }

  const toCopy: string[] = [];
  const queue = [...referencedStyleIds];
  const visited = new Set<string>();
  while (queue.length > 0) {
    const styleId = queue.pop();
    if (!styleId || visited.has(styleId) || existingIds.has(styleId)) {
      continue;
    }
    visited.add(styleId);
    const styleEl = lhStylesById.get(styleId);
    if (!styleEl) continue;
    const range = getXmlSourceRange(styleEl);
    if (range) {
      toCopy.push(lhStylesXml.slice(range.start, range.end));
    }
    const basedOn = findChildByLocalName(styleEl, "basedOn");
    const next = findChildByLocalName(styleEl, "next");
    const link = findChildByLocalName(styleEl, "link");
    for (const ref of [basedOn, next, link]) {
      const val = ref ? attrByLocalName(ref, "val") : undefined;
      if (val && !visited.has(val)) {
        queue.push(val);
      }
    }
  }

  if (toCopy.length === 0) return;
  const closingIdx = targetStylesXml.lastIndexOf("</w:styles>");
  if (closingIdx === -1) return;
  targetZip.set(
    targetStylesPath,
    `${targetStylesXml.slice(0, closingIdx)}${toCopy.join("")}${targetStylesXml.slice(closingIdx)}`,
  );
};

const ensureEvenAndOddHeadersSetting = async ({
  targetZip,
  targetDocPath,
  letterheadZip,
  letterheadDocPath,
}: {
  targetZip: ZipArchive;
  targetDocPath: string;
  letterheadZip: ZipArchive;
  letterheadDocPath: string;
}): Promise<void> => {
  const resolveSettingsPath = async (zip: ZipArchive, docPath: string) => {
    const relsEntry = zip.entry(relationshipsPathFor(docPath));
    if (!relsEntry) return null;
    const rels = parseRelationships(await relsEntry.text());
    const rel = [...rels.values()].find(
      ({ type }) => type === RELATIONSHIP_TYPES.settings,
    );
    return rel ? resolveRelativePath(docPath, rel.target) : null;
  };

  const [targetSettingsPath, lhSettingsPath] = await Promise.all([
    resolveSettingsPath(targetZip, targetDocPath),
    resolveSettingsPath(letterheadZip, letterheadDocPath),
  ]);
  if (!targetSettingsPath || !lhSettingsPath) return;

  const targetEntry = targetZip.entry(targetSettingsPath);
  const lhEntry = letterheadZip.entry(lhSettingsPath);
  if (!targetEntry || !lhEntry) return;

  const [targetSettingsXml, lhSettingsXml] = await Promise.all([
    targetEntry.text(),
    lhEntry.text(),
  ]);
  const lhSettingsRoot = parseXmlRoot(
    lhSettingsXml,
    LETTERHEAD_ERROR_CODES.invalidLetterhead,
    lhSettingsPath,
  );
  const targetSettingsRoot = parseXmlRoot(
    targetSettingsXml,
    LETTERHEAD_ERROR_CODES.invalidDocument,
    targetSettingsPath,
  );
  if (Result.isError(lhSettingsRoot) || Result.isError(targetSettingsRoot)) {
    return;
  }
  const lhEvenAndOdd = findChildByLocalName(
    lhSettingsRoot.value,
    "evenAndOddHeaders",
  );
  if (!lhEvenAndOdd) return;
  if (findChildByLocalName(targetSettingsRoot.value, "evenAndOddHeaders")) {
    return;
  }
  const evenAndOddSlice = extractElementSlice(lhSettingsXml, lhEvenAndOdd);
  if (!evenAndOddSlice) return;

  const closingIdx = targetSettingsXml.lastIndexOf("</w:settings>");
  if (closingIdx === -1) return;
  targetZip.set(
    targetSettingsPath,
    `${targetSettingsXml.slice(0, closingIdx)}${evenAndOddSlice}${targetSettingsXml.slice(closingIdx)}`,
  );
};

const extractElementSlice = (xml: string, el: XmlElement): string | null => {
  const range = getXmlSourceRange(el);
  return range ? xml.slice(range.start, range.end) : null;
};

/**
 * Apply the headers, footers, page size, margins, and referenced header/footer
 * styles from `letterhead` onto `document`.
 */
export const applyLetterhead = async ({
  document,
  letterhead,
  ifDocumentHasHeaders = "skip-if-present",
}: ApplyLetterheadOptions): Promise<
  Result<ApplyLetterheadResult, LetterheadError>
> => {
  const targetZipResult = await Result.tryPromise({
    try: async () => await readDocxZip(document),
    catch: () =>
      new LetterheadError({
        code: LETTERHEAD_ERROR_CODES.invalidDocument,
        message: "Target document is not a valid DOCX archive",
      }),
  });
  if (Result.isError(targetZipResult)) {
    return targetZipResult;
  }
  const targetZip = targetZipResult.value;

  const lhZipResult = await Result.tryPromise({
    try: async () => await readDocxZip(letterhead),
    catch: () =>
      new LetterheadError({
        code: LETTERHEAD_ERROR_CODES.invalidLetterhead,
        message: "Letterhead file is not a valid DOCX archive",
      }),
  });
  if (Result.isError(lhZipResult)) {
    return lhZipResult;
  }
  const lhZip = lhZipResult.value;

  const targetDocPath = await resolveDocumentPath(targetZip);
  const lhDocPath = await resolveDocumentPath(lhZip);

  const targetDocEntry = targetZip.entry(targetDocPath);
  if (!targetDocEntry) {
    return Result.err(
      new LetterheadError({
        code: LETTERHEAD_ERROR_CODES.invalidDocument,
        message: `Target document is missing ${targetDocPath}`,
      }),
    );
  }
  const lhDocEntry = lhZip.entry(lhDocPath);
  if (!lhDocEntry) {
    return Result.err(
      new LetterheadError({
        code: LETTERHEAD_ERROR_CODES.invalidLetterhead,
        message: `Letterhead document is missing ${lhDocPath}`,
      }),
    );
  }

  const [targetDocXml, lhDocXml] = await Promise.all([
    targetDocEntry.text(),
    lhDocEntry.text(),
  ]);

  const targetRoot = parseXmlRoot(
    targetDocXml,
    LETTERHEAD_ERROR_CODES.invalidDocument,
    targetDocPath,
  );
  if (Result.isError(targetRoot)) return targetRoot;

  const lhRoot = parseXmlRoot(
    lhDocXml,
    LETTERHEAD_ERROR_CODES.invalidLetterhead,
    lhDocPath,
  );
  if (Result.isError(lhRoot)) return lhRoot;

  const targetBody = findChildByLocalName(targetRoot.value, "body");
  if (!targetBody) {
    return Result.err(
      new LetterheadError({
        code: LETTERHEAD_ERROR_CODES.invalidDocument,
        message: "Target document has no body element",
      }),
    );
  }
  const lhBody = findChildByLocalName(lhRoot.value, "body");
  if (!lhBody) {
    return Result.err(
      new LetterheadError({
        code: LETTERHEAD_ERROR_CODES.invalidLetterhead,
        message: "Letterhead document has no body element",
      }),
    );
  }

  if (hasParagraphSectPr(targetBody)) {
    return Result.err(
      new LetterheadError({
        code: LETTERHEAD_ERROR_CODES.unsupportedMultipleSections,
        message:
          "Letterhead cannot be applied to documents with multiple sections",
      }),
    );
  }

  const targetSectPr = findChildByLocalName(targetBody, "sectPr");
  const lhSectPr = findChildByLocalName(lhBody, "sectPr");

  if (
    ifDocumentHasHeaders === "skip-if-present" &&
    targetSectPr !== undefined &&
    readHeaderFooterRefs(targetSectPr).length > 0
  ) {
    return Result.ok({
      docx: document,
      applied: false,
      reason: "document_has_headers",
      copiedParts: { headers: 0, footers: 0, media: 0 },
    });
  }

  const lhRefs = lhSectPr ? readHeaderFooterRefs(lhSectPr) : [];
  if (lhRefs.length === 0 || !lhSectPr) {
    return Result.ok({
      docx: document,
      applied: false,
      reason: "letterhead_has_no_headers",
      copiedParts: { headers: 0, footers: 0, media: 0 },
    });
  }

  const targetDocRelsPath = relationshipsPathFor(targetDocPath);
  const targetDocRelsXml =
    (await targetZip.entry(targetDocRelsPath)?.text()) ?? EMPTY_RELS_XML;
  const targetDocRels = parseRelationships(targetDocRelsXml);
  const usedTargetRIds = new Set(targetDocRels.keys());

  const lhDocRelsPath = relationshipsPathFor(lhDocPath);
  const lhDocRelsXml = (await lhZip.entry(lhDocRelsPath)?.text()) ?? "";
  const lhDocRels = parseRelationships(lhDocRelsXml);

  const docDir = targetDocPath.includes("/")
    ? targetDocPath.slice(0, targetDocPath.lastIndexOf("/") + 1)
    : "";

  const newDocRels: Array<{ id: string; type: string; target: string }> = [];
  const newOverrides: Array<{ partName: string; contentType: string }> = [];
  const newExtensions = new Set<string>();
  const newSectPrRefs: string[] = [];
  const referencedStyleIds = new Set<string>();
  const copiedMediaMap = new Map<string, string>();
  let copiedHeaders = 0;
  let copiedFooters = 0;
  let copiedEven = false;

  for (const ref of lhRefs) {
    const lhRel = lhDocRels.get(ref.rId);
    if (!lhRel) continue;
    const lhPartPath = resolveRelativePath(lhDocPath, lhRel.target);
    const lhPartEntry = lhZip.entry(lhPartPath);
    if (!lhPartEntry) continue;

    // oxlint-disable-next-line no-await-in-loop -- parts are copied sequentially to allocate deterministic names
    const partXml = await lhPartEntry.text();
    const partRoot = parseXmlRoot(
      partXml,
      LETTERHEAD_ERROR_CODES.invalidLetterhead,
      lhPartPath,
    );
    if (Result.isError(partRoot)) return partRoot;

    for (const styleId of collectReferencedStyleIds(partRoot.value)) {
      referencedStyleIds.add(styleId);
    }

    const newPartPath = nextUniquePath(
      targetZip,
      docDir,
      ref.family === "header" ? "header_lh_" : "footer_lh_",
      "xml",
    );
    targetZip.set(newPartPath, partXml);

    // Copy part-level relationships and any embedded media they point to.
    const lhPartRelsPath = relationshipsPathFor(lhPartPath);
    const lhPartRelsEntry = lhZip.entry(lhPartRelsPath);
    if (lhPartRelsEntry) {
      // oxlint-disable-next-line no-await-in-loop -- sequential part copy
      const partRelsXml = await lhPartRelsEntry.text();
      const partRels = parseRelationships(partRelsXml);
      const rewrittenRels: Array<{
        id: string;
        type: string;
        target: string;
        targetMode?: "External" | "Internal";
      }> = [];

      for (const [id, rel] of partRels.entries()) {
        if (rel.targetMode === "External") {
          if (rel.type === RELATIONSHIP_TYPES.image) {
            return Result.err(
              new LetterheadError({
                code: LETTERHEAD_ERROR_CODES.unsupportedLinkedMedia,
                message:
                  "Letterhead headers or footers cannot use externally linked images",
              }),
            );
          }
          rewrittenRels.push({
            id,
            type: rel.type,
            target: rel.target,
            targetMode: "External",
          });
          continue;
        }

        const resolvedSource = resolveRelativePath(lhPartPath, rel.target);
        const mediaEntry = lhZip.entry(resolvedSource);
        if (!mediaEntry) continue;

        let targetMediaPath = copiedMediaMap.get(resolvedSource);
        if (!targetMediaPath) {
          const ext = resolvedSource.includes(".")
            ? resolvedSource.slice(resolvedSource.lastIndexOf(".") + 1)
            : "bin";
          targetMediaPath = nextUniquePath(
            targetZip,
            `${docDir}media/`,
            "letterhead_",
            ext,
          );
          // oxlint-disable-next-line no-await-in-loop -- sequential media copy
          const mediaBytes = await mediaEntry.bytes();
          targetZip.set(targetMediaPath, mediaBytes);
          copiedMediaMap.set(resolvedSource, targetMediaPath);
          newExtensions.add(ext);
        }

        rewrittenRels.push({
          id,
          type: rel.type,
          target: relativeTarget(newPartPath, targetMediaPath),
        });
      }

      if (rewrittenRels.length > 0) {
        targetZip.set(
          relationshipsPathFor(newPartPath),
          appendRelationships(EMPTY_RELS_XML, rewrittenRels),
        );
      }
    }

    const newRId = nextUniqueRId(usedTargetRIds, "rIdLh");
    newDocRels.push({
      id: newRId,
      type:
        ref.family === "header"
          ? RELATIONSHIP_TYPES.header
          : RELATIONSHIP_TYPES.footer,
      target: relativeTarget(targetDocPath, newPartPath),
    });
    newOverrides.push({
      partName: `/${newPartPath}`,
      contentType:
        ref.family === "header" ? HEADER_CONTENT_TYPE : FOOTER_CONTENT_TYPE,
    });

    const refTag =
      ref.family === "header" ? "w:headerReference" : "w:footerReference";
    newSectPrRefs.push(
      `<${refTag} w:type="${ref.type}" r:id="${escapeXmlAttribute(newRId)}"/>`,
    );

    if (ref.family === "header") {
      copiedHeaders += 1;
    } else {
      copiedFooters += 1;
    }
    if (ref.type === "even") {
      copiedEven = true;
    }
  }

  if (newSectPrRefs.length === 0) {
    return Result.ok({
      docx: document,
      applied: false,
      reason: "letterhead_has_no_headers",
      copiedParts: { headers: 0, footers: 0, media: 0 },
    });
  }

  // Extract page setup elements from letterhead's sectPr.
  const lhPgSz = findChildByLocalName(lhSectPr, "pgSz");
  const lhPgMar = findChildByLocalName(lhSectPr, "pgMar");
  const lhTitlePg = findChildByLocalName(lhSectPr, "titlePg");
  const lhPgSzXml = lhPgSz ? extractElementSlice(lhDocXml, lhPgSz) : null;
  const lhPgMarXml = lhPgMar ? extractElementSlice(lhDocXml, lhPgMar) : null;
  const lhTitlePgXml = lhTitlePg
    ? extractElementSlice(lhDocXml, lhTitlePg)
    : null;

  // Build updated document.xml by splicing target's body sectPr.
  let updatedDocXml = targetDocXml;
  if (targetSectPr) {
    const sectRange = getXmlSourceRange(targetSectPr);
    if (!sectRange) {
      return Result.err(
        new LetterheadError({
          code: LETTERHEAD_ERROR_CODES.invalidDocument,
          message: "Could not locate section properties in target document",
        }),
      );
    }

    const splices: XmlSplice[] = [];
    const removeLocals = new Set<string>([
      "headerReference",
      "footerReference",
    ]);
    if (lhPgSzXml) removeLocals.add("pgSz");
    if (lhPgMarXml) removeLocals.add("pgMar");
    if (lhTitlePgXml) removeLocals.add("titlePg");

    for (const child of elementChildren(targetSectPr)) {
      if (removeLocals.has(getLocalName(child.name ?? ""))) {
        const range = getXmlSourceRange(child);
        if (range) {
          splices.push({ start: range.start, end: range.end, newXml: "" });
        }
      }
    }

    const sectSlice = targetDocXml.slice(sectRange.start, sectRange.end);
    const isSelfClosing = /\/>$/u.test(sectSlice);
    if (isSelfClosing) {
      const inner = [
        ...newSectPrRefs,
        ...(lhPgSzXml ? [lhPgSzXml] : []),
        ...(lhPgMarXml ? [lhPgMarXml] : []),
        ...(lhTitlePgXml ? [lhTitlePgXml] : []),
      ].join("");
      const openTag = sectSlice.slice(0, -2);
      updatedDocXml =
        spliceXml(targetDocXml, [
          {
            start: sectRange.start,
            end: sectRange.end,
            newXml: `${openTag}>${inner}</w:sectPr>`,
          },
        ]) ?? targetDocXml;
    } else {
      const openTagEnd = targetDocXml.indexOf(">", sectRange.start);
      const closeTagStart = targetDocXml.lastIndexOf("</", sectRange.end);
      if (openTagEnd !== -1 && closeTagStart !== -1) {
        splices.push({
          start: openTagEnd + 1,
          end: openTagEnd + 1,
          newXml: newSectPrRefs.join(""),
        });
        const appended = [
          ...(lhPgSzXml ? [lhPgSzXml] : []),
          ...(lhPgMarXml ? [lhPgMarXml] : []),
          ...(lhTitlePgXml ? [lhTitlePgXml] : []),
        ].join("");
        if (appended) {
          splices.push({
            start: closeTagStart,
            end: closeTagStart,
            newXml: appended,
          });
        }
      }
      updatedDocXml = spliceXml(targetDocXml, splices) ?? targetDocXml;
    }
  } else {
    const bodyCloseIdx = targetDocXml.lastIndexOf("</w:body>");
    if (bodyCloseIdx === -1) {
      return Result.err(
        new LetterheadError({
          code: LETTERHEAD_ERROR_CODES.invalidDocument,
          message: "Target document is missing closing </w:body> tag",
        }),
      );
    }
    const sectInner = [
      ...newSectPrRefs,
      ...(lhPgSzXml ? [lhPgSzXml] : []),
      ...(lhPgMarXml ? [lhPgMarXml] : []),
      ...(lhTitlePgXml ? [lhTitlePgXml] : []),
    ].join("");
    updatedDocXml = `${targetDocXml.slice(0, bodyCloseIdx)}<w:sectPr>${sectInner}</w:sectPr>${targetDocXml.slice(bodyCloseIdx)}`;
  }

  targetZip.set(targetDocPath, updatedDocXml);
  targetZip.set(
    targetDocRelsPath,
    appendRelationships(targetDocRelsXml, newDocRels),
  );

  const contentTypesEntry = targetZip.entry(CONTENT_TYPES_PATH);
  if (contentTypesEntry) {
    const contentTypesXml = await contentTypesEntry.text();
    targetZip.set(
      CONTENT_TYPES_PATH,
      updateContentTypes(contentTypesXml, newOverrides, newExtensions),
    );
  }

  await copyMissingStyles({
    targetZip,
    targetDocPath,
    letterheadZip: lhZip,
    letterheadDocPath: lhDocPath,
    referencedStyleIds,
  });

  if (copiedEven) {
    await ensureEvenAndOddHeadersSetting({
      targetZip,
      targetDocPath,
      letterheadZip: lhZip,
      letterheadDocPath: lhDocPath,
    });
  }

  const output = await targetZip.generate();
  return Result.ok({
    docx: output,
    applied: true,
    copiedParts: {
      headers: copiedHeaders,
      footers: copiedFooters,
      media: copiedMediaMap.size,
    },
  });
};
