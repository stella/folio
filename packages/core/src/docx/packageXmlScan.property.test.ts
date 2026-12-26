/**
 * The single reading of a package answers what the readers it replaced
 * answered, each walking the parts for itself: they stand here as the oracle.
 */
import { panic, Result } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  IMPORTED_ID_COLLISION_KINDS,
  type ImportedIdCollisionKind,
  PARSE_WARNING_CODES,
} from "@stll/docx-core/model";
import {
  malformedXmlReferenceError,
  scanStreamingXmlElements,
} from "@stll/docx-core/xml";
import { resolveNamespaceUri } from "@stll/docx-core/xml/namespaces";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { canonicalHexId } from "../utils/hexId";
import { sliceText } from "../utils/sliceText";
import { normalizeBookmarkIds } from "./bookmarkIdNormalization";
import {
  assignPackageParaIds,
  collectExistingParaIds,
  EnsureParaIdsError,
  packageStoryParts,
} from "./ensureParaIds";
import { sharedIdsInParts } from "./ensureUniqueRevisionIds";
import {
  diagnoseImportedIdCollisions,
  IMPORTED_ID_COLLISION_REGISTRY,
} from "./importedIdCollisions";
import { normalizeImportedNumericIds } from "./numericIdNormalization";
import {
  PACKAGE_RELATIONSHIPS_PART,
  packageRelationshipsRoot,
} from "./packageRelationshipsRoot";
import { scanPackageXml } from "./packageXmlScan";
import {
  commentParaIdAttribute,
  paraIdAttribute,
  textIdAttribute,
} from "./paraIdAttribute";
import { createParseWarningCollector, type ParseContext } from "./parseContext";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { diagnoseReviewProvenance } from "./reviewProvenanceDiagnostics";
import { reviewProvenanceIssue } from "./reviewResolutionProvenance";
import { toTransitionalNamespaceUri } from "./transitionalSpelling";
import {
  findAttributeByNamespaceUri,
  getLocalName,
  getNamespaceUri,
  NAMESPACES,
  parseXml,
  resolveAttributeNamespaceUri,
  selectAlternateContentBranch,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(30_000));

// --- The replaced readers, as they were -------------------------------------

const isCompatibilityElement = (element: XmlElement, name: string) =>
  getNamespaceUri(element) === NAMESPACES.mc &&
  getLocalName(element.name) === name;

const scanSelectedStreamingXmlElements = (
  xml: string,
  visitor: Parameters<typeof scanStreamingXmlElements>[1],
):
  | {
      status: "unsupported";
    }
  | {
      status: "scanned";
    } => {
  if (!xml.includes("AlternateContent"))
    return scanStreamingXmlElements(xml, visitor);
  const alternatives = new Map<number, XmlElement>();
  const positions = new WeakMap<XmlElement, number>();
  const scanned = scanStreamingXmlElements(
    xml,
    ({ element, parent, nameEnd }) => {
      positions.set(element, nameEnd);
      if (isCompatibilityElement(element, "AlternateContent")) {
        element.elements = [];
        alternatives.set(nameEnd, element);
      }
      if (!parent || !isCompatibilityElement(parent, "AlternateContent"))
        return;
      parent.elements?.push(element);
    },
  );
  if (scanned.status === "unsupported") return scanned;
  const selectedPositions = new Map<number, number | undefined>();
  for (const [position, alternative] of alternatives) {
    const selected = selectAlternateContentBranch(alternative);
    selectedPositions.set(
      position,
      selected === undefined ? undefined : positions.get(selected),
    );
  }
  const active = new WeakMap<XmlElement, boolean>();
  return scanStreamingXmlElements(xml, (entry) => {
    const { element, parent, nameEnd } = entry;
    positions.set(element, nameEnd);
    let included = parent === undefined || active.get(parent) === true;
    if (parent && isCompatibilityElement(parent, "AlternateContent")) {
      included &&=
        nameEnd === selectedPositions.get(positions.get(parent) ?? -1);
    }
    active.set(element, included);
    if (included) visitor(entry);
  });
};

const paragraphIdentityForKind = (
  kind: ImportedIdCollisionKind,
  element: XmlElement,
) => {
  switch (kind) {
    case IMPORTED_ID_COLLISION_KINDS.paraId:
      return element.name !== undefined && getLocalName(element.name) === "p"
        ? paraIdAttribute(element)
        : commentParaIdAttribute(element);
    case IMPORTED_ID_COLLISION_KINDS.textId:
      return textIdAttribute(element);
    default:
      return undefined;
  }
};

type CollisionRule =
  (typeof IMPORTED_ID_COLLISION_REGISTRY)[ImportedIdCollisionKind];
const COLLISION_RULES: readonly CollisionRule[] = Object.values(
  IMPORTED_ID_COLLISION_REGISTRY,
);
const IDENTITY_NAMES = new Set(COLLISION_RULES.map((rule) => rule.attribute));

const IDENTITY_ASSIGNMENT = new RegExp(
  `(?:${[...IDENTITY_NAMES].map((name) => name.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")).join("|")})\\s*=`,
  "u",
);

const RULES_BY_LOCAL_NAME: ReadonlyMap<
  string,
  readonly { rule: CollisionRule; namespaces: ReadonlySet<string> }[]
> = (() => {
  const index = new Map<
    string,
    { rule: CollisionRule; namespaces: Set<string> }[]
  >();
  for (const rule of COLLISION_RULES) {
    for (const site of rule.sites) {
      for (const localName of site.elements) {
        let rules = index.get(localName);
        if (rules === undefined) {
          rules = [];
          index.set(localName, rules);
        }
        let entry = rules.find((candidate) => candidate.rule === rule);
        if (entry === undefined) {
          entry = { rule, namespaces: new Set() };
          rules.push(entry);
        }
        entry.namespaces.add(site.namespace);
      }
    }
  }
  return index;
})();

const normalizedIdentity = (
  value: string,
  encoding: CollisionRule["encoding"],
): string | undefined => {
  if (encoding === "string") return value;
  if (encoding === "hex")
    return /^[0-9a-f]{8}$/iu.test(value) ? value.toUpperCase() : undefined;
  const spelling = value.trim();
  if (!/^[+-]?\d+$/u.test(spelling)) return undefined;
  const digits = spelling.replace(/^[+-]?0*/u, "");
  return digits === ""
    ? "0"
    : `${spelling.startsWith("-") ? "-" : ""}${digits}`;
};

const oldImportedIdCollisions = (
  parts: ReadonlyMap<string, string>,
  context: ParseContext,
): void => {
  const packageSeen = new Map<string, { part: string; offset: number }>();
  for (const [part, xml] of parts) {
    if (!IDENTITY_ASSIGNMENT.test(xml)) continue;
    const partSeen = new Map<string, { part: string; offset: number }>();
    const scoped = context.scoped({ part });
    scanSelectedStreamingXmlElements(
      xml,
      ({ element, attributeValueSpans }) => {
        if (element.name === undefined) return;
        const candidates = RULES_BY_LOCAL_NAME.get(getLocalName(element.name));
        if (candidates === undefined) return;
        const namespace = toTransitionalNamespaceUri(
          getNamespaceUri(element) ?? "",
        );
        for (const { rule, namespaces } of candidates) {
          const kind = rule.kind;
          if (!namespaces.has(namespace)) continue;
          const paragraphIdentity = paragraphIdentityForKind(kind, element);
          const seen = rule.scope === "package" ? packageSeen : partSeen;
          for (const [name, rawValue] of Object.entries(
            element.attributes ?? {},
          )) {
            if (getLocalName(name) !== rule.attribute || rawValue === undefined)
              continue;
            const colon = name.indexOf(":");
            const attributeNamespace =
              colon < 0
                ? null
                : toTransitionalNamespaceUri(
                    resolveNamespaceUri(
                      element.namespaceScope,
                      name.slice(0, colon),
                    ) ?? "",
                  );
            const value = String(rawValue);
            if (rule.encoding === "hex") {
              if (canonicalHexId(value) !== paragraphIdentity) continue;
            } else if (attributeNamespace !== rule.attributeNamespace) continue;
            const identity = normalizedIdentity(value, rule.encoding);
            if (identity === undefined) continue;
            const key = `${kind}:${identity}`;
            const span = attributeValueSpans.get(name);
            if (span === undefined)
              panic("Missing imported identity source span");
            const offset = span.start;
            const first = seen.get(key);
            if (first === undefined) {
              seen.set(key, { part, offset });
              break;
            }
            scoped.warn({
              code: PARSE_WARNING_CODES.duplicateImportedId,
              identityKind: kind,
              element: element.name,
              at: `offset ${offset}`,
              value,
              detail: `${kind} identity repeats the definition at offset ${first.offset} in ${first.part}.`,
            });
            break;
          }
        }
      },
    );
  }
};

const QUOTED_VALUE_LIMIT = 200;

const oldReviewProvenance = (
  parts: ReadonlyMap<string, string>,
  context: ParseContext,
): void => {
  for (const [part, xml] of parts) {
    if (!xml.includes(FOLIO_REVIEW_HISTORY_NAMESPACE)) continue;
    const scoped = context.scoped({ part });
    scanStreamingXmlElements(xml, ({ element }) => {
      for (const [name, value] of Object.entries(element.attributes ?? {})) {
        if (
          !name.includes(":") ||
          name.startsWith("xmlns:") ||
          resolveAttributeNamespaceUri(element, name) !==
            FOLIO_REVIEW_HISTORY_NAMESPACE
        )
          continue;
        const encoded = String(value);
        const issue = reviewProvenanceIssue(getLocalName(name), encoded);
        if (issue === undefined) continue;
        scoped.warn({
          code: PARSE_WARNING_CODES.reviewProvenanceDropped,
          ...(element.name === undefined ? {} : { element: element.name }),
          value:
            encoded.length > QUOTED_VALUE_LIMIT
              ? `${sliceText({ text: encoded, units: "codeUnits", end: QUOTED_VALUE_LIMIT })}...`
              : encoded,
          detail:
            issue === "unsupportedVersion"
              ? `${getLocalName(name)}: unsupported version`
              : `${getLocalName(name)}: invalid value`,
        });
      }
    });
  }
};

const bookmarkIdentity = (element: XmlElement) => {
  if (!WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? ""))
    return null;
  const name = getLocalName(element.name);
  if (name !== "bookmarkStart" && name !== "bookmarkEnd") return null;
  const attribute = findAttributeByNamespaceUri(
    element,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "id",
  );
  if (!attribute) return null;
  const id = Number(attribute.value);
  if (!Number.isSafeInteger(id) || id < 0) return null;
  return { name, attribute: attribute.name, id };
};

const oldBookmarkIds = (
  parts: ReadonlyMap<string, string>,
): ReadonlyMap<string, string> => {
  const candidates = [...parts].filter(([, xml]) =>
    /bookmark(?:Start|End)/u.test(xml),
  );
  const reserved = new Set<number>();
  const repeated = new Set<string>();
  const markersByPart = new Map<
    string,
    {
      marker: NonNullable<ReturnType<typeof bookmarkIdentity>>;
      start: number;
      end: number;
    }[]
  >();
  for (const [path, xml] of candidates) {
    const starts = new Set<number>();
    const markers: {
      marker: NonNullable<ReturnType<typeof bookmarkIdentity>>;
      start: number;
      end: number;
    }[] = [];
    const scanned = scanSelectedStreamingXmlElements(
      xml,
      ({ element, attributeValueSpans }) => {
        const marker = bookmarkIdentity(element);
        if (!marker) return;
        const span = attributeValueSpans.get(marker.attribute);
        if (!span) panic("Missing bookmark identity source span");
        markers.push({ marker, ...span });
        reserved.add(marker.id);
        if (marker.name === "bookmarkStart") {
          if (starts.has(marker.id)) repeated.add(path);
          starts.add(marker.id);
        }
      },
    );
    // Unsupported syntax belongs to the regular XML parser's boundary.
    if (scanned.status === "unsupported") {
      repeated.delete(path);
      continue;
    }
    markersByPart.set(path, markers);
  }
  if (repeated.size === 0) return parts;
  // A bookmark shares its id space with revisions and every other
  // annotation; a part that does not scan may hold any id, so none is minted.
  const shared = sharedIdsInParts(parts);
  if (shared === undefined) return parts;
  for (const id of shared) reserved.add(id);
  let next = 0;
  const allocate = () => {
    while (reserved.has(next)) next += 1;
    const id = next++;
    reserved.add(id);
    return id;
  };
  const normalized = new Map(parts);
  for (const [path, xml] of candidates) {
    if (!repeated.has(path)) continue;
    const seen = new Set<number>();
    const open = new Map<number, { ids: number[]; cursor: number }>();
    const chunks: string[] = [];
    let cursor = 0;
    for (const { marker, start, end } of markersByPart.get(path) ?? []) {
      let id = marker.id;
      if (marker.name === "bookmarkStart") {
        if (seen.has(id)) id = allocate();
        seen.add(marker.id);
        let queue = open.get(marker.id);
        if (!queue) {
          queue = { ids: [], cursor: 0 };
          open.set(marker.id, queue);
        }
        queue.ids.push(id);
      } else {
        const queue = open.get(marker.id);
        const paired = queue?.ids.at(queue.cursor);
        if (paired !== undefined && queue) {
          id = paired;
          queue.cursor += 1;
        }
      }
      if (id === marker.id) continue;
      chunks.push(xml.slice(cursor, start), String(id));
      cursor = end;
    }
    chunks.push(xml.slice(cursor));
    normalized.set(path, chunks.join(""));
  }
  return normalized;
};

const MAIN_DOCUMENT_PART = "word/document.xml";

/** A paragraph open tag, under any prefix. */
const PARAGRAPH_OPEN_TAG = /<(?:[\w.-]+:)?p(?=[\s/>])[^>]*>/gu;
/** An id the parser keeps: eight hex digits, not all zero. */
const USABLE_PARA_ID = /:paraId\s*=\s*["'](?!0{8})[0-9A-Fa-f]{8}["']/u;
/**
 * A cell that may end without a paragraph, which it is then read with: one
 * that is empty, or whose last block may be a table (markers aside).
 */
const CELL_WITHOUT_LAST_PARAGRAPH =
  /<(?:[\w.-]+:)?tc(?:\s[^>]*)?\/>|<\/(?:[\w.-]+:)?(?:tbl|tcPr|sdt|customXml)>(?:\s*<(?:[\w.-]+:)?(?:bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|permStart|permEnd|proofErr)\b[^>]*\/>)*\s*<\/(?:[\w.-]+:)?tc>|<(?:[\w.-]+:)?tc(?:\s[^>]*)?>\s*<\/(?:[\w.-]+:)?tc>/u;

/**
 * Whether a story part may hold a paragraph without a usable id: one whose
 * open tag names none, or a cell whose paragraph is implied. A cheap
 * overestimate that lets a fully named package skip the assignment.
 */
const holdsUnnamedParagraph = (xml: string): boolean => {
  if (CELL_WITHOUT_LAST_PARAGRAPH.test(xml)) return true;
  for (const [tag] of xml.matchAll(PARAGRAPH_OPEN_TAG))
    if (!USABLE_PARA_ID.test(tag)) return true;
  return false;
};

/**
 * The gate is the old one. The assignment behind it is today's, reading the
 * parts for itself: without `readings` it takes the path it took before.
 */
const oldUnnamedIds = (
  allXml: ReadonlyMap<string, string>,
  documentRels: string | null,
): ReturnType<typeof assignPackageParaIds> => {
  const documentPartName = [...allXml.keys()].find(
    (name) => name.toLowerCase() === MAIN_DOCUMENT_PART,
  );
  if (documentPartName === undefined) return new Map();
  const { isTargetPart } = packageStoryParts({
    documentPartName,
    documentRels,
    entries: [...allXml.keys()],
  });
  // Most packages name every paragraph: then there is nothing to assign, and
  // reading each story part is skipped.
  const storyTexts = [...allXml].flatMap(([name, xml]) =>
    name === documentPartName || isTargetPart(name) ? [xml] : [],
  );
  if (!storyTexts.some(holdsUnnamedParagraph)) return new Map();
  const assigned = Result.try({
    try: () =>
      assignPackageParaIds({
        partTexts: allXml,
        documentPartName,
        isTargetPart,
      }),
    catch: (cause) => cause,
  });
  if (assigned.isOk()) return assigned.value;
  if (assigned.error instanceof EnsureParaIdsError) return new Map();
  throw assigned.error;
};

// --- Both openings, up to the tree the parse starts from ---------------------

type Opened = {
  warnings: unknown;
  parts: [string, string][];
  customXml: [string, string][];
  unnamed: unknown;
  paraIds: string[];
  tree: XmlElement;
};

const plainIds = (ids: ReturnType<typeof assignPackageParaIds>) =>
  [...ids].map(([part, { byOrdinal, paragraphs }]) => ({
    part,
    paragraphs,
    ids: [...byOrdinal],
  }));

/** The main part's text under any casing of its name; the last one counts. */
const documentText = (parts: ReadonlyMap<string, string>): string =>
  [...parts].findLast(
    ([name]) => name.toLowerCase() === MAIN_DOCUMENT_PART,
  )?.[1] ?? "";

const openAsBefore = (
  allXml: ReadonlyMap<string, string>,
  documentRels: string | null,
): Opened => {
  const parts = new Map(allXml);
  const customXml = new Map<string, string>();
  for (const [part, xml] of allXml) {
    const malformed = malformedXmlReferenceError(part, xml);
    if (malformed !== null) throw malformed;
    const path = part.toLowerCase();
    if (path.startsWith("customxml/")) {
      customXml.set(path, xml);
      parts.delete(part);
      continue;
    }
    if (path !== PACKAGE_RELATIONSHIPS_PART) continue;
    const relationships = packageRelationshipsRoot(part, xml);
    if (relationships.isErr()) throw relationships.error;
  }
  const collector = createParseWarningCollector();
  oldImportedIdCollisions(parts, collector.context);
  oldReviewProvenance(parts, collector.context);
  const unnamed = oldUnnamedIds(parts, documentRels);
  let repaired: XmlElement | undefined;
  const normalized = normalizeImportedNumericIds(oldBookmarkIds(parts), {
    onParsedDocument: (tree) => {
      repaired = tree;
    },
  });
  const paraIds = new Set<string>();
  for (const xml of normalized.values()) collectExistingParaIds(xml, paraIds);
  return {
    warnings: collector.warnings(),
    parts: [...normalized],
    customXml: [...customXml],
    unnamed: plainIds(unnamed),
    paraIds: [...paraIds].toSorted(),
    tree: repaired ?? parseXml(documentText(normalized)),
  };
};

const openInOneReading = (
  allXml: ReadonlyMap<string, string>,
  documentRels: string | null,
): Opened => {
  const parts = new Map(allXml);
  const scan = scanPackageXml(allXml, documentRels);
  for (const part of scan.customXmlParts) parts.delete(part);
  const collector = createParseWarningCollector();
  diagnoseImportedIdCollisions(scan, collector.context);
  diagnoseReviewProvenance(scan, collector.context);
  let normalized = normalizeBookmarkIds(parts, scan);
  scan.documentTree.keepOnlyIn(normalized);
  let repaired: XmlElement | undefined;
  if (scan.mayNeedNumericIdRepair)
    normalized = normalizeImportedNumericIds(normalized, {
      onParsedDocument: (tree) => {
        repaired = tree;
      },
    });
  repaired ??= scan.documentTree.take(documentText(normalized));
  const paraIds = new Set<string>();
  for (const ids of scan.heldParaIds(normalized).values())
    for (const id of ids) paraIds.add(id);
  return {
    warnings: collector.warnings(),
    parts: [...normalized],
    customXml: [...scan.customXml],
    unnamed: plainIds(scan.unnamedIds),
    paraIds: [...paraIds].toSorted(),
    tree: repaired ?? parseXml(documentText(normalized)),
  };
};

const outcome = (open: () => Opened) => {
  const opened = Result.try({ try: open, catch: (cause) => cause });
  if (opened.isOk()) return { opened: opened.value };
  const { error } = opened;
  // Every field of a refusal: its kind, part, place and message.
  return {
    refused:
      error instanceof Error
        ? { ...error, name: error.name, message: error.message }
        : error,
  };
};

// --- Generated packages ------------------------------------------------------

const DECLARATIONS = Object.entries({
  w: NAMESPACES.w,
  s: "http://purl.oclc.org/ooxml/wordprocessingml/main",
  w14: NAMESPACES.w14,
  wp: NAMESPACES.wp,
  mc: NAMESPACES.mc,
  frh: FOLIO_REVIEW_HISTORY_NAMESPACE,
})
  .map(([prefix, uri]) => ` xmlns:${prefix}="${uri}"`)
  .join("");

const LONG_REFERENCE = `&#${"0".repeat(40)}49;`;

/** Few ids, so they collide, in every spelling a reader may take for one. */
const numericId = fc.oneof(
  { weight: 12, arbitrary: fc.constantFrom("0", "1", "2", "3") },
  {
    weight: 1,
    arbitrary: fc.constantFrom(
      "&#49;",
      "&#x32;",
      LONG_REFERENCE,
      "01",
      " 2 ",
      "-0",
      "-1",
      "+1",
      "",
      "x",
      "00000000001",
      "4294967296",
      "99999999999999999999",
    ),
  },
);
const paraId = fc.oneof(
  {
    weight: 8,
    arbitrary: fc.constantFrom("0000000A", "0000000B", "0000000C", "0000000D"),
  },
  {
    weight: 1,
    arbitrary: fc.constantFrom(
      "00000000",
      "",
      "0000000a",
      "&#48;000000A",
      "0000000",
      "nothexid",
    ),
  },
);
const word = fc.constantFrom("w", "s");

const markup = fc.letrec<{ block: string; paragraph: string; inline: string }>(
  (tie) => ({
    inline: fc.oneof(
      { maxDepth: 3, depthSize: "small" },
      fc.constantFrom(
        "<w:r><w:t>text</w:t></w:r>",
        "<w:r><w:t>a &amp; b &#8212; c</w:t></w:r>",
        `<w:r><w:t>${LONG_REFERENCE}</w:t></w:r>`,
      ),
      fc
        .tuple(word, numericId, fc.constantFrom('"', "'"))
        .map(
          ([w, id, quote]) =>
            `<${w}:bookmarkStart ${w}:id=${quote}${id}${quote} ${w}:name="b"/>`,
        ),
      fc
        .tuple(word, numericId)
        .map(([w, id]) => `<${w}:bookmarkEnd ${w}:id="${id}"/>`),
      numericId.map(
        (id) =>
          `<w:r><w:drawing><wp:inline><wp:docPr id="${id}" name="d"/></wp:inline></w:drawing></w:r>`,
      ),
      fc
        .tuple(
          numericId,
          fc.constantFrom(
            "",
            ' frh:resolution="v99:bad"',
            ' frh:nothing="x"',
            ` frh:resolution="${"y".repeat(250)}"`,
          ),
          tie("inline"),
        )
        .map(
          ([id, provenance, inner]) =>
            `<w:ins w:id="${id}" w:author="A"${provenance}>${inner}</w:ins>`,
        ),
      // What a comment or a CDATA section spells is not markup.
      fc.constantFrom(
        '<!-- <w:bookmarkStart w:id="1"/> w14:paraId="0000000A" mc:AlternateContent -->',
        '<!-- <w:p> & &nbsp; <w:id w:val="99999999999"/> -->',
        '<w:r><w:t><![CDATA[<w:bookmarkStart w:id="1"/> & <w:p w14:paraId="0000000B"/>]]></w:t></w:r>',
      ),
      fc
        .tuple(tie("block"), tie("block"))
        .map(
          ([choice, fallback]) =>
            `<w:r>${alternatives(["Choice", choice], ["Fallback", fallback])}</w:r>`,
        ),
    ),
    paragraph: fc
      .tuple(
        word,
        fc.option(fc.tuple(paraId, fc.option(paraId, { nil: undefined })), {
          nil: undefined,
          freq: 6,
        }),
        fc.array(tie("inline"), { maxLength: 4 }),
      )
      .map(([w, ids, inner]) => {
        const text = ids?.[1] === undefined ? "" : ` w14:textId="${ids[1]}"`;
        const id = ids === undefined ? "" : ` w14:paraId="${ids[0]}"${text}`;
        return inner.length === 0
          ? `<${w}:p${id}/>`
          : `<${w}:p${id}>${inner.join("")}</${w}:p>`;
      }),
    block: fc.oneof(
      { maxDepth: 3, depthSize: "small" },
      { weight: 5, arbitrary: tie("paragraph") },
      {
        weight: 1,
        arbitrary: fc
          .array(
            fc.oneof(
              { weight: 3, arbitrary: tie("paragraph") },
              {
                weight: 1,
                arbitrary: fc.constantFrom(
                  "",
                  "<w:tbl/>",
                  "<w:sdt><w:sdtContent><w:tbl/></w:sdtContent></w:sdt>",
                ),
              },
              { weight: 1, arbitrary: tie("block") },
            ),
            { minLength: 1, maxLength: 3 },
          )
          .map(
            (cells) =>
              `<w:tbl><w:tr>${cells.map((cell) => (cell === "" ? "<w:tc/>" : `<w:tc>${cell}</w:tc>`)).join("")}</w:tr></w:tbl>`,
          ),
      },
      {
        weight: 2,
        arbitrary: fc
          .array(
            fc.tuple(
              fc.constantFrom("Choice", "Fallback", "Other"),
              tie("block"),
            ),
            { maxLength: 4 },
          )
          .map((branches) => alternatives(...branches)),
      },
    ),
  }),
);

const alternatives = (...branches: (readonly [string, string])[]): string =>
  `<mc:AlternateContent>${branches
    .map(([name, content]) => `<mc:${name}>${content}</mc:${name}>`)
    .join("")}</mc:AlternateContent>`;

const WIDE_CHILDREN = [
  '<w:p w14:paraId="0000000A"/>',
  '<w:bookmarkStart w:id="1" w:name="b"/>',
  '<mc:Other><w:p w14:paraId="0000000B"/></mc:Other>',
  '<mc:Fallback><w:bookmarkStart w:id="2" w:name="b"/></mc:Fallback>',
  '<mc:Choice><w:p w14:paraId="0000000A"/><w:bookmarkEnd w:id="1"/></mc:Choice>',
  '<mc:Choice><mc:AlternateContent><mc:Fallback><w:bookmarkStart w:id="1" w:name="b"/></mc:Fallback></mc:AlternateContent></mc:Choice>',
] as const;
/** An alternative with far more children than the schema's few, most of them no branch. */
const wideAlternative = fc
  .array(fc.constantFrom(...WIDE_CHILDREN), { minLength: 10, maxLength: 60 })
  .map(
    (children) =>
      `<mc:AlternateContent>${children.join("")}</mc:AlternateContent>`,
  );

/** What a slightly broken file holds, put between two tags of a part. */
const INSIDE_BREAKS = [
  "&",
  "a & b",
  "&;",
  "<w:t>&</w:t>",
  '<w:t w:val="&"/>',
  '<w:bookmarkStart w:id="1" w:name="a & b"/>',
  `<w:t>${LONG_REFERENCE}</w:t>`,
  "<bad>",
  "</bad>",
  "<bad></worse>",
  "<w:t w:val=1/>",
  "<w:t",
  "<!--",
  "<![CDATA[",
  "<!-- AlternateContent --></bad>",
  "&nbsp;",
  "&#0;",
  '<w:t w:val="&#X41;"/>',
  "<unbound:tag/>",
  '<a:graphic x="1"/>',
] as const;
const OUTSIDE_BREAKS = [
  "x",
  "&",
  "&nbsp;",
  "<![CDATA[x]]>",
  "<!-- x -->",
  "<w:second/>",
  "</w:second>",
] as const;

type Break = {
  at: number;
  inside: string | undefined;
  outside: string | undefined;
};
const breakage: fc.Arbitrary<Break> = fc.record({
  at: fc.nat({ max: 1000 }),
  inside: fc.option(fc.constantFrom(...INSIDE_BREAKS), { nil: undefined }),
  outside: fc.option(fc.constantFrom(...OUTSIDE_BREAKS), {
    nil: undefined,
    freq: 2,
  }),
});

const applyBreak = (xml: string, { at, inside, outside }: Break): string => {
  let broken = xml;
  if (inside !== undefined) {
    const gaps = [...xml.matchAll(/></gu)].map(({ index }) => index + 1);
    const gap = gaps.at(at % Math.max(1, gaps.length)) ?? 0;
    broken = `${xml.slice(0, gap)}${inside}${xml.slice(gap)}`;
  }
  if (outside === undefined) return broken;
  return at % 2 === 0 ? `${outside}${broken}` : `${broken}${outside}`;
};

const PART_ROOTS = {
  "word/document.xml": "w:document",
  "word/header1.xml": "w:hdr",
  "extra/story.xml": "w:ftr",
  "word/footnotes.xml": "w:footnotes",
  "word/comments.xml": "w:comments",
  "word/glossary/document.xml": "w:glossaryDocument",
  "customXml/item1.xml": "store",
} as const;
const OTHER_PARTS = [
  "word/header1.xml",
  "extra/story.xml",
  "word/footnotes.xml",
  "word/comments.xml",
  "word/glossary/document.xml",
  "customXml/item1.xml",
] as const satisfies readonly (keyof typeof PART_ROOTS)[];

const relationshipsXml = (...entries: (readonly [string, string])[]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries
    .map(
      ([type, target], index) =>
        `<Relationship Id="rId${index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`,
    )
    .join("")}</Relationships>`;
const PACKAGE_RELS = relationshipsXml(["officeDocument", "word/document.xml"]);
const DOCUMENT_RELS = relationshipsXml(
  ["header", "header1.xml"],
  ["footer", "../extra/story.xml"],
);

const packageOf = (broken: fc.Arbitrary<Break | undefined>) =>
  fc
    .record({
      parts: fc.subarray([...OTHER_PARTS]).chain((names) =>
        fc.tuple(
          ...["word/document.xml" as const, ...names].map((name) =>
            fc.record({
              name: fc.constant(name),
              cased: fc.constantFrom(
                (part: string) => part,
                (part: string) => part,
                (part: string) => part.replace(/^./u, (c) => c.toUpperCase()),
                (part: string) => part.toUpperCase(),
              ),
              mark: fc.constantFrom("", "", "\uFEFF"),
              newline: fc.constantFrom("", "\r\n", "\r", "\n"),
              blocks: fc.array(
                fc.oneof(
                  { weight: 12, arbitrary: markup.block },
                  { weight: 1, arbitrary: wideAlternative },
                ),
                { maxLength: 5 },
              ),
              broken,
            }),
          ),
        ),
      ),
      packageRels: fc.oneof(
        { weight: 20, arbitrary: fc.constant(PACKAGE_RELS) },
        {
          weight: 1,
          arbitrary: fc.constantFrom("", "<other/>", `${PACKAGE_RELS}&nbsp;`),
        },
      ),
      relsAt: fc.nat({ max: 7 }),
      documentRels: fc.constantFrom(DOCUMENT_RELS, null),
      order: fc.boolean(),
    })
    .map(({ parts, packageRels, relsAt, documentRels, order }) => {
      const entries = parts.map(
        ({
          name,
          cased,
          mark,
          newline,
          blocks,
          broken: edit,
        }): [string, string] => {
          const root = PART_ROOTS[name];
          const xml = `${mark}<?xml version="1.0"?>${newline}<${root}${DECLARATIONS}>${blocks.join(newline)}${newline}</${root}>${newline}`;
          return [
            cased(name),
            edit === undefined ? xml : applyBreak(xml, edit),
          ];
        },
      );
      if (order) entries.reverse();
      entries.splice(relsAt, 0, [PACKAGE_RELATIONSHIPS_PART, packageRels]);
      return { allXml: new Map(entries), documentRels };
    });

const sameAsBefore = ({
  allXml,
  documentRels,
}: {
  allXml: ReadonlyMap<string, string>;
  documentRels: string | null;
}) => {
  expect(outcome(() => openInOneReading(allXml, documentRels))).toEqual(
    outcome(() => openAsBefore(allXml, documentRels)),
  );
};

test("one reading of a well-formed package answers what every reader read for itself", async () => {
  await assertProperty(
    fc.property(packageOf(fc.constant(undefined)), sameAsBefore),
    {
      id: "one reading of a well-formed package equals the separate readings",
    },
  );
});

test("one reading of a broken package stops, reports and refuses where the separate readings did", async () => {
  await assertProperty(
    fc.property(
      packageOf(fc.option(breakage, { nil: undefined, freq: 1 })),
      sameAsBefore,
    ),
    { id: "one reading of a broken package equals the separate readings" },
  );
});

test.each([...INSIDE_BREAKS, ...OUTSIDE_BREAKS])(
  "a part broken by %p reads as before",
  (piece) => {
    const facts = (id: string) =>
      `<w:p w14:paraId="0000000A"><w:bookmarkStart w:id="${id}" w:name="b"/><w:ins w:id="${id}" frh:resolution="v99:bad"/><w:bookmarkEnd w:id="${id}"/></w:p>`;
    for (const name of [
      "word/document.xml",
      "extra/story.xml",
      "word/glossary/document.xml",
    ] as const)
      for (const id of ["1", "&#49;", "99999999999"])
        for (const alternate of ["", alternatives(["Choice", facts(id)])])
          for (const place of ["before", "middle", "after"] as const) {
            const root = PART_ROOTS[name];
            const at = (here: typeof place) => (here === place ? piece : "");
            const broken = `${at("before")}<${root}${DECLARATIONS}>${facts(id)}${facts(id)}${at("middle")}${facts(id)}${alternate}</${root}>${at("after")}`;
            const sound = `<w:document${DECLARATIONS}>${facts("2")}</w:document>`;
            sameAsBefore({
              allXml: new Map([
                ["word/document.xml", sound],
                [name, broken],
              ]),
              documentRels: DOCUMENT_RELS,
            });
          }
  },
);
