/**
 * The one reading of a package's XML parts ahead of the parse. It refuses
 * what opening refuses, builds the tree of the main part, and records what
 * the diagnostics and repairs ahead of the parse need, so none of them reads
 * a part again. Each fact's rule stays with the module that uses it.
 */
import {
  malformedXmlReferenceError,
  mayReadDifferentlyTolerant,
  readXml,
  scanStreamingXmlElements,
} from "@stll/docx-core/xml";

import { type AlternateBranch, alternateBranches } from "./alternateBranches";
import {
  type BookmarkMarker,
  bookmarkMarker,
  isBookmarkIdAttribute,
  mayHoldBookmarks,
} from "./bookmarkIdNormalization";
import { isWordprocessingElement } from "./cellParagraphs";
import {
  heldParaIdsByPart,
  spellingCollector,
  type StoryPartReading,
} from "./ensureParaIds";
import {
  type ImportedIdDefinition,
  importedIdDefinitions,
  isImportedIdAttribute,
  mayDefineImportedIds,
} from "./importedIdCollisions";
import { type MainDocumentTree, mainDocumentTree } from "./mainDocumentTree";
import { mayNeedNumericIdRepair } from "./numericIdNormalization";
import {
  PACKAGE_RELATIONSHIPS_PART,
  packageRelationshipsRoot,
} from "./packageRelationshipsRoot";
import {
  type PackageUnnamedParagraphIds,
  unnamedPackageParagraphIds,
  unnamedStoryOf,
} from "./packageUnnamedParagraphIds";
import {
  type DroppedReviewProvenance,
  droppedReviewProvenance,
  mayHoldReviewProvenance,
} from "./reviewProvenanceDiagnostics";
import { getLocalName, type XmlElement } from "./xmlParser";

const CUSTOM_XML_PREFIX = "customxml/";
const MAIN_DOCUMENT_PART = "word/document.xml";
/** Every part with an `mc:AlternateContent` holds this, whatever its prefix. */
const ALTERNATE_CONTENT = "AlternateContent";

/** What one part holds, in document order. */
export type PartFacts = {
  /**
   * `stopped`: the `ooxml` rules refused the part. Its facts are those of the
   * tags before the place they stopped at.
   */
  readonly status: "read" | "stopped";
  readonly idDefinitions: readonly ImportedIdDefinition[];
  readonly bookmarks: readonly BookmarkMarker[];
  readonly droppedProvenance: readonly DroppedReviewProvenance[];
};

export type HeldParaIds = (
  parts: ReadonlyMap<string, string>,
) => ReadonlyMap<string, ReadonlySet<string>>;

export type PackageXmlScan = {
  /** The parts that may hold any fact, in package order. */
  readonly parts: ReadonlyMap<string, PartFacts>;
  /** Custom XML store texts, by lower-cased path. */
  readonly customXml: Map<string, string>;
  /** The store parts as the package names them. */
  readonly customXmlParts: readonly string[];
  /** Holds the main part's tree, if the part was read to its end. */
  readonly documentTree: MainDocumentTree;
  readonly mayNeedNumericIdRepair: boolean;
  /** Read from the parts as the package holds them, as `ensureParaIds` reads them. */
  readonly unnamedIds: PackageUnnamedParagraphIds;
  /**
   * Every paragraph id each part holds, collected at the first call from
   * `parts`: the package's own, repaired or not, for no repair changes one.
   */
  readonly heldParaIds: HeldParaIds;
};

type ReadPartOptions = {
  part: string;
  xml: string;
  build: "tree" | "facts";
  /** Whether the paragraph id assignment will ask for the part's spelling. */
  spell: boolean;
};

type PartReading = {
  facts: PartFacts;
  tree: XmlElement | undefined;
  spelling: StoryPartReading["spelling"] | undefined;
};

const isIdentityAttribute = ({
  elementName,
  attributeName,
}: {
  elementName: string;
  attributeName: string;
}): boolean => {
  const names = { elementLocalName: getLocalName(elementName), attributeName };
  return isImportedIdAttribute(names) || isBookmarkIdAttribute(names);
};

const readPart = ({
  part,
  xml,
  build,
  spell,
}: ReadPartOptions): PartReading => {
  const branches = xml.includes(ALTERNATE_CONTENT)
    ? alternateBranches()
    : undefined;
  const provenance = mayHoldReviewProvenance(xml);
  const collector = spell ? spellingCollector(xml, part) : undefined;
  const idDefinitions: ImportedIdDefinition[] = [];
  const bookmarks: BookmarkMarker[] = [];
  const droppedProvenance: DroppedReviewProvenance[] = [];
  const branchOf = new Map<
    ImportedIdDefinition | BookmarkMarker,
    AlternateBranch
  >();

  const visitElement: Parameters<typeof scanStreamingXmlElements>[1] = (
    entry,
  ) => {
    const { element, parent, attributeValueSpans } = entry;
    const localName = getLocalName(element.name);
    const tag = { element, localName, attributeValueSpans };
    const branch = branches?.enter(element, parent);
    for (const definition of importedIdDefinitions(tag)) {
      idDefinitions.push(definition);
      if (branch) branchOf.set(definition, branch);
    }
    const marker = bookmarkMarker(tag);
    if (marker) {
      bookmarks.push(marker);
      if (branch) branchOf.set(marker, branch);
    }
    if (provenance)
      for (const dropped of droppedReviewProvenance(element))
        droppedProvenance.push(dropped);
    if (collector) {
      if (
        (localName === "p" || localName === "tc") &&
        isWordprocessingElement(element, localName)
      )
        entry.trackSourceRange();
      collector.visitElement(entry);
    }
  };
  // The spelling reads where every attribute stands.
  const retainAttributeSpan = spell ? undefined : isIdentityAttribute;

  let tree: XmlElement | undefined;
  let status: PartFacts["status"] = "stopped";
  if (build === "tree") {
    const read = readXml(xml, {
      conformance: "ooxml",
      visitElement,
      retainAttributeSpan,
    });
    if (read.status === "parsed") {
      status = "read";
      tree = read.value;
    }
  } else if (
    scanStreamingXmlElements(xml, visitElement, undefined, retainAttributeSpan)
      .status === "scanned"
  )
    status = "read";

  // The branches a stopped part would be read by are unknown.
  const inReadBranch = (fact: ImportedIdDefinition | BookmarkMarker) => {
    if (branches === undefined) return true;
    if (status === "stopped") return false;
    const branch = branchOf.get(fact);
    return branch === undefined || branches.isRead(branch);
  };
  return {
    facts: {
      status,
      idDefinitions: idDefinitions.filter(inReadBranch),
      bookmarks: bookmarks.filter(inReadBranch),
      droppedProvenance,
    },
    tree,
    spelling: status === "read" ? collector?.finish() : undefined,
  };
};

const refuseMalformedReference = (part: string, xml: string): void => {
  const malformed = malformedXmlReferenceError(part, xml);
  if (malformed !== null) throw malformed;
};

/**
 * Read a package's XML parts once each, in package order.
 *
 * A part holding a reference XML refuses (an entity nothing declares, a
 * character XML does not allow) is not XML; it is refused whole, with its
 * place, before any reader takes a guess at it. So are broken package
 * relationships.
 *
 * The parts are read under the `ooxml` rules, which stop at a bare `&` and at
 * text outside the root. Opening accepts such a part: its facts end where the
 * rules stopped, and it has no tree here, so the parse reads it tolerantly.
 */
export const scanPackageXml = (
  allXml: ReadonlyMap<string, string>,
  documentRels: string | null,
): PackageXmlScan => {
  const customXml = new Map<string, string>();
  const customXmlParts: string[] = [];
  const texts = new Map<string, string>();
  for (const [part, xml] of allXml) {
    const path = part.toLowerCase();
    if (path.startsWith(CUSTOM_XML_PREFIX)) {
      customXml.set(path, xml);
      customXmlParts.push(part);
    } else texts.set(part, xml);
  }

  const story = unnamedStoryOf(texts, documentRels);
  const parts = new Map<string, PartFacts>();
  const readings = new Map<string, StoryPartReading>();
  const documentTree = mainDocumentTree();
  for (const [part, xml] of allXml) {
    if (!texts.has(part)) {
      refuseMalformedReference(part, xml);
      continue;
    }
    const path = part.toLowerCase();
    const isDocument = path === MAIN_DOCUMENT_PART;
    const spell =
      story !== undefined &&
      (part === story.documentPartName || story.isTargetPart(part));
    if (
      isDocument ||
      spell ||
      mayDefineImportedIds(xml) ||
      mayHoldBookmarks(xml) ||
      mayHoldReviewProvenance(xml)
    ) {
      const { facts, tree, spelling } = readPart({
        part,
        xml,
        build: isDocument || spell ? "tree" : "facts",
        spell,
      });
      // The `ooxml` rules accept no reference XML refuses.
      if (facts.status === "stopped") refuseMalformedReference(part, xml);
      parts.set(part, facts);
      if (tree && spelling) readings.set(part, { spelling, tree });
      if (isDocument) {
        if (tree && !mayReadDifferentlyTolerant(xml))
          documentTree.hold(xml, tree);
        else documentTree.drop();
      }
    } else refuseMalformedReference(part, xml);
    if (path === PACKAGE_RELATIONSHIPS_PART) {
      const relationships = packageRelationshipsRoot(part, xml);
      if (relationships.isErr()) throw relationships.error;
    }
  }

  let held: ReadonlyMap<string, ReadonlySet<string>> | undefined;
  const heldParaIds: HeldParaIds = (from) => (held ??= heldParaIdsByPart(from));
  return {
    parts,
    customXml,
    customXmlParts,
    documentTree,
    mayNeedNumericIdRepair: mayNeedNumericIdRepair(texts),
    unnamedIds:
      story === undefined
        ? new Map()
        : unnamedPackageParagraphIds({
            parts: texts,
            story,
            readings,
            heldParaIds: heldParaIds(texts),
          }),
    heldParaIds,
  };
};
