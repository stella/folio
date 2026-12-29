import { Result } from "better-result";

import { readXml, scanStreamingXmlElements } from "@stll/docx-core/xml";
import { type ZipArchive, ZipError } from "@stll/docx-core/zip";

import type { BoundNode } from "../docx/boundControlValues";
import { readContentTypes } from "../docx/contentTypeRegistry";
import { isWordprocessingElement } from "../docx/ensureParaIds";
import { capturedRootName } from "../docx/verbatimCapture";
import {
  findWordprocessingChild,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getTextContent,
  parseBooleanElement,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "../docx/xmlParser";
import type { Document, SdtProperties } from "../types/document";
import type { BoundControlChanges } from "./boundControlChanges";
import {
  type BoundControl,
  collectBoundControls,
  DATA_BINDING,
  holdsSuggestedText,
  REPEATING_KINDS,
  shownTextOf,
} from "./boundControls";

const MAIN = "word/document.xml";
const MAX_SCAN_BYTES = 32 * 1024 * 1024;
const wordValue = (element: XmlElement) =>
  getAttributeByNamespaceUri(element, WORDPROCESSINGML_NAMESPACE_URIS, "val");

// The opening refresh may have replaced the cached display with the store.
// Compare the proposal in the original package, before that refresh.
const displayed = (content: XmlElement): string => {
  const parts: string[] = [];
  const visit = (item: XmlElement) => {
    if (
      isWordprocessingElement(item, "del") ||
      isWordprocessingElement(item, "moveFrom")
    )
      return;
    if (isWordprocessingElement(item, "t")) parts.push(getTextContent(item));
    else for (const child of getChildElements(item)) visit(child);
  };
  visit(content);
  return parts.join("");
};

const bodyField = (root: XmlElement) => {
  const body = findWordprocessingChild(root, "body");
  for (const block of getChildElements(body)) {
    const candidates = isWordprocessingElement(block, "p")
      ? getChildElements(block)
      : [block];
    for (const field of candidates) {
      if (!isWordprocessingElement(field, "sdt")) continue;
      const props = findWordprocessingChild(field, "sdtPr");
      if (!findWordprocessingChild(props, DATA_BINDING)) continue;
      const lock = findWordprocessingChild(props, "lock");
      const mark = findWordprocessingChild(props, "showingPlcHdr");
      const content = findWordprocessingChild(field, "sdtContent");
      if (
        !content ||
        !findWordprocessingChild(props, "text") ||
        (lock && wordValue(lock) !== "unlocked") ||
        (mark && parseBooleanElement(mark))
      )
        return;
      return displayed(content);
    }
  }
  return undefined;
};

// Count raw descriptors, including markup not projected into editable stories.
// A second descriptor excludes the package regardless of XPath or namespace aliases.
const scan = async (zip: ZipArchive) => {
  const registry = await zip.entry("[Content_Types].xml")?.text();
  if (!registry) return;
  const types = readContentTypes(registry);
  let remaining = MAX_SCAN_BYTES;
  const bindings = bindingInventory();
  let stores = 0;
  let text: string | undefined;
  const paths = new Set<string>();
  const prompts = new Set<string>();
  const count = ({ element }: { element: XmlElement }) => {
    const name = getLocalName(element.name);
    bindings.include(name);
    if (name === "datastoreItem") stores++;
  };
  for (const entry of zip.entries()) {
    const path = entry.path.toLowerCase();
    if (paths.has(path)) return;
    paths.add(path);
    if (path.endsWith("/")) continue;
    const type = types.contentTypeOf(entry.path)?.toLowerCase();
    if (
      !path.endsWith(".xml") &&
      !path.endsWith(".rels") &&
      !type?.endsWith("xml")
    ) {
      if (!type || type.includes("wordprocessingml")) return;
      continue;
    }
    remaining -= entry.size;
    if (remaining < 0) return;
    // oxlint-disable-next-line no-await-in-loop -- inflate one bounded part at a time
    const xml = await entry.text();
    if (path === MAIN || xml.includes("glossaryDocument")) {
      const read = readXml(xml, { conformance: "ooxml", visitElement: count });
      if (read.status !== "parsed" || !read.value) return;
      const root = getChildElements(read.value).at(0);
      if (!root) return;
      if (path === MAIN) text = bodyField(root);
      else {
        const parts = findWordprocessingChild(root, "docParts");
        if (!parts) return;
        for (const part of getChildElements(parts))
          prompts.add(displayed(part));
      }
    } else if (scanStreamingXmlElements(xml, count).status !== "scanned")
      return;
    if (bindings.ambiguous() || stores > 1) return;
  }
  if (
    !bindings.onlyOne() ||
    stores !== 1 ||
    text === undefined ||
    prompts.has(text)
  )
    return;
  return { text, prompts };
};

// Opening can keep an unreadable optional part as opaque bytes. Cache the
// absence of proof in that case, so later saves can still preserve the part.
export const scanSingleBodyField = async (zip: ZipArchive) => {
  const result = await Result.tryPromise({
    try: () => scan(zip),
    catch: (cause) => cause,
  });
  if (result.isOk()) return result.value;
  if (result.error instanceof ZipError) return undefined;
  throw result.error;
};

const scans = new WeakMap<object, ReturnType<typeof scanSingleBodyField>>();

const bindingInventory = () => {
  let count = 0;
  let repeating = false;
  const include = (name: string | undefined) => {
    if (name === DATA_BINDING) count++;
    if (name && REPEATING_KINDS.includes(name)) repeating = true;
  };
  return {
    include,
    ambiguous: () => repeating || count > 1,
    onlyOne: () => !repeating && count === 1,
  };
};

// Include unprojected descriptors on repeating sections and in comments.
export const liveBindings = () => {
  const inventory = bindingInventory();
  const visit = ({ preserved }: SdtProperties) => {
    for (const child of preserved?.children ?? [])
      inventory.include(capturedRootName(child.xml));
  };
  return { visit, onlyOne: inventory.onlyOne };
};

type ProposalOptions = {
  live: ReturnType<typeof liveBindings>;
  zip: ZipArchive;
  document: Document;
  changes: BoundControlChanges;
  controls: readonly BoundControl[];
  nodeOf: (binding: string) => BoundNode | undefined;
};

export const singleBoundProposal = async ({
  zip,
  document,
  changes,
  controls,
  nodeOf,
  live,
}: ProposalOptions) => {
  const { localPackage } = changes;
  if (!localPackage) return;
  // A pasted copy can precede the original and carry its own edits.
  const candidate = controls.find(({ key }) => {
    const record = changes.records.get(key);
    return record?.proposalChanged && record.added === undefined;
  });
  if (!candidate) return;
  const record = changes.records.get(candidate.key);
  const node = nodeOf(candidate.binding);
  const props = candidate.properties[0];
  if (
    !record ||
    record.prompt !== undefined ||
    !node ||
    node.attribute !== undefined ||
    candidate.access !== "written" ||
    props.showingPlaceholder ||
    (props.lock && props.lock !== "unlocked") ||
    (record.suggested ?? record.base) !== node.value ||
    (record.base === "" && !record.suggested)
  )
    return;
  // More than one branch can make an unindexed XPath select several leaves.
  let leaf = node.store.root;
  for (
    let children = getChildElements(leaf);
    children.length > 0;
    children = getChildElements(leaf)
  ) {
    const [child] = children;
    if (!child || children.length !== 1) return;
    leaf = child;
  }
  const pending = scans.get(localPackage.key) ?? scanSingleBodyField(zip);
  scans.set(localPackage.key, pending);
  const source = await pending;
  if (!source || source.text !== node.value || source.prompts.has(record.base))
    return;
  const shown = shownTextOf(candidate);
  if (source.prompts.has(shown)) return;
  const body = document.package.document.content;
  const direct = body.some(
    (block) =>
      block === candidate.records[0] ||
      (block.type === "paragraph" &&
        block.content.some((item) => item === candidate.records[0])),
  );
  for (const comment of document.package.document.comments ?? [])
    collectBoundControls(comment.content, live.visit);
  if (
    !live.onlyOne() ||
    localPackage.structure === "changed" ||
    controls.length !== 1 ||
    changes.removed.length ||
    candidate.suggestion ||
    !direct
  )
    return { type: "shared", control: candidate, shown } as const;
  if (!holdsSuggestedText(candidate) && record.suggested === undefined) return;
  return { type: "single", control: candidate, shown } as const;
};
