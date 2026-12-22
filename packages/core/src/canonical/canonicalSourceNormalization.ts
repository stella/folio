/**
 * Source spellings the canonical session reads in its own form, and gives back
 * as read while their story is unedited.
 *
 * Two spellings carry a meaning the session models another way:
 *
 * - A literal tab character in `w:t`, which a reader shows as a tab: the
 *   session's model spells a tab as `w:tab`, so the text is split around it.
 * - A story with no blocks (a header or a footer holding nothing), or one
 *   that ends in a table: a story ends with a paragraph, the one a caret goes
 *   in and the one a reader shows after a final table, so the session gives
 *   it an empty one: the body, headers, footers and notes alike (a table
 *   cell already reads the paragraph it implies).
 *
 * Both are the session's model only. Each normalized story keeps the blocks it
 * was read with, and a save of that story while it still holds what the
 * session opened with writes those blocks, so the part keeps its source bytes.
 * In an edited main story, unchanged blocks can still recover their source spelling.
 */

import { panic } from "better-result";

import type { BlockContent, Document, Paragraph, Run } from "@stll/docx-core";
import { foreignAttributesOf } from "@stll/docx-core/model";
import {
  documentStories,
  findStoryBody,
  type OpStory,
  packageParagraphIds,
  replaceStoryBody,
  storyLacksClosingParagraph,
  withBodyContent,
  withTextBoxesClosed,
} from "@stll/docx-core/ops";

import { keptMarkupIn, sameRelationship } from "../docx/copiedPackageParts";
import { capturedDocumentXml } from "../docx/headerFooterVerbatim";
import { visitDocumentStoryParagraphs } from "../docx/paragraphPropertySource";
import {
  readBodyNamespaceBindings,
  readRootNamespaceBindings,
  usedNamespacePrefixes,
} from "../docx/serializer/partNamespaces";
import { referencedNumIds } from "../docx/sessionListPruning";
import { sameSourceBlock } from "../docx/sourceBlockMatching";
import { referencedIds } from "../docx/storyRelationshipRehoming";
import { noteKeysReferencedIn } from "../prosemirror/noteReferenceReview";
import { canonicalJson } from "../utils/canonicalJson";

/** A story the session reads in its own form, with the blocks it was read with. */
type NormalizedStory = {
  story: OpStory;
  source: readonly BlockContent[];
  /** The ids of the paragraphs the session added, which no package names. */
  minted: readonly string[];
};

/** A normalized story, with what it held when the session opened. */
export type CanonicalSourceRestore = NormalizedStory & {
  opened: string;
};

const TAB = "\t";

/** The run content with each literal tab in its text spelled as a tab element. */
const tabSpelledContent = (content: Run["content"]): Run["content"] => {
  const out: Run["content"] = [];
  for (const item of content) {
    if (item.type !== "text" || !item.text.includes(TAB)) {
      out.push(item);
      continue;
    }
    item.text.split(TAB).forEach((part, index) => {
      if (index > 0) out.push({ type: "tab" });
      if (part !== "") out.push({ ...item, text: part });
    });
  }
  return out;
};

const withTabElements = (run: Run): Run =>
  run.content.some((item) => item.type === "text" && item.text.includes(TAB))
    ? { ...run, content: tabSpelledContent(run.content) }
    : run;

const isPlainRecord = (value: object): value is Record<string, unknown> => {
  const prototype: unknown = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
};

/**
 * `value` with every run's literal tabs spelled as tab elements, rebuilding
 * only what changes. A run sits at any depth of inline content (inside a
 * revision, a link, a field result, a content control), so the walk goes
 * through every plain record and array and leaves everything else as it is.
 */
const withRunTabElements = <T>(value: T): T => {
  if (typeof value !== "object" || value === null) return value;
  if (Array.isArray(value)) {
    let changed = false;
    const mapped = value.map((item: unknown) => {
      const next = withRunTabElements(item);
      if (next !== item) changed = true;
      return next;
    });
    // The mapped array holds the same element types as `value`.
    return (changed ? mapped : value) as T;
  }
  if (!isPlainRecord(value)) return value;
  const changes = new Map<string, unknown>();
  for (const [key, child] of Object.entries(value)) {
    const mapped = withRunTabElements(child);
    if (mapped !== child) changes.set(key, mapped);
  }
  // Spread keeps the record's symbol-keyed bindings.
  let next: Record<string, unknown> =
    changes.size === 0 ? value : { ...value, ...Object.fromEntries(changes) };
  if (next["type"] === "run" && Array.isArray(next["content"]))
    // A record whose type is "run" is a run of the model.
    next = withTabElements(next as unknown as Run) as unknown as Record<
      string,
      unknown
    >;
  // The rebuilt record keeps every field `value` has.
  return (next === value ? value : next) as T;
};

/** The first id not in `used`, spelled as eight uppercase hex digits. */
const freshParaId = (used: Set<string>): string => {
  for (let candidate = 1; candidate < 0x80000000; candidate += 1) {
    const id = candidate.toString(16).toUpperCase().padStart(8, "0");
    if (!used.has(id)) {
      used.add(id);
      return id;
    }
  }
  return panic("Every paragraph id is in use.");
};

/** The document in the session's own spelling, with every story it changed. */
export const normalizeCanonicalSource = (
  document: Document,
): { document: Document; normalized: NormalizedStory[] } => {
  let current = document;
  const normalized: NormalizedStory[] = [];
  // Only a story left with no paragraph needs a fresh id; the package's ids
  // are read when one does.
  let used: Set<string> | undefined;
  const takenIds = (): Set<string> =>
    (used ??= new Set(
      packageParagraphIds(document.package).map((id) => id.toUpperCase()),
    ));
  for (const story of documentStories(document)) {
    const body = findStoryBody(current, story);
    if (body === undefined) continue;
    let content = withRunTabElements(body.content);
    const minted: string[] = [];
    if (storyLacksClosingParagraph(current, story)) {
      const paraId = freshParaId(takenIds());
      const paragraph: Paragraph = { type: "paragraph", paraId, content: [] };
      minted.push(paraId);
      content = [...content, paragraph];
    }
    let next =
      content === body.content
        ? current
        : replaceStoryBody({
            document: current,
            story,
            body: withBodyContent(body, [...content]),
          });
    // A text box drawn in the story is a container too, and ends with a
    // paragraph the same way.
    next = withTextBoxesClosed({
      document: next,
      story,
      closing: () => {
        const paraId = freshParaId(takenIds());
        minted.push(paraId);
        return { type: "paragraph", paraId, content: [] };
      },
    });
    if (next === current) continue;
    normalized.push({ story, source: body.content, minted });
    current = next;
  }
  return { document: current, normalized };
};

/** What each normalized story holds in the document the session opens. */
export const canonicalSourceRestores = (
  document: Document,
  normalized: readonly NormalizedStory[],
): CanonicalSourceRestore[] =>
  normalized.flatMap((entry) => {
    const body = findStoryBody(document, entry.story);
    return body === undefined
      ? []
      : [{ ...entry, opened: canonicalJson(body.content) }];
  });

/** The document with every story that still holds what it opened with given back as read. */
export const withUneditedSourceRestored = (
  document: Document,
  restores: readonly CanonicalSourceRestore[],
): Document => {
  let current = document;
  for (const { story, source, opened } of restores) {
    const body = findStoryBody(current, story);
    if (body === undefined || canonicalJson(body.content) !== opened) continue;
    current = replaceStoryBody({
      document: current,
      story,
      body: withBodyContent(body, [...source]),
    });
  }
  return current;
};

type RestoredBlock = { source: BlockContent; opened: BlockContent };
export type BlockRestores = ReadonlyMap<string, RestoredBlock>;
const NO_RESTORES: BlockRestores = new Map();

// Validation has already ruled out duplicate paragraph ids. Only source and
// ops normalization change authored spelling. Compare edits to the final view.
export const blockRestores = ({
  read,
  identified,
  normalized,
}: {
  read: Document;
  identified: Document;
  normalized: Document;
}): BlockRestores => {
  const before = read.package.document.content;
  const after = identified.package.document.content;
  if (!read.originalBuffer || before === after) return NO_RESTORES;
  let restores: Map<string, RestoredBlock> | undefined;
  for (const [index, source] of before.entries()) {
    if (source === after[index]) continue;
    const opened = normalized.package.document.content[index];
    if (!opened) continue;
    let id: string | undefined;
    visitDocumentStoryParagraphs([source], (p) => {
      id ??= p.paraId;
    });
    if (id !== undefined && id !== "")
      (restores ??= new Map()).set(id, { source, opened });
  }
  return restores ?? NO_RESTORES;
};

export const restoreSourceBlocks = ({
  document,
  restores,
  sourceBlockOf,
}: {
  document: Document;
  restores: BlockRestores;
  sourceBlockOf: (id: string) => number | undefined;
}) => {
  if (!restores.size) return document;
  const body = document.package.document;
  let content: BlockContent[] | undefined;
  for (const [id, { source, opened }] of restores) {
    const sourceBlock = sourceBlockOf(id);
    if (sourceBlock === undefined) continue;
    const block = body.content[sourceBlock];
    if (block && sameSourceBlock(block, opened))
      (content ??= body.content.slice())[sourceBlock] = source;
  }
  if (!content) return document;
  return {
    ...document,
    package: { ...document.package, document: withBodyContent(body, content) },
  };
};

// A later save patches a different package. Keep the opening pairs available
// for undo, but never borrow a binding from a package the block no longer targets.
export const eligibleRestores = ({
  restores,
  opened,
  saved,
}: {
  restores: BlockRestores;
  opened: Document;
  saved: Document;
}): BlockRestores => {
  if (!restores.size) return restores;
  const bindings = (doc: Document) => {
    const xml = capturedDocumentXml(doc) ?? "";
    return new Map([
      ...readRootNamespaceBindings(xml),
      ...readBodyNamespaceBindings(xml),
    ]);
  };
  const before = bindings(opened),
    after = bindings(saved);
  const target = (doc: Document, id: string) => ({
    part: "word/document.xml",
    relationship: doc.package.relationships?.get(id),
  });
  const numbering = (doc: Document) =>
    new Map(doc.package.numbering?.nums.map((n) => [n.numId, n.abstractNumId]));
  const originalNums = numbering(opened),
    savedNums = numbering(saved);
  const noteIds = (doc: Document) => [
    ...(doc.package.footnotes ?? []).map((n) => "footnote:" + n.id),
    ...(doc.package.endnotes ?? []).map((n) => "endnote:" + n.id),
  ];
  const notes = new Set(noteIds(saved));
  const unchanged = () => {
    for (const id of opened.package.relationships?.keys() ?? [])
      if (!sameRelationship(target(opened, id), target(saved, id)))
        return false;
    for (const key of noteIds(opened)) if (!notes.has(key)) return false;
    for (const [id, num] of originalNums)
      if (savedNums.get(id) !== num) return false;
    for (const [key, uri] of before) if (after.get(key) !== uri) return false;
    for (const [key, binding] of opened.package.foreignNamespaces?.prefixes ??
      []) {
      const current = saved.package.foreignNamespaces?.prefixes.get(key);
      if (
        current?.uri !== binding.uri ||
        current.compatibility !== binding.compatibility ||
        (after.get(key) ?? current.uri) !== (before.get(key) ?? binding.uri)
      )
        return false;
    }
    return true;
  };
  if (unchanged()) return restores;
  const eligible = (source: BlockContent) => {
    for (const id of referencedIds(source))
      if (!sameRelationship(target(opened, id), target(saved, id)))
        return false;
    for (const key of noteKeysReferencedIn(source))
      if (!notes.has(key)) return false;
    for (const id of referencedNumIds(source)) {
      const num = savedNums.get(id);
      if (num === undefined || num !== originalNums.get(id)) return false;
    }
    for (const { namespace, foreignNamespace } of foreignAttributesOf(source)) {
      const key = foreignNamespace.preferredPrefix;
      const assigned = saved.package.foreignNamespaces?.prefixes.get(key);
      if ((after.get(key) ?? assigned?.uri) !== namespace) return false;
    }
    for (const xml of keptMarkupIn(source))
      for (const prefix of usedNamespacePrefixes(xml))
        if (before.get(prefix) !== after.get(prefix)) return false;
    return true;
  };
  const kept = new Map<string, RestoredBlock>();
  for (const [id, pair] of restores)
    if (eligible(pair.source)) kept.set(id, pair);
  return kept;
};
