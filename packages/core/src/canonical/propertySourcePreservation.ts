import {
  documentStories,
  findStoryBody,
  OP_STORIES,
  type OpStory,
  withParagraphCopies,
} from "@stll/docx-core/ops";

import {
  carryParagraphPropertySource,
  copyDocumentParagraphPropertySourceContract,
  deriveParagraphPropertySource,
} from "../docx/paragraphPropertySource";
import { visitDocxParagraphs } from "../docx/paragraphTraversal";
import type { BlockContent, Document, Paragraph } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import { itemBefore } from "../utils/listItems";
import { changedWindow } from "./canonicalSeedContent";

/**
 * Carry private paragraph source captures across immutable story operations.
 * A paragraph a reader kept is never written: one whose facts change is
 * replaced by a new paragraph carrying them, so the result is `target` or a
 * new document.
 */
export type PreservePropertySourcesOptions = {
  target: Document;
  source: Document;
  stories?: readonly OpStory[];
  indentation?: "derive" | "restore";
};

const collectParagraphs = (blocks: readonly BlockContent[]): Paragraph[] => {
  const paragraphs: Paragraph[] = [];
  visitDocxParagraphs(
    { documentBody: { content: [...blocks] } },
    (paragraph) => {
      paragraphs.push(paragraph);
    },
  );
  return paragraphs;
};

/** The words `node` holds, in order, at any depth. */
const textOf = (node: unknown): string => {
  if (Array.isArray(node)) return node.map(textOf).join("");
  if (typeof node !== "object" || node === null) return "";
  const text: unknown = Reflect.get(node, "text");
  if (Reflect.get(node, "type") === "text" && typeof text === "string")
    return text;
  return textOf(Reflect.get(node, "content"));
};

/**
 * The copies that carry each original paragraph's sources onto the derived
 * paragraph with its id, or, for an original without one, onto the derived
 * paragraph at its place among `derived`'s.
 */
const carriedCopies = (
  originals: readonly BlockContent[],
  derived: readonly BlockContent[],
  indentation: "derive" | "restore",
): Map<Paragraph, Paragraph> => {
  const originalParagraphs = collectParagraphs(originals);
  const derivedParagraphs = collectParagraphs(derived);
  const paragraphs = new Map(
    derivedParagraphs.flatMap((paragraph) =>
      paragraph.paraId === undefined
        ? []
        : [[paragraph.paraId, paragraph] as const],
    ),
  );
  const replaced = new Map<Paragraph, Paragraph>();
  for (const [index, original] of originalParagraphs.entries()) {
    const next =
      original.paraId === undefined
        ? derivedParagraphs.at(index)
        : paragraphs.get(original.paraId);
    if (next === undefined || next === original) continue;
    const carried = carryParagraphPropertySource({
      target: replaced.get(next) ?? next,
      source: original,
      indentation,
    });
    if (carried !== next) replaced.set(next, carried);
  }
  // A split's new half holds the properties of the paragraph before it as
  // that paragraph had them, and the words the split took from it: it takes
  // that paragraph's sources too, so properties read from a list or a style
  // stay read from there and are not written as its own. A paragraph the
  // edit wrote from elsewhere keeps the sources it came with.
  const originalById = new Map(
    originalParagraphs.flatMap((paragraph) =>
      paragraph.paraId === undefined
        ? []
        : [[paragraph.paraId, paragraph] as const],
    ),
  );
  for (const [index, paragraph] of derivedParagraphs.entries()) {
    if (paragraph.paraId === undefined || originalById.has(paragraph.paraId))
      continue;
    const before = itemBefore(derivedParagraphs, index);
    const source =
      index > 0 && before?.paraId !== undefined
        ? originalById.get(before.paraId)
        : undefined;
    if (
      source === undefined ||
      before === undefined ||
      canonicalJson(paragraph.formatting ?? null) !==
        canonicalJson(source.formatting ?? null) ||
      textOf(source) !== textOf(before) + textOf(paragraph)
    )
      continue;
    const carried = deriveParagraphPropertySource({
      target: replaced.get(paragraph) ?? paragraph,
      source,
      indentation,
    });
    if (carried !== paragraph) replaced.set(paragraph, carried);
  }
  return replaced;
};

/**
 * {@link preservePropertySources} walking every paragraph of every story:
 * the reference the changed-block version must equal.
 */
export const preservePropertySourcesWholeStories = ({
  target,
  source,
  stories = documentStories(source),
  indentation = "derive",
}: PreservePropertySourcesOptions): Document => {
  let document = target;
  for (const story of stories) {
    const originals = findStoryBody(source, story)?.content ?? [];
    const derived = findStoryBody(document, story)?.content ?? [];
    if (originals === derived) continue;
    document = withParagraphCopies({
      document,
      story,
      copies: carriedCopies(originals, derived, indentation),
    });
  }
  copyDocumentParagraphPropertySourceContract(document, source);
  return document;
};

/**
 * Carry each source paragraph's captures onto the target paragraph that
 * carries its id. A block the target kept from the source is the same
 * object, and every paragraph in it is the paragraph it was, so only the
 * paragraphs between a story's kept prefix and suffix are matched: a
 * paragraph id is unique in a document, so the one an original in that run
 * carries is found in the target's run or nowhere. An original without an id
 * there is matched by its place in the whole story, as the whole walk does;
 * one without an id outside the run is the paragraph it was and keeps its
 * captures, where the whole walk could pair it by place with another
 * paragraph once the run changed how many paragraphs there are. A session
 * gives every paragraph an id, so its edits meet only the first case.
 */
export const preservePropertySources = ({
  target,
  source,
  stories = documentStories(source),
  indentation = "derive",
}: PreservePropertySourcesOptions): Document => {
  let document = target;
  for (const story of stories) {
    const originals = findStoryBody(source, story)?.content ?? [];
    const derived = findStoryBody(document, story)?.content ?? [];
    if (originals === derived) continue;
    const { removed, added } = changedWindow(originals, derived);
    const placeMatched = collectParagraphs(removed).some(
      ({ paraId }) => paraId === undefined,
    );
    const copies = placeMatched
      ? carriedCopies(originals, derived, indentation)
      : carriedCopies(removed, added, indentation);
    if (copies.size > 0) {
      document = withParagraphCopies({
        document,
        story,
        copies,
      });
    }
  }
  copyDocumentParagraphPropertySourceContract(document, source);
  return document;
};

export type CarryTouchedPropertySourcesOptions = {
  target: Document;
  source: Document;
  stories: readonly OpStory[];
  touched: {
    readonly modified: readonly string[];
    readonly inserted: readonly string[];
  };
};

/**
 * Carry same-`paraId` property sources from `source` onto unsealed paragraphs
 * touched by one step, without running whole-batch split derivation. Final
 * staging still runs {@link preservePropertySources} once on the committed
 * document so split-half derivation sees the final text.
 */
export const carryTouchedPropertySources = ({
  target,
  source,
  stories,
  touched,
}: CarryTouchedPropertySourcesOptions): Document => {
  if (touched.modified.length === 0 && touched.inserted.length === 0)
    return target;
  const touchedIds = new Set([...touched.modified, ...touched.inserted]);
  let document = target;
  for (const story of stories) {
    const originals = findStoryBody(source, story)?.content ?? [];
    const derived = findStoryBody(document, story)?.content ?? [];
    if (originals === derived) continue;
    const { removed, added } = changedWindow(originals, derived);
    const originalById = new Map<string, Paragraph>();
    for (const paragraph of collectParagraphs(removed)) {
      if (paragraph.paraId !== undefined && touchedIds.has(paragraph.paraId)) {
        originalById.set(paragraph.paraId, paragraph);
      }
    }
    if (originalById.size === 0) continue;
    const copies = new Map<Paragraph, Paragraph>();
    for (const paragraph of collectParagraphs(added)) {
      if (paragraph.paraId === undefined) continue;
      const original = originalById.get(paragraph.paraId);
      if (original === undefined || original === paragraph) continue;
      const carried = carryParagraphPropertySource({
        target: copies.get(paragraph) ?? paragraph,
        source: original,
        indentation: "derive",
      });
      if (carried !== paragraph) copies.set(paragraph, carried);
    }
    if (copies.size > 0) {
      document = withParagraphCopies({ document, story, copies });
    }
  }
  copyDocumentParagraphPropertySourceContract(document, source);
  return document;
};

/**
 * The copies that carry, onto each paragraph among `blocks` with an id, the
 * sources of the paragraph `owners` last recorded for that id.
 */
export const ownedSourceCopies = (
  owners: ReadonlyMap<string, Paragraph>,
  blocks: readonly BlockContent[],
): Map<Paragraph, Paragraph> => {
  const owned = new Map<Paragraph, Paragraph>();
  for (const block of blocks) {
    if (block.type !== "paragraph" || block.paraId === undefined) continue;
    const source = owners.get(block.paraId);
    if (source === undefined || block === source) continue;
    const carried = carryParagraphPropertySource({ target: block, source });
    if (carried !== block) owned.set(block, carried);
  }
  return owned;
};

type PreserveOwnedSourcesOptions = {
  owners: ReadonlyMap<string, Paragraph>;
  previous: Document;
  target: Document;
};

// Only newly placed blocks can take sources from an id's owner. Remember
// the actual paragraphs committed, including copies carrying private data.
export const preserveOwnedSources = ({
  owners,
  previous,
  target,
}: PreserveOwnedSourcesOptions) => {
  const before = previous.package.document.content;
  const after = target.package.document.content;
  if (before === after) return { document: target, remembered: [] };
  const { added } = changedWindow(before, after);
  const copies = ownedSourceCopies(owners, added);
  if (copies.size === 0) return { document: target, remembered: added };
  const document = withParagraphCopies({
    document: target,
    story: OP_STORIES.MAIN,
    copies,
  });
  return {
    document,
    remembered: changedWindow(before, document.package.document.content).added,
  };
};
