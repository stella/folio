import { Fragment, type Node as PMNode } from "prosemirror-model";

import { languageCounter } from "../docx/languageCounters";
import { bookmarkKey, tokenizeInstruction } from "../fields/referenceText";
import { subtreeHolds } from "../internal/subtreeHolds";
import type { CounterFormat } from "../types/document";
import { expectFieldAttrs, expectParagraphAttrs } from "./attrs";
import { expectBookmarkBoundaryAttrs } from "./bookmarkBoundaryAttrs";
import {
  type AdvancedListMarker,
  advanceVisibleListMarker,
  createListCounterState,
  type ListCounterState,
  type ListCounterStream,
  type ListCounterStreams,
  MAX_LIST_LEVEL,
} from "./listMarker";
import {
  effectiveParagraphNumberingReference,
  paragraphNumberingSourcesFromBoundary,
} from "./numberingAttr";
import { paragraphHoldsOnlySectionMark } from "./sectionCarrier";

const MAX_FIELD_INSTRUCTION_CHARS = 2048;
const MAX_BOOKMARK_NAME_CHARS = 256;
const MAX_NUMBERED_REF_FIELDS = 1024;
const MAX_BOOKMARK_TARGETS = 2048;

type NumberSwitch = "n" | "r" | "w";

type NumberedRefSpec = {
  bookmark: string;
  numberSwitch: NumberSwitch;
};

type NumberedTarget = {
  current: string;
  full: string | null;
  path: NumberingPath | null;
};

type NumberingScheme =
  { type: "abstract"; id: number } | { type: "instance"; id: number };

type NumberingPath = {
  scheme: NumberingScheme;
  counters: readonly number[];
  rendered: RenderedNumber;
};

type RenderedNumber = {
  value: string;
  /** Where the marker of each level in `value` starts, outermost first. */
  markers: readonly { level: number; start: number }[];
};

type NumberingContexts = {
  byNumId: Map<number, (RenderedNumber | undefined)[]>;
  byAbstractNumId: Map<number, (RenderedNumber | undefined)[]>;
};

type NumberingContextStreams = Record<ListCounterStream, NumberingContexts>;

export type NumberedRefResolutionOptions = {
  /** Counter snapshot at the start of this body story. The resolver consumes it in place. */
  listCounterState?: ListCounterState;
  /** Counter snapshot for tracked deletions in the original document view. */
  originalListCounterState?: ListCounterState;
};

export function parseNumberedRefInstruction(
  instruction: string,
): NumberedRefSpec | null {
  if (instruction.length > MAX_FIELD_INSTRUCTION_CHARS) {
    return null;
  }
  const tokens = tokenizeInstruction(instruction);
  if (
    tokens === null ||
    tokens.length < 3 ||
    tokens.at(0)?.toUpperCase() !== "REF"
  ) {
    return null;
  }
  const bookmark = tokens.at(1);
  if (
    !bookmark ||
    bookmark.length > MAX_BOOKMARK_NAME_CHARS ||
    bookmark.startsWith("\\")
  ) {
    return null;
  }

  let numberSwitch: NumberSwitch | null = null;
  for (let index = 2; index < tokens.length; index += 1) {
    const token = tokens[index]?.toUpperCase();
    if (token === "\\N" || token === "\\R" || token === "\\W") {
      if (numberSwitch !== null) {
        return null;
      }
      if (token === "\\N") {
        numberSwitch = "n";
      } else if (token === "\\R") {
        numberSwitch = "r";
      } else {
        numberSwitch = "w";
      }
      continue;
    }
    if (token === "\\H") {
      continue;
    }
    if (token === "\\*MERGEFORMAT") {
      continue;
    }
    if (token === "\\*" && tokens[index + 1]?.toUpperCase() === "MERGEFORMAT") {
      index += 1;
      continue;
    }
    return null;
  }
  return numberSwitch === null ? null : { bookmark, numberSwitch };
}

function trimTrailingPeriod(value: string): string {
  return value.length > 1 && value.endsWith(".") ? value.slice(0, -1) : value;
}

const referencedLevels = (template: string): number[] =>
  [...template.matchAll(/%(?<level>[1-9])/gu)].map(
    ({ groups }) => Number(groups?.["level"]) - 1,
  );

const firstReferencedLevel = (template: string): number | null =>
  referencedLevels(template)
    .toSorted((left, right) => left - right)
    .at(0) ?? null;

/** Whether a level counts in words the paragraph's language has no known form for. */
const referencesUnspelledLevel = (
  template: string,
  levelFormats: readonly (CounterFormat | undefined)[] | undefined,
  language: string | undefined,
): boolean =>
  referencedLevels(template).some((level) => {
    const format = levelFormats?.[level];
    return (
      (format === "cardinalText" || format === "ordinalText") &&
      languageCounter(1, format, language) === null
    );
  });

function numberTargetForParagraph(
  node: PMNode,
  contextStreams: NumberingContextStreams,
  streams: ListCounterStreams,
): NumberedTarget | null {
  if (paragraphHoldsOnlySectionMark(node)) return null;
  const resolution = advanceVisibleListMarker(
    expectParagraphAttrs(node),
    streams,
  );
  let visibleTarget: NumberedTarget | null = null;
  for (const advanced of resolution.advances) {
    const target = numberTargetForAdvancedMarker(
      advanced,
      contextStreams[advanced.stream],
    );
    if (
      advanced.stream === resolution.stream &&
      advanced.counterAttrs === resolution.counterAttrs
    ) {
      visibleTarget = target;
    }
  }
  return visibleTarget;
}

function numberTargetForAdvancedMarker(
  {
    counterAttrs: attrs,
    marker: resolvedMarker,
    counterState: state,
    language,
  }: AdvancedListMarker,
  contexts: NumberingContexts,
): NumberedTarget | null {
  const numbering = effectiveParagraphNumberingReference(
    paragraphNumberingSourcesFromBoundary({
      numPr: attrs.numPr,
      numPrFromStyle: attrs.numPrFromStyle,
    }),
  );
  if (
    numbering === undefined ||
    attrs.listIsBullet ||
    attrs.listMarkerHidden ||
    attrs.listNumFmt === "none" ||
    !resolvedMarker
  ) {
    return null;
  }
  const { numId, ilvl: level } = numbering;
  if (!Number.isInteger(level) || level < 0 || level > MAX_LIST_LEVEL) {
    return null;
  }
  const counters = state.counters.get(numId)?.slice(0, level + 1);
  const levelFormats =
    attrs.listLevelNumFmts ??
    (attrs.listNumFmt ? [attrs.listNumFmt] : undefined);
  const renderedMarker: RenderedNumber = {
    // Capitals of the marker are formatting; a reference shows its text.
    value: resolvedMarker,
    markers: [{ level, start: 0 }],
  };
  // A document read from a file holds the rendered marker beside its template.
  const template = attrs.listMarkerTemplate ?? attrs.listMarker ?? "";
  const abstractContexts =
    attrs.listAbstractNumId === undefined
      ? undefined
      : contexts.byAbstractNumId.get(attrs.listAbstractNumId);
  const ownContexts = contexts.byNumId.get(numId) ?? [
    ...(abstractContexts ?? []),
  ];
  const firstLevel = firstReferencedLevel(template);
  // Counters in words of a language without known ones are only counted.
  const unspelled =
    !attrs.listIsLegal &&
    referencesUnspelledLevel(template, levelFormats, language);
  let renderedFull: RenderedNumber | null;
  if (unspelled) {
    renderedFull = null;
  } else if (level === 0 || firstLevel === 0) {
    renderedFull = renderedMarker;
  } else {
    const parentLevel = (firstLevel ?? level) - 1;
    const prefix = ownContexts[parentLevel] ?? abstractContexts?.[parentLevel];
    renderedFull =
      prefix === undefined
        ? null
        : {
            value: `${prefix.value}${resolvedMarker}`,
            markers: [...prefix.markers, { level, start: prefix.value.length }],
          };
  }

  ownContexts[level] = renderedFull ?? undefined;
  ownContexts.splice(level + 1);
  contexts.byNumId.set(numId, ownContexts);
  if (attrs.listAbstractNumId !== undefined) {
    contexts.byAbstractNumId.set(attrs.listAbstractNumId, [...ownContexts]);
  }

  if (unspelled) return null;
  const path =
    counters?.length === level + 1 &&
    counters.every(Number.isFinite) &&
    renderedFull !== null
      ? {
          scheme:
            attrs.listAbstractNumId === undefined
              ? { type: "instance" as const, id: numId }
              : { type: "abstract" as const, id: attrs.listAbstractNumId },
          counters,
          rendered: renderedFull,
        }
      : null;

  return {
    current: trimTrailingPeriod(resolvedMarker),
    full: renderedFull === null ? null : trimTrailingPeriod(renderedFull.value),
    path,
  };
}

function sameNumberingScheme(
  left: NumberingScheme,
  right: NumberingScheme,
): boolean {
  return left.type === right.type && left.id === right.id;
}

function relativeNumber(
  target: NumberedTarget,
  source: NumberedTarget | null,
): string | null {
  if (source === null || source.path === null || target.path === null) {
    return target.full;
  }
  if (!sameNumberingScheme(source.path.scheme, target.path.scheme)) {
    return target.full;
  }

  let sharedLevels = 0;
  const comparedLevels = Math.min(
    source.path.counters.length,
    target.path.counters.length,
  );
  while (
    sharedLevels < comparedLevels &&
    source.path.counters[sharedLevels] === target.path.counters[sharedLevels]
  ) {
    sharedLevels += 1;
  }
  if (sharedLevels === 0) {
    return target.full;
  }
  if (sharedLevels >= target.path.counters.length) {
    return null;
  }

  // The levels left out are whole markers: one that repeats its parents'
  // numbers ("2.8") is shown complete even beside another of the same parent.
  const shown = target.path.rendered.markers.find(
    ({ level }) => level >= sharedLevels,
  );
  return shown === undefined
    ? null
    : trimTrailingPeriod(target.path.rendered.value.slice(shown.start));
}

function normalizeCachedResult(value: string): string {
  return value.replaceAll("\u00a0", " ").replace(/\s+/gu, " ").trim();
}

type NumberedRefCandidate = {
  node: PMNode;
  cached: string;
  value: string;
};

const isFieldNode = (node: PMNode): boolean =>
  node.type.name === "field" || node.type.name === "structuredField";

const holdsField = subtreeHolds(isFieldNode);

/** Whether `node` contains any unlocked numbered REF field. */
export const hasNumberedRefField = (node: PMNode): boolean => {
  if (!holdsField(node)) return false;
  let found = false;
  node.descendants((child) => {
    if (found || !holdsField(child)) return false;
    if (!isFieldNode(child)) return true;
    const attrs = expectFieldAttrs(child);
    if (
      attrs.fieldType === "REF" &&
      !attrs.fldLock &&
      parseNumberedRefInstruction(attrs.instruction) !== null
    ) {
      found = true;
      return false;
    }
    return false;
  });
  return found;
};

function collectNumberedRefCandidates(
  doc: PMNode,
  options: NumberedRefResolutionOptions,
  skip: (node: PMNode) => boolean,
): NumberedRefCandidate[] {
  const fields: { node: PMNode; spec: NumberedRefSpec; cached: string }[] = [];
  doc.descendants((node) => {
    if (skip(node)) return false;
    if (!isFieldNode(node)) {
      return true;
    }
    if (fields.length >= MAX_NUMBERED_REF_FIELDS) {
      return false;
    }
    const attrs = expectFieldAttrs(node);
    if (attrs.fieldType !== "REF" || attrs.fldLock) {
      return false;
    }
    const spec = parseNumberedRefInstruction(attrs.instruction);
    if (spec !== null) {
      fields.push({ node, spec, cached: attrs.displayText });
    }
    return false;
  });
  if (fields.length === 0) {
    return [];
  }

  const referencedBookmarks = new Set(
    fields.map(({ spec }) => bookmarkKey(spec.bookmark)),
  );
  const fieldNodes = new Set(fields.map(({ node }) => node));
  const sourceByField = new WeakMap<PMNode, NumberedTarget | null>();
  const targets = new Map<string, NumberedTarget | null>();
  const streams: ListCounterStreams = {
    final: options.listCounterState ?? createListCounterState(),
    original: options.originalListCounterState ?? createListCounterState(),
  };
  const createContexts = (): NumberingContexts => ({
    byNumId: new Map(),
    byAbstractNumId: new Map(),
  });
  const contextStreams: NumberingContextStreams = {
    final: createContexts(),
    original: createContexts(),
  };

  doc.descendants((node) => {
    if (node.type.name !== "paragraph") {
      return true;
    }

    const target = numberTargetForParagraph(node, contextStreams, streams);
    node.descendants((descendant) => {
      if (descendant.type.name === "bookmarkBoundary") {
        const attrs = expectBookmarkBoundaryAttrs(descendant);
        if (
          attrs.type === "start" &&
          targets.size < MAX_BOOKMARK_TARGETS &&
          referencedBookmarks.has(bookmarkKey(attrs.name)) &&
          !targets.has(bookmarkKey(attrs.name))
        ) {
          targets.set(bookmarkKey(attrs.name), target);
        }
        return false;
      }
      if (
        descendant.type.name !== "field" &&
        descendant.type.name !== "structuredField"
      ) {
        return true;
      }
      if (fieldNodes.has(descendant)) {
        sourceByField.set(descendant, target);
      }
      return true;
    });
    const paragraphAttrs = expectParagraphAttrs(node);
    if (targets.size < MAX_BOOKMARK_TARGETS) {
      for (const bookmark of paragraphAttrs.bookmarks ?? []) {
        const key = bookmarkKey(bookmark.name);
        if (referencedBookmarks.has(key) && !targets.has(key)) {
          targets.set(key, target);
        }
      }
    }
    return false;
  });

  const candidates: NumberedRefCandidate[] = [];
  for (const field of fields) {
    const target = targets.get(bookmarkKey(field.spec.bookmark));
    if (target === undefined || target === null) {
      continue;
    }
    let value: string | null;
    if (field.spec.numberSwitch === "n") {
      value = target.current;
    } else if (field.spec.numberSwitch === "r") {
      value = relativeNumber(target, sourceByField.get(field.node) ?? null);
    } else {
      value = target.full;
    }
    if (value !== null) {
      candidates.push({ node: field.node, cached: field.cached, value });
    }
  }
  return candidates;
}

const isCalibratedCandidate = ({
  node,
  cached,
  value,
}: NumberedRefCandidate): boolean => {
  const normalizedCache = normalizeCachedResult(cached);
  const baseline = expectFieldAttrs(node)._numberedRefBaseline;
  return (
    normalizedCache.length === 0 ||
    normalizedCache === normalizeCachedResult(value) ||
    (baseline !== undefined &&
      normalizedCache === normalizeCachedResult(baseline))
  );
};

const mapDocument = (
  node: PMNode,
  transform: (node: PMNode) => PMNode,
): PMNode => {
  let mapped = node;
  if (node.childCount > 0) {
    const children: PMNode[] = [];
    let changed = false;
    // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
    node.forEach((child) => {
      const mappedChild = mapDocument(child, transform);
      children.push(mappedChild);
      changed ||= mappedChild !== child;
    });
    if (changed) {
      mapped = node.copy(Fragment.fromArray(children));
    }
  }
  return transform(mapped);
};

/** Stamp only proven numbered REF fields with clone-safe calibration state. */
export function stampNumberedRefFieldBaselines(doc: PMNode): PMNode {
  const baselines = new WeakMap<PMNode, string>();
  let hasBaselines = false;
  for (const candidate of collectNumberedRefCandidates(
    doc,
    {},
    (node) => !holdsField(node),
  )) {
    if (isCalibratedCandidate(candidate)) {
      baselines.set(candidate.node, candidate.cached);
      hasBaselines = true;
    }
  }
  if (!hasBaselines) {
    return doc;
  }
  return mapDocument(doc, (node) => {
    const baseline = baselines.get(node);
    if (
      baseline === undefined ||
      (node.type.name !== "field" && node.type.name !== "structuredField")
    ) {
      return node;
    }
    return node.type.create(
      { ...node.attrs, _numberedRefBaseline: baseline },
      node.content,
      node.marks,
    );
  });
}

/**
 * Resolve bounded, numbered REF fields against bookmarks in the ProseMirror body story.
 * Unsupported or uncalibrated fields are absent from the returned map and retain their cache.
 */
export function resolveNumberedRefFields(
  doc: PMNode,
  options: NumberedRefResolutionOptions = {},
): ReadonlyMap<PMNode, string> {
  // Subtrees without a field hold no candidate, so the field walk skips them.
  return resolveCandidates(
    collectNumberedRefCandidates(doc, options, (node) => !holdsField(node)),
  );
}

export type ParagraphField = {
  instruction: string;
  position: number;
  /** The number a numbered REF asks for; undefined when it cannot be derived. */
  number: string | undefined;
};

/**
 * Each paragraph's fields in order: where each stands, and the number a
 * numbered REF field asks for, which updating the field writes. Unlike
 * painting, an update does not depend on the cached result agreeing with it.
 */
export function fieldsByParagraph(
  doc: PMNode,
): ReadonlyMap<string, readonly ParagraphField[]> {
  const numbers = new Map(
    collectNumberedRefCandidates(doc, {}, (node) => !holdsField(node)).map(
      ({ node, value }) => [node, value],
    ),
  );
  const byParagraph = new Map<string, ParagraphField[]>();
  doc.descendants((paragraph, start) => {
    if (!holdsField(paragraph)) return false;
    if (paragraph.type.name !== "paragraph") return true;
    const { paraId } = expectParagraphAttrs(paragraph);
    if (!paraId) return false;
    const fields: ParagraphField[] = [];
    paragraph.descendants((node, offset) => {
      if (!isFieldNode(node)) return true;
      fields.push({
        instruction: expectFieldAttrs(node).instruction,
        position: start + 1 + offset,
        number: numbers.get(node),
      });
      return false;
    });
    byParagraph.set(paraId, fields);
    return false;
  });
  return byParagraph;
}

/** The resolution visiting every node, skipping none: the reference for the skip. */
export function resolveNumberedRefFieldsVisitingEveryNode(
  doc: PMNode,
  options: NumberedRefResolutionOptions = {},
): ReadonlyMap<PMNode, string> {
  return resolveCandidates(
    collectNumberedRefCandidates(doc, options, () => false),
  );
}

function resolveCandidates(
  candidates: readonly NumberedRefCandidate[],
): ReadonlyMap<PMNode, string> {
  const results = new Map<PMNode, string>();
  for (const candidate of candidates) {
    if (isCalibratedCandidate(candidate)) {
      results.set(candidate.node, candidate.value);
    }
  }
  return results;
}
