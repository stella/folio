import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import type { Node as PMNode } from "prosemirror-model";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  SUGGESTION_STALE_REASON,
  type SuggestionOperations,
  suggestionOperations,
} from "../ai-suggestions/operations";
import type {
  AISuggestion,
  AISuggestionApplyMode,
} from "../ai-suggestions/types";
import { singletonManager } from "../prosemirror/schema";
import type { Document } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import {
  createHiddenEditorManager,
  type HiddenEditorManager,
} from "./hiddenEditorManager";

setDefaultTimeout(propertyTestTimeout(30_000));

const paraId = (index: number): string =>
  (0x10000000 + index).toString(16).toUpperCase();

const paragraphsDocument = (texts: readonly string[]): Document => {
  const document = createEmptyDocument();
  document.package.document.content = texts.map((text, index) => ({
    type: "paragraph",
    paraId: paraId(index),
    content:
      text === "" ? [] : [{ type: "run", content: [{ type: "text", text }] }],
  }));
  return document;
};

/** A session showing `texts`, one paragraph each. */
const openSession = (
  texts: readonly string[],
): { manager: HiddenEditorManager; close: () => void } => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source = paragraphsDocument(texts);
  const manager = createHiddenEditorManager({
    getHost: () => host,
    getDocument: () => source,
    getStyles: () => null,
    getExtensionManager: () => singletonManager,
    getExternalPlugins: () => [],
    getReadOnly: () => false,
    getDocumentIdentity: () => "0",
    getDocumentContext: () => source,
    onTransaction: () => {},
    onCanonicalCompositionLayout: () => {},
    getEmbeddedFontFamilyMap: () => undefined,
    onSelectionChange: () => {},
    onKeyDown: () => false,
    onCopy: () => {},
    onCut: () => {},
    onPaste: () => {},
    onReadOnlyEditAttempt: () => {},
    onEditorViewReady: () => {},
    onEditorViewDestroy: () => {},
    onRemoteSelectionsChange: () => {},
  });
  manager.ensureView();
  return {
    manager,
    close: () => {
      manager.destroyView();
      host.remove();
      releaseDom();
    },
  };
};

const viewDoc = (manager: HiddenEditorManager): PMNode =>
  (manager.getView() ?? panic("No editor view")).state.doc;

/** The text each paragraph shows, by its id. */
const paragraphTexts = (doc: PMNode): Map<string, string> => {
  const texts = new Map<string, string>();
  doc.forEach((node) => {
    const id = node.attrs["paraId"];
    if (typeof id === "string") texts.set(id, node.textContent);
  });
  return texts;
};

type SuggestionSpec = {
  id: string;
  paragraph: number;
  start: number;
  end: number;
  replacement: string;
};

/** A suggestion over characters `start..end` of a paragraph, read from `doc`. */
const suggestionOver = (
  doc: PMNode,
  { id, paragraph, start, end, replacement }: SuggestionSpec,
): AISuggestion => {
  let blockFrom = -1;
  doc.forEach((_node, offset, index) => {
    if (index === paragraph) blockFrom = offset + 1;
  });
  const from = blockFrom + start;
  const to = blockFrom + end;
  return {
    id,
    topic: "Wording",
    severity: "style",
    status: "pending",
    rationale: "Clearer",
    range: { from, to },
    originalText: doc.textBetween(from, to),
    suggestedText: replacement,
    contextBefore: doc.textBetween(Math.max(1, from - 8), from),
    contextAfter: doc.textBetween(to, Math.min(doc.content.size - 1, to + 8)),
  };
};

const apply = (
  manager: HiddenEditorManager,
  { snapshot, batch }: SuggestionOperations,
) =>
  manager.api.applyCanonicalDocumentOperations({
    undefinedReferences: "refuse",
    snapshot,
    batch,
  }) ?? panic("No canonical session");

describe("suggestionOperations", () => {
  test("a replacement applies in place and an insertion keeps its neighbour", () => {
    const { manager, close } = openSession(["The parties agree", "Signed"]);
    try {
      const doc = viewDoc(manager);
      const suggestions = [
        suggestionOver(doc, {
          id: "word",
          paragraph: 0,
          start: 4,
          end: 11,
          replacement: "signatories",
        }),
        suggestionOver(doc, {
          id: "insert",
          paragraph: 1,
          start: 6,
          end: 6,
          replacement: " today",
        }),
      ];
      const built = suggestionOperations({
        doc,
        suggestions,
        mode: "direct",
      });
      expect(built.stale).toEqual([]);
      const result = apply(manager, built);
      expect(result.applied.map(({ id }) => id)).toEqual(["word", "insert"]);
      expect([...paragraphTexts(viewDoc(manager)).values()]).toEqual([
        "The signatories agree",
        "Signed today",
      ]);
    } finally {
      close();
    }
  });

  test("a suggestion whose text is gone, that meets an earlier one or changes nothing is stale", () => {
    const { manager, close } = openSession(["The parties agree"]);
    try {
      const doc = viewDoc(manager);
      const first = suggestionOver(doc, {
        id: "first",
        paragraph: 0,
        start: 4,
        end: 11,
        replacement: "signatories",
      });
      const overlapping = suggestionOver(doc, {
        id: "overlapping",
        paragraph: 0,
        start: 8,
        end: 17,
        replacement: "ies consent",
      });
      const gone = {
        ...first,
        id: "gone",
        originalText: "nowhere",
        contextBefore: "",
        contextAfter: "",
      };
      const built = suggestionOperations({
        doc,
        suggestions: [
          first,
          overlapping,
          gone,
          { ...first, id: "same", suggestedText: first.originalText },
        ],
        mode: "direct",
      });
      expect(built.batch.operations.map(({ id }) => id)).toEqual(["first"]);
      expect(built.stale).toEqual([
        {
          suggestionId: "overlapping",
          reason: SUGGESTION_STALE_REASON.overlapsEarlier,
        },
        { suggestionId: "gone", reason: SUGGESTION_STALE_REASON.notFound },
        { suggestionId: "same", reason: SUGGESTION_STALE_REASON.unchanged },
      ]);
    } finally {
      close();
    }
  });

  test("a batch built before the paragraph changed is refused by its hash", () => {
    const { manager, close } = openSession(["The parties agree"]);
    try {
      const doc = viewDoc(manager);
      const built = suggestionOperations({
        doc,
        suggestions: [
          suggestionOver(doc, {
            id: "late",
            paragraph: 0,
            start: 4,
            end: 11,
            replacement: "signatories",
          }),
        ],
        mode: "direct",
      });
      const edit = suggestionOperations({
        doc,
        suggestions: [
          suggestionOver(doc, {
            id: "first",
            paragraph: 0,
            start: 12,
            end: 17,
            replacement: "consent",
          }),
        ],
        mode: "direct",
      });
      expect(apply(manager, edit).applied).toHaveLength(1);
      const result = apply(manager, built);
      expect(result.applied).toEqual([]);
      expect(result.skipped.map(({ id }) => id)).toEqual(["late"]);
      expect(paragraphTexts(viewDoc(manager)).get(paraId(0))).toBe(
        "The parties consent",
      );
    } finally {
      close();
    }
  });

  test("tracked suggestions apply as revisions", () => {
    const { manager, close } = openSession(["The parties agree"]);
    try {
      const doc = viewDoc(manager);
      const built = suggestionOperations({
        doc,
        suggestions: [
          suggestionOver(doc, {
            id: "tracked",
            paragraph: 0,
            start: 12,
            end: 17,
            replacement: "consent",
          }),
        ],
        mode: "tracked-changes",
      });
      expect(built.batch.mode).toBe("tracked-changes");
      expect(apply(manager, built).applied).toHaveLength(1);
      const marks = new Set<string>();
      viewDoc(manager).descendants((node) => {
        for (const mark of node.marks) marks.add(mark.type.name);
      });
      expect(marks.has("insertion")).toBe(true);
      expect(marks.has("deletion")).toBe(true);
    } finally {
      close();
    }
  });

  const WORDS = ["alpha", "beta", "gamma", "delta", "notice", "term"] as const;
  const paragraphArb = fc
    .array(fc.constantFrom(...WORDS), { minLength: 1, maxLength: 5 })
    .map((words) => words.join(" "));

  test("every suggestion is applied or stale, and the receipts name each changed paragraph", async () => {
    await assertProperty(
      fc.property(
        fc.array(paragraphArb, { minLength: 1, maxLength: 4 }),
        fc.array(
          fc.record({
            paragraph: fc.nat(),
            start: fc.nat(),
            length: fc.nat({ max: 8 }),
            replacement: fc.constantFrom("", "X", " new", ...WORDS),
            missing: fc.boolean(),
          }),
          { minLength: 1, maxLength: 6 },
        ),
        fc.constantFrom<AISuggestionApplyMode>("direct", "tracked-changes"),
        (texts, specs, mode) => {
          const { manager, close } = openSession(texts);
          try {
            const doc = viewDoc(manager);
            const suggestions = specs.map((spec, index) => {
              const paragraph = spec.paragraph % texts.length;
              const text = texts[paragraph] ?? panic("No paragraph");
              const start = spec.start % (text.length + 1);
              const end = Math.min(text.length, start + spec.length);
              const suggestion = suggestionOver(doc, {
                id: `s${index}`,
                paragraph,
                start,
                end,
                replacement: spec.replacement,
              });
              return spec.missing
                ? {
                    ...suggestion,
                    originalText: "absent words",
                    contextBefore: "",
                    contextAfter: "",
                  }
                : suggestion;
            });
            const built = suggestionOperations({ doc, suggestions, mode });
            const result = apply(manager, built);
            const applied = result.applied.map(({ id }) => id);
            const stale = built.stale.map(({ suggestionId }) => suggestionId);
            expect(result.skipped).toEqual([]);
            expect([...applied, ...stale].toSorted()).toEqual(
              suggestions.map(({ id }) => id).toSorted(),
            );
            expect(new Set(applied).size + new Set(stale).size).toBe(
              suggestions.length,
            );
            const named = new Set(
              result.receipts.flatMap(({ affected }) =>
                affected.flatMap((target) =>
                  target.type === "block" ? [target.blockId] : [],
                ),
              ),
            );
            const before = paragraphTexts(doc);
            const after = paragraphTexts(viewDoc(manager));
            for (const [id, text] of before)
              if (after.get(id) !== text) expect(named.has(id)).toBe(true);
            for (const operation of built.batch.operations)
              if (operation.type === "replaceRange")
                expect(named.has(operation.range.blockId)).toBe(true);
          } finally {
            close();
          }
        },
      ),
      { id: "suggestion-operations-applied-or-stale", numRuns: 40 },
    );
  });
});
