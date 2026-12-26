/**
 * Suggestions apply as the session's operations, so the session mints their
 * revision ids; none may be one an annotation the document holds carries.
 */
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
  buildAnnotatedPackage,
  KEPT_KINDS,
  TEXTS,
} from "../__tests__/annotatedPackage";
import { suggestionOperations } from "../ai-suggestions/operations";
import type { AISuggestion } from "../ai-suggestions/types";
import { parseDocx } from "../docx/parser";
import { singletonManager } from "../prosemirror/schema";
import { createHiddenEditorManager } from "./hiddenEditorManager";

setDefaultTimeout(propertyTestTimeout(30_000));

const suggestionCase = fc.record({
  kinds: fc.array(fc.constantFrom(...KEPT_KINDS), {
    minLength: 4,
    maxLength: 4,
  }),
  // Low ids, where a session's next revision id would land.
  ids: fc.uniqueArray(fc.integer({ min: 1, max: 9 }), {
    minLength: 1,
    maxLength: 4,
  }),
  blocks: fc.uniqueArray(fc.constantFrom(0, 1, 2), {
    minLength: 1,
    maxLength: 3,
  }),
});

/** The revision ids the marks of `doc` carry. */
const markRevisionIds = (doc: PMNode): Set<number> => {
  const ids = new Set<number>();
  doc.descendants((node) => {
    for (const mark of node.marks) {
      const id: unknown = mark.attrs["revisionId"];
      if (typeof id === "number") ids.add(id);
    }
  });
  return ids;
};

/** Where the first word of body paragraph `block` sits. */
const firstWordOf = (
  doc: PMNode,
  block: 0 | 1 | 2,
): { from: number; word: string } => {
  const word = TEXTS[block].split(" ")[0] ?? "";
  let from = -1;
  doc.descendants((node, position) => {
    if (from >= 0 || !node.isText) return from < 0;
    const at = node.text?.indexOf(word) ?? -1;
    if (at >= 0) from = position + at;
    return false;
  });
  if (from < 0) panic("a paragraph's first word is found");
  return { from, word };
};

describe("an editor's suggestions mint ids no annotation it holds carries", () => {
  test("over generated bookmarks, comments and move ranges of the body", async () => {
    await assertProperty(
      fc.property(suggestionCase, async ({ kinds, ids, blocks }) => {
        const annotations = ids.map((id, index) => ({
          id,
          kind: kinds[index] ?? "bookmark",
          part: "body" as const,
        }));
        const source = await parseDocx(
          await buildAnnotatedPackage({ annotations, repeated: null }),
          { preloadFonts: false },
        );
        const releaseDom = acquireHarnessDom();
        const host = document.createElement("div");
        document.body.append(host);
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
        try {
          manager.ensureView();
          const view = manager.getView() ?? panic("No editor view");
          const held = markRevisionIds(view.state.doc);
          const suggestions = blocks.map((block): AISuggestion => {
            const { from, word } = firstWordOf(view.state.doc, block);
            return {
              id: `suggestion${block}`,
              topic: "Text",
              severity: "style",
              status: "pending",
              range: { from, to: from + word.length },
              originalText: word,
              suggestedText: `Changed${block}`,
              contextBefore: "",
              contextAfter: "",
              rationale: "Replace text",
            };
          });
          const { snapshot, batch, stale } = suggestionOperations({
            doc: view.state.doc,
            suggestions,
            mode: "tracked-changes",
          });
          expect(stale).toEqual([]);
          const result =
            manager.api.applyCanonicalDocumentOperations({
              undefinedReferences: "refuse",
              snapshot,
              batch,
            }) ?? panic("No canonical session");
          expect(result.applied.length).toBe(blocks.length);
          const minted = [
            ...markRevisionIds(
              (manager.getView() ?? panic("No editor view")).state.doc,
            ),
          ].filter((id) => !held.has(id));
          // A tracked replacement records a deletion and an insertion, each
          // with its own id.
          expect(minted.length).toBe(2 * blocks.length);
          for (const id of minted) expect(ids.includes(id)).toBe(false);
        } finally {
          manager.destroyView();
          host.remove();
          releaseDom();
        }
      }),
      {
        id: "suggestion revision ids avoid the annotations an editor holds",
        numRuns: 40,
      },
    );
  });
});
