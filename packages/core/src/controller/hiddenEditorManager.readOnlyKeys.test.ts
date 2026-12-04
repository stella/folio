import { panic } from "better-result";
import { expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import type { Document } from "../types/document";
import {
  createHiddenEditorManager,
  type HiddenEditorManagerDeps,
} from "./hiddenEditorManager";

const SOURCE: Document = {
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "12345678",
          content: [
            { type: "run", content: [{ type: "text", text: "Hello" }] },
          ],
        },
      ],
    },
  },
};

const mountReadOnly = () => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const counts = { attempts: 0 };
  const manager = createHiddenEditorManager({
    getHost: () => host,
    getDocument: () => SOURCE,
    getDocumentContext: () => SOURCE,
    getDocumentIdentity: () => "read-only-keys",
    getStyles: () => null,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [],
    getReadOnly: () => true,
    getEditingMode: () => "editing",
    getSuggestionAuthor: () => "Reviewer",
    onTransaction: () => {},
    onCanonicalCompositionLayout: () => {},
    getEmbeddedFontFamilyMap: () => undefined,
    onSelectionChange: () => {},
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => {
      counts.attempts += 1;
    },
    onEditorViewReady: () => {},
    onEditorViewDestroy: () => {},
    onRemoteSelectionsChange: () => {},
    onSessionRefusal: () => {},
  } satisfies HiddenEditorManagerDeps);
  manager.ensureView();
  const view = manager.getView() ?? panic("Expected mounted editor");
  return {
    view,
    counts,
    destroy: () => {
      manager.destroyView();
      host.remove();
      releaseDom();
    },
  };
};

const KEYS = [
  { key: "b", ctrlKey: true },
  { key: "z", metaKey: true },
  { key: "a" },
  { key: "Backspace" },
] as const;

test("a held editing key while read-only reports one attempt and changes nothing", () => {
  for (const init of KEYS) {
    const { view, counts, destroy } = mountReadOnly();
    try {
      const before = view.state.doc;
      const press = (repeat: boolean) => {
        const event = new KeyboardEvent("keydown", {
          ...init,
          repeat,
          bubbles: true,
          cancelable: true,
        });
        const handled = view.someProp("handleKeyDown", (handler) =>
          handler(view, event),
        );
        return { handled, prevented: event.defaultPrevented };
      };
      const presses = [press(false), press(true), press(true)];
      expect({ key: init.key, presses, attempts: counts.attempts }).toEqual({
        key: init.key,
        presses: [
          { handled: true, prevented: true },
          { handled: true, prevented: true },
          { handled: true, prevented: true },
        ],
        attempts: 1,
      });
      expect(view.state.doc.eq(before)).toBe(true);
    } finally {
      destroy();
    }
  }
});
