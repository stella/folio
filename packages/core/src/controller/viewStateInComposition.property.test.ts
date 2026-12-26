import { panic } from "better-result";
import { afterAll, beforeAll, expect, jest, test } from "bun:test";
import fc from "fast-check";
import type { EditorView } from "prosemirror-view";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  createTemplatePreviewValuesPlugin,
  setTemplatePreviewValues,
  templatePreviewValuesKey,
} from "../prosemirror/plugins/templatePreviewValues";
import { createEmptyDocument } from "../utils/createDocument";
import { createHiddenEditorManager } from "./hiddenEditorManager";

let releaseDom: (() => void) | undefined;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => {
  releaseDom?.();
});

const SOURCE = "Dear {{client}}";

const openEditor = () => {
  const host = document.body.appendChild(document.createElement("div"));
  const source = createEmptyDocument({ initialText: SOURCE });
  const refusals: string[] = [];
  let plugins = [createTemplatePreviewValuesPlugin()];
  const manager = createHiddenEditorManager({
    getHost: () => host,
    getDocument: () => source,
    getStyles: () => null,
    getEmbeddedFontFamilyMap: () => undefined,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => plugins,
    getReadOnly: () => false,
    getDocumentIdentity: () => "view-state",
    getDocumentContext: () => source,
    onTransaction: () => {},
    onCanonicalCompositionLayout: () => {},
    onSelectionChange: () => {},
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => {},
    onEditorViewReady: () => {},
    onEditorViewDestroy: () => {},
    onRemoteSelectionsChange: () => {},
    onSessionRefusal: (message) => refusals.push(message),
  });
  manager.ensureView();
  const view = (): EditorView => manager.getView() ?? panic("No view.");
  return {
    view,
    refusals,
    hostPlugins: () => plugins,
    replacePlugins: (next: typeof plugins) => {
      plugins = next;
      manager.syncExternalDocument();
    },
    close: () => {
      manager.destroyView();
      host.remove();
    },
  };
};

/** What a host does to its preview, and at which point of a composition. */
const changeArb = fc.record({
  type: fc.constantFrom("value", "replace", "remove"),
  at: fc.constantFrom("started", "shown", "ended"),
});

test(
  "what a host shows during a composition stands beside the composed text",
  () => {
    jest.useFakeTimers();
    try {
      assertProperty(
        fc.property(
          fc.array(changeArb, { minLength: 1, maxLength: 4 }),
          fc.constantFrom("漢", "かな", "é"),
          fc.boolean(),
          fc.boolean(),
          (changes, text, isKept, isRewritten) => {
            const editor = openEditor();
            const { view } = editor;
            try {
              setTemplatePreviewValues(view(), {
                mode: "plain",
                values: { client: "first" },
              });
              let shown: string | undefined = "first";
              const change = (at: (typeof changes)[number]["at"]) => {
                for (const [index, { type }] of changes
                  .filter((step) => step.at === at)
                  .entries()) {
                  const value = `${at}-${index}`;
                  if (type !== "value")
                    editor.replacePlugins(
                      type === "remove"
                        ? []
                        : [createTemplatePreviewValuesPlugin()],
                    );
                  if (type !== "remove")
                    setTemplatePreviewValues(view(), {
                      mode: "plain",
                      values: { client: value },
                    });
                  shown = editor.hostPlugins().length === 0 ? undefined : value;
                }
              };
              const send = (type: string, data: string) => {
                const event = new CompositionEvent(type, { bubbles: true });
                // The test DOM keeps no text on this event.
                Object.defineProperty(event, "data", { value: data });
                view().dom.dispatchEvent(event);
              };

              send("compositionstart", "");
              change("started");
              view().dom.dispatchEvent(
                new InputEvent("beforeinput", {
                  inputType: "insertCompositionText",
                  data: text,
                  isComposing: true,
                  bubbles: true,
                }),
              );
              const { tr, schema, selection } = view().state;
              const { from } = selection;
              tr.insertText(text, from);
              if (isRewritten)
                tr.addMark(from, from + text.length, schema.mark("bold"));
              view().dispatch(tr.setMeta("composition", 1));
              change("shown");
              send("compositionend", isKept ? text : "");
              change("ended");
              jest.runAllTimers();

              const { state } = view();
              expect(editor.refusals).toEqual([]);
              expect(state.doc.textContent).toBe(
                isKept ? text + SOURCE : SOURCE,
              );
              expect(
                state.plugins.filter(templatePreviewValuesKey.owns),
              ).toEqual(editor.hostPlugins());
              expect(
                templatePreviewValuesKey
                  .getState(state)
                  ?.entries.map(({ value }) => value),
              ).toEqual(shown === undefined ? undefined : [shown]);
            } finally {
              editor.close();
            }
          },
        ),
        { id: "view-state-in-a-composition", numRuns: 150 },
      );
    } finally {
      jest.useRealTimers();
    }
  },
  propertyTestTimeout(30_000),
);
