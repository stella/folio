import { panic } from "better-result";
import { afterAll, beforeAll, expect, jest, test } from "bun:test";
import fc from "fast-check";
import { TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { AISuggestion } from "../ai-suggestions/types";
import {
  aiCitationDecorationsKey,
  createAICitationDecorationsPlugin,
  setActiveCitationMeta,
  setAICitationsMeta,
} from "../prosemirror/plugins/aiCitationDecorations";
import {
  aiSuggestionDecorationsKey,
  createAISuggestionDecorationsPlugin,
  setAISuggestionsMeta,
} from "../prosemirror/plugins/aiSuggestionDecorations";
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

const MARKER = "{{client}}";
const SOURCE = `Alpha ${MARKER} beta`;
const CARETS = {
  start: 0,
  marker: SOURCE.indexOf("ient"),
  end: SOURCE.length,
} as const;

const openEditor = () => {
  const host = document.body.appendChild(document.createElement("div"));
  const source = createEmptyDocument({ initialText: SOURCE });
  const refusals: string[] = [];
  const ranged = [
    createAISuggestionDecorationsPlugin(),
    createAICitationDecorationsPlugin(),
  ];
  let preview = [createTemplatePreviewValuesPlugin()];
  const manager = createHiddenEditorManager({
    getHost: () => host,
    getDocument: () => source,
    getStyles: () => null,
    getEmbeddedFontFamilyMap: () => undefined,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [...ranged, ...preview],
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
    hostPreview: () => preview,
    replacePreview: (next: typeof preview) => {
      preview = next;
      manager.syncExternalDocument();
    },
    close: () => {
      manager.destroyView();
      host.remove();
    },
  };
};

const STAGES = ["started", "shown", "ended", "settled"] as const;
type Stage = (typeof STAGES)[number];

/** Text a suggestion or a citation can stand on. */
const TARGETS = ["Alpha", "beta", "composed"] as const;

/** What a host pushes, and at which point of a composition. */
const changeArb = fc.record({
  push: fc.oneof(
    fc.record({
      type: fc.constant("preview" as const),
      plugin: fc.constantFrom("keep", "replace", "remove"),
    }),
    fc.record({
      type: fc.constantFrom("suggestion", "citation"),
      target: fc.constantFrom(...TARGETS),
    }),
  ),
  at: fc.constantFrom(...STAGES),
});

/** How a composition ends; the corrected ones end in another text. */
const ENDINGS = [
  "kept",
  "cancelled",
  "correctedByFinal",
  "correctedBeforeEnd",
  "correctedAfterCommit",
] as const;

const suggestionOn = (from: number, to: number): AISuggestion => ({
  id: "suggestion",
  topic: "",
  severity: "style",
  range: { from, to },
  originalText: "",
  suggestedText: "",
  contextBefore: "",
  contextAfter: "",
  rationale: "",
  status: "pending",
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
          fc.constantFrom(...ENDINGS),
          fc.constantFrom("start", "marker", "end"),
          fc.boolean(),
          fc.boolean(),
          (changes, text, ending, place, isPreviewOn, isRewritten) => {
            const editor = openEditor();
            const { view } = editor;
            const show = (value: string) =>
              setTemplatePreviewValues(view(), {
                mode: "plain",
                values: { client: value },
              });
            const push = ({
              key,
              payload,
            }:
              | ReturnType<typeof setAISuggestionsMeta>
              | ReturnType<typeof setAICitationsMeta>
              | ReturnType<typeof setActiveCitationMeta>) =>
              view().dispatch(view().state.tr.setMeta(key, payload));
            try {
              view().dispatch(
                view().state.tr.setSelection(
                  TextSelection.create(view().state.doc, 1 + CARETS[place]),
                ),
              );
              let shown: string | undefined;
              if (isPreviewOn) {
                shown = "first";
                show(shown);
              }
              /** The text the composition stands for, as far as it has come. */
              let composed: string = text;
              const { from } = view().state.selection;
              const at = from - 1;
              const marked = new Map<string, (typeof TARGETS)[number]>();
              const change = (stage: Stage) => {
                for (const [index, { push: pushed }] of changes
                  .filter((step) => step.at === stage)
                  .entries()) {
                  if (pushed.type === "preview") {
                    const value = `${stage}-${index}`;
                    if (pushed.plugin !== "keep")
                      editor.replacePreview(
                        pushed.plugin === "remove"
                          ? []
                          : [createTemplatePreviewValuesPlugin()],
                      );
                    if (pushed.plugin !== "remove") show(value);
                    shown =
                      editor.hostPreview().length === 0 ? undefined : value;
                    continue;
                  }
                  const read = view().state.doc.textContent;
                  // A refused proposal is not on show, so nothing stands on it.
                  const isComposedShown =
                    pushed.target === "composed" && read.includes(composed);
                  const target =
                    pushed.target === "composed" && !isComposedShown
                      ? "Alpha"
                      : pushed.target;
                  const word = target === "composed" ? composed : target;
                  const start = 1 + read.indexOf(word);
                  const range = { from: start, to: start + word.length };
                  marked.set(pushed.type, target);
                  push(
                    pushed.type === "suggestion"
                      ? setAISuggestionsMeta([
                          suggestionOn(range.from, range.to),
                        ])
                      : setAICitationsMeta([{ id: "citation", ...range }]),
                  );
                }
              };
              const send = (type: string, data: string) => {
                const event = new CompositionEvent(type, { bubbles: true });
                // The test DOM keeps no text on this event.
                Object.defineProperty(event, "data", { value: data });
                view().dom.dispatchEvent(event);
              };
              const propose = (
                data: string,
                inputType: "insertCompositionText" | "insertFromComposition",
                replaced: number,
              ) => {
                view().dom.dispatchEvent(
                  new InputEvent("beforeinput", {
                    inputType,
                    data,
                    isComposing: inputType === "insertCompositionText",
                    bubbles: true,
                  }),
                );
                const { tr, schema } = view().state;
                tr.insertText(data, from, from + replaced);
                // A refused proposal is off the view, and a correction then
                // replaces nothing: it is the next letter.
                if (isRewritten && !ending.startsWith("corrected"))
                  tr.addMark(from, from + data.length, schema.mark("bold"));
                view().dispatch(tr.setMeta("composition", 1));
              };

              send("compositionstart", "");
              change("started");
              // The browser composes where its caret stood, whatever is shown.
              expect(view().state.selection.from).toBe(from);
              propose(text, "insertCompositionText", 0);
              change("shown");
              const corrected = `${text}済`;
              let final = text;
              switch (ending) {
                case "kept":
                  send("compositionend", text);
                  break;
                case "cancelled":
                  send("compositionend", "");
                  final = "";
                  break;
                case "correctedByFinal":
                  propose(corrected, "insertFromComposition", text.length);
                  composed = corrected;
                  change("ended");
                  send("compositionend", corrected);
                  final = corrected;
                  break;
                case "correctedBeforeEnd": {
                  // The browser names the text it replaces.
                  const start = view().domAtPos(from);
                  const end = view().domAtPos(
                    from + view().state.doc.content.size - (SOURCE.length + 2),
                  );
                  const event = new InputEvent("beforeinput", {
                    inputType: "insertReplacementText",
                    data: corrected,
                    bubbles: true,
                    cancelable: true,
                  });
                  Object.defineProperty(event, "getTargetRanges", {
                    value: () => [
                      {
                        startContainer: start.node,
                        startOffset: start.offset,
                        endContainer: end.node,
                        endOffset: end.offset,
                      },
                    ],
                  });
                  view().dom.dispatchEvent(event);
                  composed = corrected;
                  final = corrected;
                  break;
                }
                case "correctedAfterCommit":
                  send("compositionend", text);
                  break;
                default:
                  ending satisfies never;
              }
              if (ending !== "correctedByFinal") change("ended");
              jest.runAllTimers();
              change("settled");
              if (ending === "correctedAfterCommit") {
                // A browser leaves its caret behind the text it wrote.
                const caret = view().domAtPos(view().state.selection.head);
                document.getSelection()?.collapse(caret.node, caret.offset);
                propose(corrected, "insertFromComposition", text.length);
                final = corrected;
                jest.runAllTimers();
              }
              push(setActiveCitationMeta("citation"));

              const { state } = view();
              const expected = SOURCE.slice(0, at) + final + SOURCE.slice(at);
              expect(editor.refusals).toEqual([]);
              expect(state.doc.textContent).toBe(expected);
              expect(
                state.plugins.filter(templatePreviewValuesKey.owns),
              ).toEqual(editor.hostPreview());
              const entries = templatePreviewValuesKey
                .getState(state)
                ?.entries.map(({ value }) => value);
              if (editor.hostPreview().length === 0)
                expect(entries).toBeUndefined();
              else
                expect(entries).toEqual(
                  shown !== undefined && expected.includes(MARKER)
                    ? [shown]
                    : [],
                );
              const suggested = aiSuggestionDecorationsKey
                .getState(state)
                ?.suggestions.map(({ range }) => range);
              const cited = aiCitationDecorationsKey
                .getState(state)
                ?.decorationSet.find();
              for (const [type, ranges] of [
                ["suggestion", suggested],
                ["citation", cited],
              ] as const) {
                const target = marked.get(type);
                // A later correction is an edit of its own to the marked text.
                if (target === "composed" && ending === "correctedAfterCommit")
                  continue;
                const read = (ranges ?? [])
                  .filter((range) => range.from < range.to)
                  .map((range) => state.doc.textBetween(range.from, range.to));
                const word = target === "composed" ? final : target;
                expect({ type, read }).toEqual({
                  type,
                  read: word === undefined || word === "" ? [] : [word],
                });
              }
            } finally {
              editor.close();
            }
          },
        ),
        { id: "view-state-in-a-composition", numRuns: 400 },
      );
    } finally {
      jest.useRealTimers();
    }
  },
  propertyTestTimeout(30_000),
);
