import { panic } from "better-result";
import { afterAll, beforeAll, expect, jest, test } from "bun:test";
import * as fc from "fast-check";
import { Plugin, TextSelection } from "prosemirror-state";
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

type HostParts = {
  observers?: Plugin[];
  onTransaction?: (options: { docChanged: boolean }) => void;
};

const openEditor = (
  mode: "editing" | "suggesting" = "editing",
  { observers = [], onTransaction = () => {} }: HostParts = {},
) => {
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
    getExternalPlugins: () => [...ranged, ...preview, ...observers],
    getReadOnly: () => false,
    getDocumentIdentity: () => "view-state",
    getEditingMode: () => mode,
    getSuggestionAuthor: () => "writer",
    getDocumentContext: () => source,
    onTransaction,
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
  async () => {
    jest.useFakeTimers();
    try {
      await assertProperty(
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
              let final: string = text;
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

/** What a host may tell the view, and before which step of a composition. */
const messageArb = fc.record({
  before: fc.nat(3),
  message: fc.oneof(
    fc.record({
      type: fc.constant("preview" as const),
      value: fc.constantFrom<string | null>(null, "Beta", "Gamma"),
    }),
    fc.record({
      type: fc.constantFrom("suggestion" as const, "citation" as const),
      target: fc.constantFrom(...TARGETS),
    }),
  ),
});
type HostMessage =
  typeof messageArb extends fc.Arbitrary<infer Value>
    ? Value extends { message: infer Message }
      ? Message
      : never
    : never;

const compositionArb = fc.record({
  mode: fc.constantFrom("editing" as const, "suggesting" as const),
  anchor: fc.nat(SOURCE.length),
  /** The text selected when it starts. */
  selected: fc.integer({ min: 0, max: 3 }),
  /** Letters before the caret that the input method takes into its text. */
  taken: fc.integer({ min: 0, max: 2 }),
  updates: fc.uniqueArray(fc.constantFrom("漢", "漢字", "漢字仮"), {
    minLength: 1,
    maxLength: 3,
  }),
  isCancelled: fc.boolean(),
  isPreviewOn: fc.boolean(),
  messages: fc.array(messageArb, { minLength: 1, maxLength: 5 }),
});
type Composition =
  typeof compositionArb extends fc.Arbitrary<infer Value> ? Value : never;

/** The document a composition leaves, with the messages in it or after it. */
const composeWithMessages = (
  {
    mode,
    anchor,
    selected,
    taken,
    updates,
    isCancelled,
    isPreviewOn,
    messages,
  }: Composition,
  delivery: "during" | "after",
) => {
  const editor = openEditor(mode);
  const { view } = editor;
  /** A word the composition writes into reads another way during it. */
  let isWrittenInto = (_target: (typeof TARGETS)[number]) => false;
  const tell = (message: HostMessage, composed: string) => {
    if (message.type === "preview") {
      setTemplatePreviewValues(
        view(),
        message.value === null
          ? null
          : { mode: "plain", values: { client: message.value } },
      );
      return;
    }
    const word = message.target === "composed" ? composed : message.target;
    const at = view().state.doc.textContent.indexOf(word);
    const range = { from: 1 + at, to: 1 + at + word.length };
    const isShown = word !== "" && at >= 0 && !isWrittenInto(message.target);
    const { key, payload } =
      message.type === "suggestion"
        ? setAISuggestionsMeta(
            isShown ? [suggestionOn(range.from, range.to)] : [],
          )
        : setAICitationsMeta(isShown ? [{ id: "citation", ...range }] : []);
    view().dispatch(view().state.tr.setMeta(key, payload));
  };
  const send = (type: string, data: string) => {
    const event = new CompositionEvent(type, { bubbles: true });
    // The test DOM keeps no text on this event.
    Object.defineProperty(event, "data", { value: data });
    view().dom.dispatchEvent(event);
  };
  try {
    const { doc } = view().state;
    const from = 1 + anchor;
    const to = Math.min(1 + SOURCE.length, from + selected);
    if (isPreviewOn) tell({ type: "preview", value: "Alpha" }, "");
    view().dispatch(
      view().state.tr.setSelection(TextSelection.create(doc, from, to)),
    );
    const { selection } = view().state;
    const start = Math.max(1, selection.from - (selection.empty ? taken : 0));
    const tail = doc.content.size - selection.to;
    isWrittenInto = (target) => {
      const at = 1 + SOURCE.indexOf(target);
      return at > 0 && start < at + target.length && selection.to > at;
    };
    send("compositionstart", "");
    let shown = "";
    const stepOf = ({ before }: (typeof messages)[number]) =>
      Math.min(before, updates.length);
    const deliver = (step: number) => {
      if (delivery === "after") return;
      for (const each of messages)
        if (stepOf(each) === step) tell(each.message, shown);
    };
    deliver(0);
    for (const [index, text] of updates.entries()) {
      send("compositionupdate", text);
      view().dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertCompositionText",
          data: text,
          isComposing: true,
          bubbles: true,
        }),
      );
      const { tr } = view().state;
      tr.insertText(text, start, tr.doc.content.size - tail);
      view().dispatch(tr.setMeta("composition", 1));
      shown = text;
      deliver(index + 1);
    }
    send("compositionend", isCancelled ? "" : shown);
    jest.runAllTimers();
    if (delivery === "after") {
      // Only what each was told last counts.
      const last = new Map(
        messages
          .toSorted((one, other) => stepOf(one) - stepOf(other))
          .map((each) => [each.message.type, each] as const),
      );
      for (const each of last.values())
        tell(each.message, isCancelled || stepOf(each) === 0 ? "" : shown);
    }
    const { state } = view();
    return {
      refusals: editor.refusals,
      text: state.doc.textContent,
      caret: [state.selection.anchor, state.selection.head],
      preview: templatePreviewValuesKey.getState(state)?.entries,
      suggested: aiSuggestionDecorationsKey
        .getState(state)
        ?.suggestions.map(({ range }) => range)
        .filter((range) => range.from < range.to),
      cited: aiCitationDecorationsKey
        .getState(state)
        ?.decorationSet.find()
        .map((range) => ({ from: range.from, to: range.to })),
    };
  } finally {
    editor.close();
  }
};

test(
  "what a host shows during a composition leaves what the same shown after it leaves",
  async () => {
    jest.useFakeTimers();
    try {
      await assertProperty(
        fc.property(compositionArb, (composition) => {
          const during = composeWithMessages(composition, "during");
          const after = composeWithMessages(composition, "after");
          expect(during.refusals).toEqual([]);
          expect(during).toEqual(after);
        }),
        { id: "view-state-during-and-after-a-composition", numRuns: 400 },
      );
    } finally {
      jest.useRealTimers();
    }
  },
  propertyTestTimeout(30_000),
);

/** Compose over the text from `from` to `to`, telling the host's part in it. */
const composeOnce = (
  view: () => EditorView,
  { from, to, text }: { from: number; to: number; text: string },
  { shown, end }: { shown: () => void; end: string },
) => {
  const send = (type: string, data: string) => {
    const event = new CompositionEvent(type, { bubbles: true });
    Object.defineProperty(event, "data", { value: data });
    view().dom.dispatchEvent(event);
  };
  send("compositionstart", "");
  view().dispatch(
    view().state.tr.insertText(text, from, to).setMeta("composition", 1),
  );
  shown();
  send("compositionend", end);
  jest.runAllTimers();
};
const caretAt = (view: EditorView, anchor: number, head = anchor) =>
  view.dispatch(
    view.state.tr.setSelection(
      TextSelection.create(view.state.doc, anchor, head),
    ),
  );
const suggest = (view: EditorView, from: number, to: number) => {
  const { key, payload } = setAISuggestionsMeta([suggestionOn(from, to)]);
  view.dispatch(view.state.tr.setMeta(key, payload));
};
const suggestedText = ({ state }: EditorView) =>
  (aiSuggestionDecorationsKey.getState(state)?.suggestions ?? []).map(
    ({ range }) => state.doc.textBetween(range.from, range.to),
  );

test("a value shown and cleared during a composition leaves the caret in the marker", () => {
  jest.useFakeTimers();
  const { view, close } = openEditor();
  try {
    const caret = 1 + CARETS.marker;
    caretAt(view(), caret);
    composeOnce(
      view,
      { from: caret, to: caret, text: "i" },
      {
        shown: () => {
          setTemplatePreviewValues(view(), {
            mode: "plain",
            values: { cliient: "Beta" },
          });
          setTemplatePreviewValues(view(), null);
        },
        end: "i",
      },
    );
    expect(view().state.selection.head).toBe(caret + 1);
  } finally {
    close();
    jest.useRealTimers();
  }
});

test("a suggestion on composed text leaves with it, not onto the letter it replaced", () => {
  jest.useFakeTimers();
  const { view, close } = openEditor();
  try {
    caretAt(view(), 3);
    composeOnce(
      view,
      { from: 2, to: 3, text: "漢" },
      { shown: () => suggest(view(), 2, 3), end: "" },
    );
    expect(view().state.doc.textContent).toBe(SOURCE);
    expect(suggestedText(view())).toEqual([""]);
  } finally {
    close();
    jest.useRealTimers();
  }
});

test("a suggestion on suggested text leaves out the struck text beside it", () => {
  jest.useFakeTimers();
  const { view, close } = openEditor("suggesting");
  try {
    caretAt(view(), 2, 5);
    composeOnce(
      view,
      { from: 2, to: 5, text: "漢" },
      { shown: () => suggest(view(), 2, 3), end: "漢" },
    );
    expect(view().state.doc.textContent).toBe(`Alph漢${SOURCE.slice(4)}`);
    expect(suggestedText(view())).toEqual(["漢"]);
  } finally {
    close();
    jest.useRealTimers();
  }
});

const PREVIEW_AT_START = { from: 1, to: 1, text: "漢" } as const;
const showValue = (view: EditorView, client: string) =>
  setTemplatePreviewValues(view, { mode: "plain", values: { client } });
const shownValues = ({ state }: EditorView) =>
  (templatePreviewValuesKey.getState(state)?.entries ?? []).map(
    ({ value }) => value,
  );

test("a value a host answers with during a composition is the one that stays", () => {
  jest.useFakeTimers();
  let hasAnswered = false;
  const answering = new Plugin({
    view: () => ({
      update: (view) => {
        if (hasAnswered || shownValues(view)[0] !== "Beta") return;
        hasAnswered = true;
        showValue(view, "Gamma");
      },
    }),
  });
  const { view, close } = openEditor("editing", { observers: [answering] });
  try {
    caretAt(view(), 1);
    composeOnce(view, PREVIEW_AT_START, {
      shown: () => showValue(view(), "Beta"),
      end: "漢",
    });
    expect(shownValues(view())).toEqual(["Gamma"]);
  } finally {
    close();
    jest.useRealTimers();
  }
});

test("a message a plugin turned down is not repeated after a composition", () => {
  jest.useFakeTimers();
  const { view, close, replacePreview } = openEditor();
  try {
    const { spec } = createTemplatePreviewValuesPlugin();
    replacePreview([
      new Plugin({
        ...spec,
        filterTransaction: (tr) => tr.getMeta("turnedDown") !== true,
      }),
    ]);
    caretAt(view(), 1);
    composeOnce(view, PREVIEW_AT_START, {
      shown: () => {
        showValue(view(), "Beta");
        view().dispatch(
          view()
            .state.tr.setMeta(templatePreviewValuesKey.key, null)
            .setMeta("turnedDown", true),
        );
      },
      end: "漢",
    });
    expect(shownValues(view())).toEqual(["Beta"]);
  } finally {
    close();
    jest.useRealTimers();
  }
});

test("a plugin taken out during a composition comes back without its value", () => {
  jest.useFakeTimers();
  const { view, close, hostPreview, replacePreview } = openEditor();
  try {
    const kept = hostPreview();
    caretAt(view(), 1);
    composeOnce(view, PREVIEW_AT_START, {
      shown: () => {
        showValue(view(), "Beta");
        replacePreview([]);
        replacePreview(kept);
        expect(shownValues(view())).toEqual([]);
      },
      end: "漢",
    });
    expect(shownValues(view())).toEqual([]);
  } finally {
    close();
    jest.useRealTimers();
  }
});

test("a value stays shown when the host fails on the composition's commit", () => {
  jest.useFakeTimers();
  let isFailing = false;
  const { view, close } = openEditor("editing", {
    onTransaction: ({ docChanged }) => {
      if (docChanged && isFailing) panic("The host failed");
    },
  });
  try {
    caretAt(view(), 1);
    isFailing = true;
    let failure: unknown;
    try {
      composeOnce(view, PREVIEW_AT_START, {
        shown: () => showValue(view(), "Beta"),
        end: "漢",
      });
    } catch (error) {
      failure = error;
    }
    expect(String(failure)).toContain("The host failed");
    expect(shownValues(view())).toEqual(["Beta"]);
  } finally {
    isFailing = false;
    close();
    jest.useRealTimers();
  }
});
