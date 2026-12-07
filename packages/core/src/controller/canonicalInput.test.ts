import { GlobalRegistrator } from "@happy-dom/global-registrator";
import {
  afterAll,
  afterEach,
  beforeAll,
  describe,
  expect,
  setDefaultTimeout,
  test,
} from "bun:test";
import fc from "fast-check";
import { Fragment, Schema, Slice } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";
import { ReplaceStep } from "prosemirror-transform";
import { EditorView } from "prosemirror-view";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createCanonicalInputBoundary } from "./canonicalInput";

setDefaultTimeout(propertyTestTimeout(30_000));

const schema = new Schema({
  nodes: {
    doc: { content: "block+" },
    paragraph: { content: "inline*", group: "block", toDOM: () => ["p", 0] },
    image: {
      inline: true,
      group: "inline",
      atom: true,
      attrs: { rId: {} },
      toDOM: (node) => ["img", { "data-rid": node.attrs["rId"] }],
    },
    // An inline content control: an inline node holding text.
    control: {
      inline: true,
      group: "inline",
      content: "text*",
      toDOM: () => ["span", { "data-control": "" }, 0],
    },
    text: { group: "inline" },
  },
  marks: { strong: { toDOM: () => ["strong", 0] } },
});

type CanonicalReplacement = Parameters<
  Parameters<typeof createCanonicalInputBoundary>[0]["replace"]
>[0];

const views: EditorView[] = [];

/**
 * Every deleting input type of the Input Events specification, and what the
 * session does with it outside a composition: it deletes, or it refuses.
 * None may reach the browser unhandled.
 */
const DELETING_INPUT_OUTCOMES = {
  deleteContentBackward: "handled",
  deleteContentForward: "handled",
  deleteWordBackward: "handled",
  deleteWordForward: "handled",
  deleteSoftLineBackward: "handled",
  deleteSoftLineForward: "handled",
  deleteHardLineBackward: "handled",
  deleteHardLineForward: "handled",
  deleteEntireSoftLine: "handled",
  deleteContent: "refused",
  deleteByCut: "refused",
  deleteByDrag: "refused",
  deleteCompositionText: "refused",
  deleteByComposition: "refused",
} as const satisfies Record<string, "handled" | "refused">;

/** A beforeinput whose browser target range covers the paragraph's text from `start` to `end`. */
const measuredDeletionEvent = (
  view: EditorView,
  inputType: string,
  cancelable: boolean,
  start: number,
  end: number,
) => {
  const text = view.dom.querySelector("p")?.firstChild;
  if (!text) throw new Error("No text node");
  const range = document.createRange();
  range.setStart(text, start);
  range.setEnd(text, end);
  const event = new InputEvent("beforeinput", { inputType, cancelable });
  Object.defineProperty(event, "getTargetRanges", { value: () => [range] });
  return event;
};

const createRig = (from = 2, to = from) => {
  const inputs: CanonicalReplacement[] = [];
  const compositionTransitions: string[] = [];
  const refusals: string[] = [];
  const history: string[] = [];
  const groupBoundaries: number[] = [];
  /** What the view showed each time a composition asked for layout. */
  const shown: string[] = [];
  const boundary = createCanonicalInputBoundary({
    replace: (input) => inputs.push(input),
    compositionShown: () => shown.push(view.state.doc.textContent),
    breakUndoGroup: () => {
      groupBoundaries.push(1);
    },
    beginComposition: () => {
      compositionTransitions.push("begin");
      return true;
    },
    endComposition: () => compositionTransitions.push("end"),
    refuse: (reason) => refusals.push(reason),
    undo: () => {
      history.push("undo");
      return true;
    },
    redo: () => {
      history.push("redo");
      return true;
    },
  });
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, schema.text("A😀B")),
  ]);
  const mount = document.createElement("div");
  document.body.append(mount);
  const view = new EditorView(mount, {
    state: EditorState.create({
      doc,
      selection: TextSelection.create(doc, from, to),
    }),
    handleTextInput: boundary.handleTextInput,
    handleKeyDown: boundary.handleKeyDown,
    handleDOMEvents: boundary.handleDOMEvents,
    dispatchTransaction(transaction) {
      if (boundary.acceptComposition(view, transaction)) return;
      if (transaction.docChanged) {
        if (!boundary.commitNativeProposal(view, transaction))
          boundary.refuseNativeMutation(view);
        view.updateState(view.state);
        return;
      }
      view.updateState(view.state.apply(transaction));
    },
  });
  views.push(view);
  return {
    boundary,
    view,
    inputs,
    refusals,
    history,
    compositionTransitions,
    groupBoundaries,
    shown,
  };
};

beforeAll(() => GlobalRegistrator.register());
afterEach(() => {
  for (const view of views.splice(0)) {
    const mount = view.dom.parentElement;
    view.destroy();
    mount?.remove();
  }
  document.body.replaceChildren();
});
afterAll(() => GlobalRegistrator.unregister());

describe("canonical input boundary", () => {
  test("structural key and native input hooks lower once without authorizing PM mutation", () => {
    const { view } = createRig(1);
    const structure: string[] = [];
    const commands: string[] = [];
    const inputs: CanonicalReplacement[] = [];
    const boundary = createCanonicalInputBoundary({
      structure: (intent) => structure.push(intent),
      command: (name) => commands.push(name),
      replace: (input) => inputs.push(input),
      refuse: (reason) => {
        throw new TypeError(reason);
      },
      undo: () => false,
      redo: () => false,
    });
    for (const init of [
      { key: "Enter" },
      { key: "Enter", shiftKey: true },
      { key: "Enter", ctrlKey: true },
      { key: "Backspace" },
      { key: "Tab" },
      { key: "b", metaKey: true },
    ]) {
      const event = new KeyboardEvent("keydown", { ...init, cancelable: true });
      expect(boundary.handleKeyDown(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
    }
    for (const inputType of [
      "insertParagraph",
      "insertLineBreak",
      "deleteContentBackward",
    ]) {
      const event = new InputEvent("beforeinput", {
        inputType,
        cancelable: true,
      });
      expect(boundary.handleDOMEvents.beforeinput(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
    }
    expect(structure).toEqual([
      "split",
      "lineBreak",
      "pageBreak",
      "joinBackward",
      // Tab at the very start of a paragraph indents its first line.
      "indentParagraphs",
      "split",
      "lineBreak",
      "joinBackward",
    ]);
    expect(commands).toEqual(["toggleBold"]);
    expect(inputs).toEqual([]);
    expect(
      boundary.takeNativeProposal(
        view.state,
        view.state.tr.insertText("foreign", 1),
      ),
    ).toBeNull();
  });

  test("generated Enter modifier traces refuse native composition lag without editing callbacks", () => {
    assertProperty(
      fc.property(
        fc.array(
          fc.record({
            shiftKey: fc.boolean(),
            ctrlKey: fc.boolean(),
            metaKey: fc.boolean(),
            altKey: fc.boolean(),
          }),
          { minLength: 8, maxLength: 16 },
        ),
        (modifiers) => {
          const { view } = createRig();
          // PM's public native composition state can precede our compositionstart lifecycle.
          Object.defineProperty(view, "composing", {
            value: true,
            configurable: true,
          });
          const before = view.state;
          const structures: string[] = [];
          const commands: string[] = [];
          const inputs: CanonicalReplacement[] = [];
          const transitions: string[] = [];
          const history: string[] = [];
          const refusalCounts = new Map<string, number>();
          let prevented = 0;
          const boundary = createCanonicalInputBoundary({
            replace: (input) => inputs.push(input),
            structure: (intent) => structures.push(intent),
            command: (name) => commands.push(name),
            beginComposition: () => {
              transitions.push("begin");
              return true;
            },
            endComposition: () => transitions.push("end"),
            refuse: (reason) =>
              refusalCounts.set(reason, (refusalCounts.get(reason) ?? 0) + 1),
            undo: () => {
              history.push("undo");
              return true;
            },
            redo: () => {
              history.push("redo");
              return true;
            },
          });
          for (const [index, modifier] of modifiers.entries()) {
            const event = new KeyboardEvent("keydown", {
              key: "Enter",
              ...modifier,
              cancelable: true,
            });
            expect(view.composing).toBe(true);
            expect(boundary.isComposing).toBe(false);
            expect(boundary.handleKeyDown(view, event)).toBe(true);
            expect(event.defaultPrevented).toBe(true);
            prevented += Number(event.defaultPrevented);
            expect(view.state).toBe(before);
            expect(structures).toEqual([]);
            expect(commands).toEqual([]);
            expect(inputs).toEqual([]);
            expect(transitions).toEqual([]);
            expect(history).toEqual([]);
            expect([...refusalCounts]).toEqual([
              [
                "Paragraph structure edits are unavailable during composition.",
                index + 1,
              ],
            ]);
          }
          expect(prevented).toBe(modifiers.length);
          expect(boundary.isComposing).toBe(false);
        },
      ),
      {
        numRuns: 100,
        id: "generated Enter modifier traces refuse native composition lag without editing callbacks",
      },
    );
  });

  test.each([
    "keydown",
    "mousedown",
    "blur",
    "paste",
    "cut",
    "drop",
    "compositionstart",
  ] as const)(
    "%s expires the preceding gesture's native proposal",
    (gesture) => {
      const { boundary, view, inputs } = createRig();
      boundary.handleDOMEvents.beforeinput(
        view,
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "x",
        }),
      );
      const proposed = view.state.tr.insertText("x", 2);
      if (gesture === "keydown")
        boundary.handleKeyDown(
          view,
          new KeyboardEvent("keydown", { key: "ArrowLeft" }),
        );
      else if (gesture === "paste" || gesture === "cut" || gesture === "drop")
        boundary.handleDOMEvents[gesture](
          view,
          new Event(gesture, { cancelable: true }),
        );
      else boundary.handleDOMEvents[gesture](view);
      expect(boundary.takeNativeProposal(view.state, proposed)).toBeNull();
      expect(inputs).toEqual([]);
      boundary.reset();
    },
  );

  test("Shift+Tab outside a list consumes the gesture without inserting a tab", () => {
    const { view } = createRig();
    const structures: string[] = [];
    const boundary = createCanonicalInputBoundary({
      replace: () => {
        throw new TypeError("Shift+Tab must not author text.");
      },
      structure: (intent) => structures.push(intent),
      undo: () => false,
      redo: () => false,
      refuse: (reason) => {
        throw new TypeError(reason);
      },
    });
    const before = view.state;
    const event = new KeyboardEvent("keydown", {
      key: "Tab",
      shiftKey: true,
      cancelable: true,
    });
    expect(boundary.handleKeyDown(view, event)).toBe(true);
    expect(event.defaultPrevented).toBe(true);
    expect(structures).toEqual([]);
    expect(view.state).toBe(before);
  });

  test("each refused keyboard gesture surfaces its own refusal without a browser input event", () => {
    const { boundary, view, refusals, groupBoundaries } = createRig();
    for (let index = 0; index < 3; index++) {
      boundary.handleKeyDown(
        view,
        new KeyboardEvent("keydown", { key: "Enter", cancelable: true }),
      );
    }
    expect(refusals).toHaveLength(3);
    expect(groupBoundaries).toHaveLength(3);
  });

  test("typing gestures preserve runs; navigation and refused clipboard gestures close them", () => {
    const { boundary, view, groupBoundaries } = createRig();
    for (const key of ["a", "b", "Backspace", "Delete"]) {
      boundary.handleKeyDown(view, new KeyboardEvent("keydown", { key }));
    }
    expect(groupBoundaries).toEqual([]);
    for (const key of ["ArrowLeft", "Home", "Tab"]) {
      boundary.handleKeyDown(view, new KeyboardEvent("keydown", { key }));
    }
    expect(groupBoundaries).toHaveLength(3);
    boundary.handleDOMEvents.paste(
      view,
      new Event("paste", { cancelable: true }),
    );
    boundary.handleDOMEvents.cut(view, new Event("cut", { cancelable: true }));
    boundary.handleDOMEvents.drop(
      view,
      new Event("drop", { cancelable: true }),
    );
    expect(groupBoundaries).toHaveLength(6);
  });

  test("every structural or modifier refusal closes its gesture exactly once", () => {
    const { boundary, view, groupBoundaries, refusals } = createRig();
    const gestures = [
      { key: "Enter" },
      { key: "Enter", ctrlKey: true },
      { key: "Enter", metaKey: true },
    ];
    for (const [index, gesture] of gestures.entries()) {
      const event = new KeyboardEvent("keydown", {
        ...gesture,
        cancelable: true,
      });
      expect(boundary.handleKeyDown(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
      expect(groupBoundaries).toHaveLength(index + 1);
      expect(refusals).toHaveLength(index + 1);
    }
  });

  test("cancelable beforeinput emits one classified intent without a PM edit", () => {
    const { boundary, view, inputs } = createRig(2, 4);
    const original = view.state;
    const event = new InputEvent("beforeinput", {
      inputType: "insertText",
      data: "𐐀",
      cancelable: true,
    });
    expect(boundary.handleDOMEvents.beforeinput(view, event)).toBe(true);
    expect(event.defaultPrevented).toBe(true);
    expect(inputs).toEqual([{ from: 2, to: 4, text: "𐐀", semantic: "typing" }]);
    expect(view.state).toBe(original);
  });

  test("cancelable beforeinput authorization expires before any later native flush", () => {
    const { boundary, view, inputs, refusals } = createRig();
    boundary.handleDOMEvents.beforeinput(
      view,
      new InputEvent("beforeinput", {
        inputType: "insertText",
        data: "a",
        cancelable: true,
      }),
    );
    boundary.handleTextInput(view, 2, 2, "b");
    expect(inputs).toEqual([{ from: 2, to: 2, text: "a", semantic: "typing" }]);
    expect(refusals).toHaveLength(1);
  });

  test("an unaddressable cancelable replacement is refused before its DOM mutation", () => {
    const { boundary, view, inputs, refusals } = createRig();
    const event = new InputEvent("beforeinput", {
      inputType: "insertReplacementText",
      data: "x",
      cancelable: true,
    });
    expect(boundary.handleDOMEvents.beforeinput(view, event)).toBe(true);
    expect(event.defaultPrevented).toBe(true);
    boundary.handleTextInput(view, 2, 2, "x");
    expect(inputs).toEqual([]);
    expect(refusals).toHaveLength(1);
  });

  test.each([
    { key: "Backspace", from: 4, to: 4 },
    { key: "Delete", from: 2, to: 2 },
    { key: "Delete", from: 2, to: 4 },
  ])(
    "$key deletes complete code points or the selection",
    ({ key, from, to }) => {
      const { boundary, view, inputs } = createRig(from, to);
      const event = new KeyboardEvent("keydown", { key, cancelable: true });
      expect(boundary.handleKeyDown(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
      expect(inputs).toEqual([
        {
          from: 2,
          to: 4,
          text: "",
          semantic: key === "Backspace" ? "deleteBackward" : "deleteForward",
        },
      ]);
      expect(view.state.doc.textContent).toBe("A😀B");
    },
  );

  test.each(["deleteContentBackward", "deleteContentForward"])(
    "%s beforeinput emits one complete-character deletion",
    (inputType) => {
      const { boundary, view, inputs } = createRig(
        inputType.endsWith("Backward") ? 4 : 2,
      );
      const event = new InputEvent("beforeinput", {
        inputType,
        cancelable: true,
      });
      expect(boundary.handleDOMEvents.beforeinput(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
      expect(inputs).toEqual([
        {
          from: 2,
          to: 4,
          text: "",
          semantic: inputType.endsWith("Backward")
            ? "deleteBackward"
            : "deleteForward",
        },
      ]);
    },
  );

  test.each([
    ["deleteWordBackward", "deleteBackward"],
    ["deleteWordForward", "deleteForward"],
    ["deleteSoftLineBackward", "deleteBackward"],
    ["deleteHardLineForward", "deleteForward"],
  ] as const)(
    "%s deletes the range the browser names",
    (inputType, semantic) => {
      const { boundary, view, inputs, refusals } = createRig(2);
      const event = measuredDeletionEvent(view, inputType, true, 0, 3);
      expect(boundary.handleDOMEvents.beforeinput(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
      expect(refusals).toEqual([]);
      expect(inputs).toEqual([{ from: 1, to: 4, text: "", semantic }]);
    },
  );

  test.each([
    { key: "Backspace", ctrlKey: true },
    { key: "Delete", ctrlKey: true },
    { key: "Backspace", altKey: true },
    { key: "Delete", altKey: true },
    { key: "Backspace", metaKey: true },
    { key: "Delete", metaKey: true },
  ])(
    "a modified $key at a caret inside text is left to the browser before any key handling",
    (gesture) => {
      const { boundary, view, inputs, refusals, groupBoundaries } =
        createRig(2);
      const before = view.state;
      const event = new KeyboardEvent("keydown", {
        ...gesture,
        cancelable: true,
      });
      // Taken before ProseMirror's own key handling, which would delete an
      // inline node beside the caret natively, without preventing the
      // browser's beforeinput that measures the deletion.
      expect(boundary.handleDOMEvents.keydown(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(false);
      expect(groupBoundaries).toHaveLength(1);
      expect(inputs).toEqual([]);
      expect(refusals).toEqual([]);
      expect(view.state).toBe(before);
    },
  );

  test.each([
    { key: "Backspace", from: 1, to: 1 },
    { key: "Delete", from: 5, to: 5 },
    { key: "Backspace", from: 1, to: 4 },
  ])(
    "a modified $key at a paragraph edge or over a selection ($from to $to) deletes as the plain key",
    ({ key, from, to }) => {
      const { boundary, view } = createRig(from, to);
      const event = new KeyboardEvent("keydown", {
        key,
        ctrlKey: true,
        cancelable: true,
      });
      expect(boundary.handleDOMEvents.keydown(view, event)).toBe(false);
      expect(boundary.handleKeyDown(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
    },
  );

  test.each(Object.entries(DELETING_INPUT_OUTCOMES))(
    "%s is %s before the browser mutates",
    (inputType, outcome) => {
      // Forward over "😀" after the caret, otherwise over "A" before it.
      const [start, end] = inputType.endsWith("Forward")
        ? ([1, 3] as const)
        : ([0, 1] as const);
      const cancelable = createRig(2);
      const before = cancelable.view.state;
      const event = measuredDeletionEvent(
        cancelable.view,
        inputType,
        true,
        start,
        end,
      );
      expect(
        cancelable.boundary.handleDOMEvents.beforeinput(cancelable.view, event),
      ).toBe(true);
      expect(event.defaultPrevented).toBe(true);
      expect(cancelable.view.state).toBe(before);
      expect(cancelable.inputs).toHaveLength(outcome === "handled" ? 1 : 0);
      expect(cancelable.refusals).toHaveLength(outcome === "refused" ? 1 : 0);
      // A deletion the browser performs anyway becomes the one native
      // proposal of the same range, or is refused.
      const native = createRig(2);
      const proposed = !native.boundary.handleDOMEvents.beforeinput(
        native.view,
        measuredDeletionEvent(native.view, inputType, false, start, end),
      );
      const [input] = cancelable.inputs;
      if (outcome === "refused" || input === undefined) {
        expect(proposed).toBe(false);
        expect(native.refusals).toHaveLength(1);
        return;
      }
      expect(native.refusals).toEqual([]);
      if (proposed)
        expect(
          native.boundary.takeNativeProposal(
            native.view.state,
            native.view.state.tr.delete(input.from, input.to),
          ),
        ).toEqual(input);
    },
  );

  test("a native proposal is accepted exactly once and only at its originating state", () => {
    const { boundary, view, inputs } = createRig(2, 4);
    const propose = () =>
      boundary.handleDOMEvents.beforeinput(
        view,
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "x",
          cancelable: false,
        }),
      );
    expect(propose()).toBe(false);
    const transaction = view.state.tr.insertText("x", 2, 4);
    expect(boundary.takeNativeProposal(view.state, transaction)).toEqual({
      from: 2,
      to: 4,
      text: "x",
      semantic: "typing",
    });
    expect(boundary.takeNativeProposal(view.state, transaction)).toBeNull();
    expect(inputs).toEqual([]);
    propose();
    const previous = view.state;
    view.updateState(
      view.state.apply(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)),
      ),
    );
    expect(
      boundary.takeNativeProposal(
        view.state,
        previous.tr.insertText("x", 2, 4),
      ),
    ).toBeNull();
  });

  test.each([
    "text",
    "range",
    "mark",
    "extraStep",
    "structure",
    "structureFlag",
  ])("a classified native insertion rejects a forged %s proposal", (change) => {
    const { boundary, view } = createRig(2, change === "structureFlag" ? 2 : 4);
    boundary.handleDOMEvents.beforeinput(
      view,
      new InputEvent("beforeinput", {
        inputType: "insertText",
        data: "x",
        cancelable: false,
      }),
    );
    const transaction = view.state.tr;
    switch (change) {
      case "text":
        transaction.insertText("y", 2, 4);
        break;
      case "range":
        transaction.insertText("x", 1, 4);
        break;
      case "mark":
        transaction.addStoredMark(schema.mark("strong")).insertText("x", 2, 4);
        break;
      case "extraStep":
        transaction.insertText("x", 2, 4).insertText("z", 1);
        break;
      case "structure":
        transaction.replaceWith(2, 4, schema.node("paragraph"));
        break;
      case "structureFlag":
        transaction.step(
          new ReplaceStep(
            2,
            2,
            new Slice(Fragment.from(schema.text("x")), 0, 0),
            true,
          ),
        );
        break;
    }
    expect(boundary.takeNativeProposal(view.state, transaction)).toBeNull();
    expect(view.state.doc.textContent).toBe("A😀B");
  });

  test("input flush expires an unused native proposal", async () => {
    const { boundary, view } = createRig();
    boundary.handleDOMEvents.beforeinput(
      view,
      new InputEvent("beforeinput", {
        inputType: "insertText",
        data: "x",
        cancelable: false,
      }),
    );
    boundary.handleDOMEvents.input(view);
    await Promise.resolve();
    expect(
      boundary.takeNativeProposal(view.state, view.state.tr.insertText("x", 2)),
    ).toBeNull();
  });

  test.each([
    { from: 2, to: 2, final: "契約", expectedTo: 2 },
    { from: 2, to: 4, final: "契約", expectedTo: 4 },
  ])(
    "CJK composition at $from..$to lowers one net replacement",
    async ({ from, to, final, expectedTo }) => {
      const {
        boundary,
        view,
        inputs,
        refusals,
        compositionTransitions,
        shown,
      } = createRig(from, to);
      const baseline = view.state;
      expect(boundary.handleDOMEvents.compositionstart(view)).toBe(false);
      expect(boundary.isComposing).toBe(true);
      expect(boundary.handleTextInput(view, from, to, "契")).toBe(false);
      const provisional = new InputEvent("beforeinput", {
        inputType: "insertCompositionText",
        data: "契",
        cancelable: true,
        isComposing: true,
      });
      expect(boundary.handleDOMEvents.beforeinput(view, provisional)).toBe(
        false,
      );
      expect(provisional.defaultPrevented).toBe(false);
      view.dispatch(
        view.state.tr.insertText("契", from, to).setMeta("composition", 1),
      );
      view.dispatch(
        view.state.tr
          .insertText(final, from, from + 1)
          .setMeta("composition", 1),
      );
      expect(view.state.doc.textContent).toBe(
        from === to ? "A契約😀B" : "A契約B",
      );
      expect(inputs).toEqual([]);
      // Each provisional step asks for layout before anything commits.
      expect(shown).toEqual(
        from === to ? ["A契😀B", "A契約😀B"] : ["A契B", "A契約B"],
      );
      expect(
        boundary.handleDOMEvents.compositionend(
          view,
          new Event("compositionend"),
        ),
      ).toBe(false);
      await new Promise<void>((resolve) => setTimeout(resolve, 40));
      expect(inputs).toEqual([
        { from, to: expectedTo, text: final, semantic: "composition" },
      ]);
      expect(view.state).toBe(baseline);
      expect(boundary.isComposing).toBe(false);
      expect(compositionTransitions).toEqual(["begin", "end"]);
      expect(refusals).toEqual([]);
    },
  );

  test("late final flush after the end microtask and duplicate events commit once", async () => {
    const { boundary, view, inputs, refusals, compositionTransitions } =
      createRig(2, 4);
    boundary.handleDOMEvents.compositionstart(view);
    boundary.handleDOMEvents.compositionstart(view);
    view.dispatch(
      view.state.tr.insertText("契", 2, 4).setMeta("composition", 1),
    );
    boundary.handleDOMEvents.compositionend(view, new Event("compositionend"));
    boundary.handleDOMEvents.compositionend(view, new Event("compositionend"));
    await Promise.resolve();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
    expect(inputs).toEqual([]);
    const final = new InputEvent("beforeinput", {
      inputType: "insertFromComposition",
      data: "契約",
      cancelable: true,
    });
    expect(boundary.handleDOMEvents.beforeinput(view, final)).toBe(false);
    expect(final.defaultPrevented).toBe(false);
    expect(boundary.handleTextInput(view, 2, 3, "契約")).toBe(false);
    view.dispatch(
      view.state.tr.insertText("契約", 2, 3).setMeta("composition", 1),
    );
    boundary.handleDOMEvents.input(view);
    boundary.handleDOMEvents.input(view);
    await new Promise<void>((resolve) => setTimeout(resolve, 40));
    expect(inputs).toEqual([
      { from: 2, to: 4, text: "契約", semantic: "composition" },
    ]);
    expect(compositionTransitions).toEqual(["begin", "end"]);
    expect(refusals).toEqual([]);
  });

  test("classified late final input authorizes one flush after PM clears its composition metadata", async () => {
    const { boundary, view, inputs, refusals } = createRig(2, 4);
    boundary.handleDOMEvents.compositionstart(view);
    view.dispatch(
      view.state.tr.insertText("契", 2, 4).setMeta("composition", 1),
    );
    boundary.handleDOMEvents.compositionend(view, new Event("compositionend"));
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
    const final = new InputEvent("beforeinput", {
      inputType: "insertFromComposition",
      data: "契約",
      cancelable: true,
    });
    expect(boundary.handleDOMEvents.beforeinput(view, final)).toBe(false);
    view.dispatch(view.state.tr.insertText("契約", 2, 3));
    expect(view.state.doc.textContent).toBe("A契約B");
    view.dispatch(view.state.tr.insertText("foreign", 1));
    expect(view.state.doc.textContent).toBe("A契約B");
    expect(inputs).toEqual([]);
    expect(refusals).toHaveLength(1);
    boundary.handleDOMEvents.input(view);
    await new Promise<void>((resolve) => setTimeout(resolve, 40));
    expect(inputs).toEqual([
      { from: 2, to: 4, text: "契約", semantic: "composition" },
    ]);
  });

  test("Escape cancels provisional composition and restores its exact baseline", async () => {
    const { boundary, view, inputs, refusals, compositionTransitions } =
      createRig(2, 4);
    const baseline = view.state;
    boundary.handleDOMEvents.compositionstart(view);
    view.dispatch(
      view.state.tr.insertText("契約", 2, 4).setMeta("composition", 1),
    );
    boundary.handleDOMEvents.compositionend(view, new Event("compositionend"));
    const escape = new KeyboardEvent("keydown", {
      key: "Escape",
      cancelable: true,
    });
    expect(boundary.handleKeyDown(view, escape)).toBe(true);
    expect(escape.defaultPrevented).toBe(true);
    await new Promise<void>((resolve) => setTimeout(resolve, 40));
    expect(view.state).toBe(baseline);
    expect(inputs).toEqual([]);
    expect(refusals).toEqual([]);
    expect(compositionTransitions).toEqual(["begin", "end"]);
  });

  test("other transactions and history shortcuts wait for composition", () => {
    const { boundary, view, inputs, refusals, history } = createRig(2, 4);
    boundary.handleDOMEvents.compositionstart(view);
    view.dispatch(
      view.state.tr.insertText("契", 2, 4).setMeta("composition", 1),
    );
    const provisional = view.state;
    view.dispatch(view.state.tr.insertText("foreign", 1));
    expect(view.state).toBe(provisional);
    expect(boundary.isComposing).toBe(true);
    expect(refusals).toHaveLength(1);
    const undo = new KeyboardEvent("keydown", {
      key: "z",
      ctrlKey: true,
      cancelable: true,
    });
    expect(boundary.handleKeyDown(view, undo)).toBe(true);
    expect(undo.defaultPrevented).toBe(true);
    expect(history).toEqual([]);
    expect(inputs).toEqual([]);
    boundary.handleKeyDown(
      view,
      new KeyboardEvent("keydown", { key: "Escape" }),
    );
  });

  test("composition without any net change leaves the journal empty", async () => {
    const { boundary, view, inputs } = createRig(2, 4);
    const baseline = view.state;
    boundary.handleDOMEvents.compositionstart(view);
    view.dispatch(
      view.state.tr.insertText("契", 2, 4).setMeta("composition", 1),
    );
    view.dispatch(
      view.state.tr.insertText("😀", 2, 3).setMeta("composition", 1),
    );
    boundary.handleDOMEvents.compositionend(view, new Event("compositionend"));
    await new Promise<void>((resolve) => setTimeout(resolve, 40));
    expect(inputs).toEqual([]);
    expect(view.state).toBe(baseline);
  });

  test.each(["mark", "structure", "foreignParagraph"])(
    "composition refuses a %s mutation atomically",
    (change) => {
      const { boundary, view, inputs, refusals } = createRig(2, 4);
      const baseline = view.state;
      boundary.handleDOMEvents.compositionstart(view);
      const transaction = view.state.tr;
      if (change === "mark")
        transaction.addStoredMark(schema.mark("strong")).insertText("契", 2, 4);
      else if (change === "structure")
        transaction.replaceWith(2, 4, schema.node("paragraph"));
      else
        transaction.insert(
          transaction.doc.content.size,
          schema.node("paragraph", null, schema.text("foreign")),
        );
      view.dispatch(transaction.setMeta("composition", 1));
      expect(view.state).toBe(baseline);
      expect(inputs).toEqual([]);
      expect(refusals).toHaveLength(1);
      expect(boundary.isComposing).toBe(true);
      // A later native flush of the refused gesture must not become a new edit.
      view.dispatch(
        view.state.tr.insertText("late", 2, 4).setMeta("composition", 1),
      );
      expect(view.state).toBe(baseline);
      expect(inputs).toEqual([]);
      expect(refusals).toHaveLength(1);
      boundary.handleKeyDown(
        view,
        new KeyboardEvent("keydown", { key: "Escape" }),
      );
      expect(boundary.isComposing).toBe(false);
    },
  );

  test.each([
    { place: "inside an inline content control", at: 5 },
    { place: "after an inline content control", at: 8 },
  ])("a composition $place commits as one text replacement", async ({ at }) => {
    const { boundary, view, inputs, refusals } = createRig();
    // "AB", a control holding "CD", then "EF": the control's content starts
    // at 4 and its text after it at 7.
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("AB"),
        schema.node("control", null, schema.text("CD")),
        schema.text("EF"),
      ]),
    ]);
    view.updateState(
      EditorState.create({ doc, selection: TextSelection.create(doc, at) }),
    );
    boundary.handleDOMEvents.compositionstart(view);
    view.dispatch(
      view.state.tr.insertText("契", at, at).setMeta("composition", 1),
    );
    boundary.handleDOMEvents.compositionend(view, new Event("compositionend"));
    await new Promise<void>((resolve) => setTimeout(resolve, 40));
    expect(refusals).toEqual([]);
    expect(inputs).toEqual([
      { from: at, to: at, text: "契", semantic: "composition" },
    ]);
  });

  test("generated text compositions preserve adjacent pictures and refuse picture mutations", async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.constantFrom("契", "契約", "😀", "alpha"),
        async (text) => {
          for (const placement of ["before", "middle", "after"] as const) {
            for (const change of ["text", "remove", "rebind"] as const) {
              const { boundary, view, inputs, refusals } = createRig();
              const image = schema.node("image", { rId: "rIdPicture" });
              const content = {
                before: [image, schema.text("ABCDEF")],
                middle: [schema.text("ABC"), image, schema.text("DEF")],
                after: [schema.text("ABCDEF"), image],
              };
              const doc = schema.node(
                "doc",
                null,
                schema.node("paragraph", null, content[placement]),
              );
              const from = placement === "before" ? 2 : 1;
              const to = from + 2;
              const imagePosition = { before: 1, middle: 4, after: 7 }[
                placement
              ];
              view.updateState(
                EditorState.create({
                  doc,
                  selection: TextSelection.create(doc, from, to),
                }),
              );
              const baseline = view.state;
              boundary.handleDOMEvents.compositionstart(view);
              const transaction = view.state.tr;
              if (change === "remove")
                transaction.delete(imagePosition, imagePosition + 1);
              else if (change === "rebind")
                transaction.setNodeMarkup(imagePosition, undefined, {
                  rId: "rIdOtherPicture",
                });
              else transaction.insertText(text, from, to);
              view.dispatch(transaction.setMeta("composition", 1));
              if (change === "text") {
                expect(
                  view.state.doc.eq(baseline.tr.insertText(text, from, to).doc),
                ).toBe(true);
                boundary.handleDOMEvents.compositionend(
                  view,
                  new Event("compositionend"),
                );
                await new Promise<void>((resolve) => setTimeout(resolve, 40));
                expect(inputs).toEqual([
                  { from, to, text, semantic: "composition" },
                ]);
                expect(refusals).toEqual([]);
              } else {
                expect(inputs).toEqual([]);
                expect(refusals).toEqual([
                  "Composition changed unsupported content; the canonical document was restored.",
                ]);
                boundary.handleKeyDown(
                  view,
                  new KeyboardEvent("keydown", { key: "Escape" }),
                );
              }
              expect(view.state).toBe(baseline);
              expect(boundary.isComposing).toBe(false);
              view.destroy();
              views.splice(views.indexOf(view), 1);
              view.dom.parentElement?.remove();
            }
          }
        },
      ),
      {
        seed: 20261020,
        numRuns: 16,
        id: "generated text compositions preserve adjacent pictures and refuse picture mutations",
      },
    );
  });

  test("generated cross-paragraph compositions lower one exact replacement or cancel", async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.integer({ min: 0, max: 4 }),
        fc.integer({ min: 1, max: 4 }),
        fc.array(fc.constantFrom("契", "約", "😀", "alpha"), {
          minLength: 1,
          maxLength: 4,
        }),
        fc.boolean(),
        async (start, end, updates, cancel) => {
          const { boundary, view, inputs, refusals, compositionTransitions } =
            createRig();
          const doc = schema.node("doc", null, [
            schema.node("paragraph", null, schema.text("Alpha")),
            schema.node("paragraph", null, schema.text("Beta")),
          ]);
          const from = 1 + start;
          const to = 8 + end;
          view.updateState(
            EditorState.create({
              doc,
              selection: TextSelection.create(doc, from, to),
            }),
          );
          const baseline = view.state;
          boundary.handleDOMEvents.compositionstart(view);
          let width = to - from;
          for (const text of updates) {
            view.dispatch(
              view.state.tr
                .insertText(text, from, from + width)
                .setMeta("composition", 1),
            );
            width = text.length;
          }
          if (cancel)
            boundary.handleKeyDown(
              view,
              new KeyboardEvent("keydown", { key: "Escape" }),
            );
          else
            boundary.handleDOMEvents.compositionend(
              view,
              new Event("compositionend"),
            );
          await new Promise<void>((resolve) => setTimeout(resolve, 40));
          expect(inputs).toEqual(
            cancel
              ? []
              : [{ from, to, text: updates.at(-1), semantic: "composition" }],
          );
          expect(view.state).toBe(baseline);
          expect(refusals).toEqual([]);
          expect(compositionTransitions).toEqual(["begin", "end"]);
          view.destroy();
          views.splice(views.indexOf(view), 1);
          view.dom.parentElement?.remove();
        },
      ),
      {
        numRuns: 50,
        id: "generated cross-paragraph compositions lower one exact replacement or cancel",
      },
    );
  });

  test("generated composition event traces lower one final replacement or cancel", async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.record({
          replacement: fc.boolean(),
          provisional: fc.array(fc.constantFrom("契", "約", "文", "書", "😀"), {
            minLength: 1,
            maxLength: 5,
          }),
          final: fc.array(fc.constantFrom("契", "約", "文", "書"), {
            minLength: 1,
            maxLength: 5,
          }),
          duplicates: fc.integer({ min: 0, max: 3 }),
          finalOrder: fc.constantFrom("beforeEnd", "microtask", "nextTask"),
          completion: fc.constantFrom("commit", "cancel", "blur", "nextInput"),
        }),
        async ({
          replacement,
          provisional,
          final,
          duplicates,
          finalOrder,
          completion,
        }) => {
          const { boundary, view, inputs, refusals, compositionTransitions } =
            createRig(2, replacement ? 4 : 2);
          const baseline = view.state;
          boundary.handleDOMEvents.compositionstart(view);
          let width = replacement ? 2 : 0;
          for (const text of provisional) {
            view.dispatch(
              view.state.tr
                .insertText(text, 2, 2 + width)
                .setMeta("composition", 1),
            );
            width = text.length;
          }
          const text = final.join("");
          const flushFinal = () => {
            const event = new InputEvent("beforeinput", {
              inputType: "insertFromComposition",
              data: text,
              cancelable: true,
            });
            expect(boundary.handleDOMEvents.beforeinput(view, event)).toBe(
              false,
            );
            expect(event.defaultPrevented).toBe(false);
            view.dispatch(
              view.state.tr
                .insertText(text, 2, 2 + width)
                .setMeta("composition", 1),
            );
            boundary.handleDOMEvents.input(view);
          };
          if (finalOrder === "beforeEnd") flushFinal();
          boundary.handleDOMEvents.compositionend(
            view,
            new Event("compositionend"),
          );
          if (finalOrder === "microtask") {
            await Promise.resolve();
            flushFinal();
          }
          if (finalOrder === "nextTask") {
            await new Promise<void>((resolve) => setTimeout(resolve, 0));
            flushFinal();
          }
          for (let index = 0; index < duplicates; index++) {
            boundary.handleDOMEvents.compositionend(
              view,
              new Event("compositionend"),
            );
            boundary.handleDOMEvents.input(view);
          }
          expect(inputs).toEqual([]);
          if (completion === "cancel") {
            boundary.handleKeyDown(
              view,
              new KeyboardEvent("keydown", { key: "Escape" }),
            );
          } else if (completion === "blur") boundary.handleDOMEvents.blur(view);
          else if (completion === "nextInput")
            boundary.handleDOMEvents.beforeinput(
              view,
              new InputEvent("beforeinput", {
                inputType: "insertText",
                data: "a",
                cancelable: true,
              }),
            );
          await new Promise<void>((resolve) => setTimeout(resolve, 40));
          const expected: CanonicalReplacement[] =
            completion === "cancel"
              ? []
              : [
                  {
                    from: 2,
                    to: replacement ? 4 : 2,
                    text,
                    semantic: "composition",
                  },
                ];
          if (completion === "nextInput")
            expected.push({
              from: 2,
              to: replacement ? 4 : 2,
              text: "a",
              semantic: "typing",
            });
          expect(inputs).toEqual(expected);
          expect(view.state).toBe(baseline);
          expect(boundary.isComposing).toBe(false);
          expect(compositionTransitions).toEqual(["begin", "end"]);
          expect(refusals).toEqual([]);
          view.destroy();
          views.splice(views.indexOf(view), 1);
          view.dom.parentElement?.remove();
        },
      ),
      {
        numRuns: 50,
        id: "generated composition event traces lower one final replacement or cancel",
      },
    );
  });

  test.each(["foreign", "replacement", "composition"])(
    "%s DOM text cannot commit through handleTextInput or a native transaction",
    async (kind) => {
      const { boundary, view, inputs, refusals } = createRig();
      const original = view.state;
      if (kind !== "foreign") {
        const event = new InputEvent("beforeinput", {
          inputType:
            kind === "composition"
              ? "insertFromComposition"
              : "insertReplacementText",
          data: "x",
          cancelable: false,
        });
        expect(boundary.handleDOMEvents.beforeinput(view, event)).toBe(true);
        expect(event.defaultPrevented).toBe(false);
      }
      const textNode = view.dom.querySelector("p")?.firstChild;
      expect(textNode).toBeDefined();
      if (textNode) textNode.textContent = "Ax😀B";
      expect(boundary.handleTextInput(view, 2, 2, "x")).toBe(true);
      expect(
        boundary.commitNativeProposal(view, original.tr.insertText("x", 2)),
      ).toBe(false);
      boundary.handleDOMEvents.input(view);
      await Promise.resolve();
      // The observer can flush again after the input microtask; it still lacks authorization.
      boundary.handleTextInput(view, 2, 2, "x");
      expect(inputs).toEqual([]);
      expect(view.state).toBe(original);
      expect(refusals.length).toBeLessThanOrEqual(2);
    },
  );

  test.each(["state", "from", "to", "text", "match"])(
    "native handleTextInput requires an exact originating %s proposal",
    (change) => {
      const { boundary, view, inputs } = createRig(2, 4);
      boundary.handleDOMEvents.beforeinput(
        view,
        new InputEvent("beforeinput", { inputType: "insertText", data: "x" }),
      );
      if (change === "state") {
        view.updateState(
          view.state.apply(
            view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)),
          ),
        );
      }
      boundary.handleTextInput(
        view,
        change === "from" ? 1 : 2,
        change === "to" ? 2 : 4,
        change === "text" ? "y" : "x",
      );
      expect(inputs).toEqual(
        change === "match"
          ? [{ from: 2, to: 4, text: "x", semantic: "typing" }]
          : [],
      );
      boundary.handleTextInput(view, 2, 4, "x");
      expect(inputs).toHaveLength(change === "match" ? 1 : 0);
    },
  );

  test("native transaction commits a classified proposal once", () => {
    const { boundary, view, inputs } = createRig(2, 4);
    boundary.handleDOMEvents.beforeinput(
      view,
      new InputEvent("beforeinput", { inputType: "insertText", data: "x" }),
    );
    const transaction = view.state.tr.insertText("x", 2, 4);
    expect(boundary.commitNativeProposal(view, transaction)).toBe(true);
    expect(boundary.commitNativeProposal(view, transaction)).toBe(false);
    expect(inputs).toEqual([{ from: 2, to: 4, text: "x", semantic: "typing" }]);
  });

  test.each(["blur", "beforeinput"])(
    "a missing compositionend commits its net replacement on %s",
    (recovery) => {
      const { boundary, view, inputs, refusals, compositionTransitions } =
        createRig(2, 4);
      const baseline = view.state;
      view.dom.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      expect(view.composing).toBe(true);
      view.dispatch(
        view.state.tr.insertText("契", 2, 4).setMeta("composition", 1),
      );
      view.dispatch(
        view.state.tr.insertText("契約", 2, 3).setMeta("composition", 1),
      );
      expect(inputs).toEqual([]);
      if (recovery === "blur") boundary.handleDOMEvents.blur(view);
      else
        boundary.handleDOMEvents.beforeinput(
          view,
          new InputEvent("beforeinput", {
            inputType: "insertText",
            data: "a",
            cancelable: true,
          }),
        );
      expect(inputs).toEqual([
        { from: 2, to: 4, text: "契約", semantic: "composition" },
        ...(recovery === "beforeinput"
          ? [{ from: 2, to: 4, text: "a", semantic: "typing" }]
          : []),
      ]);
      expect(view.state).toBe(baseline);
      expect(boundary.isComposing).toBe(false);
      expect(compositionTransitions).toEqual(["begin", "end"]);
      expect(refusals).toEqual([]);
    },
  );

  test.each([
    "insertParagraph",
    "insertFromPaste",
    "deleteByCut",
    "insertFromDrop",
  ])("%s is refused without an intent", (inputType) => {
    const { boundary, view, inputs, refusals } = createRig();
    const event = new InputEvent("beforeinput", {
      inputType,
      cancelable: true,
    });
    expect(boundary.handleDOMEvents.beforeinput(view, event)).toBe(true);
    expect(event.defaultPrevented).toBe(true);
    expect(inputs).toEqual([]);
    expect(refusals).toHaveLength(1);
  });

  test.each(["paste", "drop"] as const)(
    "%s DOM gestures delegate without changing authority",
    (kind) => {
      const { boundary, view, inputs, refusals } = createRig();
      const before = view.state;
      const event = new Event(kind, { cancelable: true });
      expect(boundary.handleDOMEvents[kind](view, event)).toBe(false);
      expect(event.defaultPrevented).toBe(false);
      expect(inputs).toEqual([]);
      expect(refusals).toEqual([]);
      expect(view.state).toBe(before);
    },
  );

  test("cut without its clipboard owner is refused atomically", () => {
    const { boundary, view, inputs, refusals } = createRig();
    const before = view.state;
    const event = new ClipboardEvent("cut", { cancelable: true });
    expect(boundary.handleDOMEvents.cut(view, event)).toBe(true);
    expect(event.defaultPrevented).toBe(true);
    expect(inputs).toEqual([]);
    expect(refusals).toHaveLength(1);
    expect(view.state).toBe(before);
  });

  test.each(["paste", "cut", "drop"] as const)(
    "composition blocks the %s DOM gesture atomically",
    (kind) => {
      const { boundary, view, inputs, refusals } = createRig();
      boundary.handleDOMEvents.compositionstart(
        view,
        new CompositionEvent("compositionstart"),
      );
      const before = view.state;
      const event = new ClipboardEvent(kind, { cancelable: true });
      expect(boundary.handleDOMEvents[kind](view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
      expect(inputs).toEqual([]);
      expect(refusals).toHaveLength(1);
      expect(boundary.isComposing).toBe(true);
      expect(view.state).toBe(before);
    },
  );

  test("generated clipboard gesture sequences report refusals without ending composition", async () => {
    await assertProperty(
      fc.property(
        fc.array(fc.constantFrom("paste", "cut", "drop"), {
          minLength: 8,
          maxLength: 16,
        }),
        (gestures) => {
          const { boundary, view, inputs, refusals, compositionTransitions } =
            createRig();
          boundary.handleDOMEvents.compositionstart(
            view,
            new CompositionEvent("compositionstart"),
          );
          const before = view.state;
          const expectedReasons = {
            paste: "Composition must finish before pasting.",
            cut: "Composition must finish before cutting.",
            drop: "Composition must finish before dropping.",
          } as const satisfies Record<(typeof gestures)[number], string>;
          const expectedCounts = new Map<string, number>();
          for (const kind of gestures) {
            const event = new ClipboardEvent(kind, { cancelable: true });
            expect(boundary.handleDOMEvents[kind](view, event)).toBe(true);
            expect(event.defaultPrevented).toBe(true);
            const reason = expectedReasons[kind];
            expectedCounts.set(reason, (expectedCounts.get(reason) ?? 0) + 1);
            expect(refusals.at(-1)).toBe(reason);
            // Native IME mutation notifications remain suppressed in the same gesture.
            const reported = refusals.length;
            boundary.refuseNativeMutation(view);
            expect(refusals).toHaveLength(reported);
            expect(boundary.isComposing).toBe(true);
            expect(view.state).toBe(before);
            expect(inputs).toEqual([]);
            expect(compositionTransitions).toEqual(["begin"]);
          }
          const actualCounts = new Map<string, number>();
          for (const reason of refusals)
            actualCounts.set(reason, (actualCounts.get(reason) ?? 0) + 1);
          expect(actualCounts).toEqual(expectedCounts);
          expect(refusals).toHaveLength(gestures.length);
        },
      ),
      {
        numRuns: 30,
        id: "generated clipboard gesture sequences report refusals without ending composition",
      },
    );
  });

  test.each([
    { key: "Backspace", from: 1, ctrlKey: false },
    { key: "Delete", from: 5, ctrlKey: false },
    { key: "Backspace", from: 3, ctrlKey: false },
  ])(
    "unsafe deletion at $from is refused without an intent",
    ({ key, from, ctrlKey }) => {
      const { boundary, view, inputs, refusals } = createRig(from);
      const event = new KeyboardEvent("keydown", {
        key,
        ctrlKey,
        cancelable: true,
      });
      expect(boundary.handleKeyDown(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
      expect(inputs).toEqual([]);
      expect(refusals).toHaveLength(1);
      expect(view.state.doc.textContent).toBe("A😀B");
    },
  );

  test("keyboard and beforeinput history routes share the semantic journal", () => {
    const { boundary, view, history, inputs } = createRig();
    for (const options of [
      { key: "z", ctrlKey: true },
      { key: "z", metaKey: true, shiftKey: true },
      { key: "y", ctrlKey: true },
    ]) {
      const event = new KeyboardEvent("keydown", {
        ...options,
        cancelable: true,
      });
      expect(boundary.handleKeyDown(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
    }
    for (const inputType of ["historyUndo", "historyRedo"]) {
      const event = new InputEvent("beforeinput", {
        inputType,
        cancelable: true,
      });
      expect(boundary.handleDOMEvents.beforeinput(view, event)).toBe(true);
      expect(event.defaultPrevented).toBe(true);
    }
    expect(history).toEqual(["undo", "redo", "redo", "undo", "redo"]);
    expect(inputs).toEqual([]);
  });
});

describe("typing ProseMirror takes from keypress", () => {
  const twoParagraphs = (anchor: number, head: number) => {
    const inputs: CanonicalReplacement[] = [];
    const refusals: string[] = [];
    const boundary = createCanonicalInputBoundary({
      replace: (input) => inputs.push(input),
      refuse: (reason) => refusals.push(reason),
      undo: () => true,
      redo: () => true,
    });
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, schema.text("alpha")),
      schema.node("paragraph", null, schema.text("beta")),
    ]);
    const mount = document.createElement("div");
    document.body.append(mount);
    const view = new EditorView(mount, {
      state: EditorState.create({
        doc,
        selection: TextSelection.create(doc, anchor, head),
      }),
      handleTextInput: boundary.handleTextInput,
      handleKeyDown: boundary.handleKeyDown,
      handleKeyPress: boundary.handleKeyPress,
      handleDOMEvents: boundary.handleDOMEvents,
      dispatchTransaction(transaction) {
        if (transaction.docChanged) {
          if (!boundary.commitNativeProposal(view, transaction))
            boundary.refuseNativeMutation(view);
          view.updateState(view.state);
          return;
        }
        view.updateState(view.state.apply(transaction));
      },
    });
    views.push(view);
    const press = (key: string) => {
      const event = new KeyboardEvent("keypress", {
        key,
        bubbles: true,
        cancelable: true,
      });
      // The test DOM leaves charCode at 0, which ProseMirror reads as no character.
      Object.defineProperty(event, "charCode", { value: key.charCodeAt(0) });
      view.dom.dispatchEvent(event);
      return event;
    };
    return { view, inputs, refusals, press, doc };
  };

  test("a key over a selection across paragraphs replaces it as typing", () => {
    // From after "a" in the first paragraph to after "be" in the second.
    const { view, inputs, refusals, press, doc } = twoParagraphs(2, 10);
    expect(
      view.state.selection.$from.sameParent(view.state.selection.$to),
    ).toBe(false);
    const event = press("x");
    expect(inputs).toEqual([
      { from: 2, to: 10, text: "x", semantic: "typing" },
    ]);
    expect(refusals).toEqual([]);
    expect(event.defaultPrevented).toBe(true);
    // The boundary classifies; only the session changes the document.
    expect(view.state.doc.eq(doc)).toBe(true);
  });

  test("a key inside one paragraph is left to beforeinput", () => {
    const { inputs, refusals, press } = twoParagraphs(2, 4);
    const event = press("x");
    expect(inputs).toEqual([]);
    expect(refusals).toEqual([]);
    expect(event.defaultPrevented).toBe(false);
  });

  test("Enter over a selection across paragraphs is not typing", () => {
    const { inputs, press } = twoParagraphs(2, 10);
    press("\r");
    expect(inputs).toEqual([]);
  });
});
