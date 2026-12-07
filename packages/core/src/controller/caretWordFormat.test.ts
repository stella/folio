import { describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { caretWordAt } from "../prosemirror/caretWord";
import { schema, singletonManager } from "../prosemirror/schema";
import type { Document } from "../types/document";
import {
  createHiddenEditorManager,
  type HiddenEditorManagerDeps,
} from "./hiddenEditorManager";

const source = (text: string): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "12345678",
          content: [{ type: "run", content: [{ type: "text", text }] }],
        },
      ],
    },
  },
});

const deps = (host: HTMLElement, document: Document) =>
  ({
    getHost: () => host,
    getDocument: () => document,
    getStyles: () => null,
    getEmbeddedFontFamilyMap: () => undefined,
    getExtensionManager: () => singletonManager,
    getExternalPlugins: () => [],
    getReadOnly: () => false,
    getDocumentIdentity: () => "caret-word-fixture",
    getDocumentContext: () => document,
    onTransaction: () => undefined,
    onCanonicalCompositionLayout: () => undefined,
    onSelectionChange: () => undefined,
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => undefined,
    onEditorViewReady: () => undefined,
    onEditorViewDestroy: () => undefined,
    onRemoteSelectionsChange: () => undefined,
  }) satisfies HiddenEditorManagerDeps;

type Pressed = {
  /** Each run's text, with `*` around the bold ones. */
  runs: string[];
  /** Authors of the run property changes recorded on the runs. */
  formatAuthors: string[];
  caret: { from: number; to: number };
  storedMarks: string[] | null;
  undone: boolean;
  restored: boolean;
};

/**
 * Mount a canonical editor on one paragraph, put the caret `offset`
 * characters into it, run `command` and read the paragraph back.
 */
const press = (
  text: string,
  offset: number,
  command: string,
  ...args: unknown[]
): Pressed => pressIn("editing", text, offset, command, ...args);

const pressIn = (
  mode: "editing" | "suggesting",
  text: string,
  offset: number,
  command: string,
  ...args: unknown[]
): Pressed => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const manager = createHiddenEditorManager(deps(host, source(text)));
  try {
    manager.ensureView();
    const view = manager.getView();
    if (!view) throw new Error("The canonical view did not mount.");
    if (mode === "suggesting")
      expect(
        manager.api.setCanonicalMode({
          type: "suggesting",
          author: "Reviewer",
        }),
      ).toBe(true);
    const before = manager.api.getCanonicalDocument();
    view.dispatch(
      view.state.tr.setSelection(
        TextSelection.create(view.state.doc, 1 + offset),
      ),
    );
    const factory = singletonManager.getCommand(command);
    if (!factory) throw new Error(`Missing command ${command}`);
    manager.api.executeCommand(factory(...args));
    const [paragraph] =
      manager.api.getCanonicalDocument()?.package.document.content ?? [];
    const runs =
      paragraph?.type === "paragraph"
        ? paragraph.content.flatMap((child) => {
            if (child.type !== "run") return [];
            const runText = child.content
              .map((part) => (part.type === "text" ? part.text : ""))
              .join("");
            return [child.formatting?.bold === true ? `*${runText}*` : runText];
          })
        : [];
    const formatAuthors =
      paragraph?.type === "paragraph"
        ? paragraph.content.flatMap((child) =>
            child.type === "run" && child.propertyChanges !== undefined
              ? child.propertyChanges.map((change) => change.info.author)
              : [],
          )
        : [];
    const { selection, storedMarks } = view.state;
    const result = {
      runs,
      formatAuthors,
      caret: { from: selection.from - 1, to: selection.to - 1 },
      storedMarks: storedMarks?.map((mark) => mark.type.name) ?? null,
    };
    const undone = manager.api.undo();
    return {
      ...result,
      undone,
      restored:
        JSON.stringify(manager.api.getCanonicalDocument()) ===
        JSON.stringify(before),
    };
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
};

describe("a run format at a caret inside a word", () => {
  test("formats the whole word as one change and keeps the caret", () => {
    const pressed = press("The contract ends.", 8, "toggleBold");

    expect(pressed.runs).toEqual(["The ", "*contract*", " ends."]);
    expect(pressed.caret).toEqual({ from: 8, to: 8 });
    expect(pressed.undone).toBe(true);
    expect(pressed.restored).toBe(true);
  });

  test("records the word's format change when suggesting", () => {
    const pressed = pressIn(
      "suggesting",
      "The contract ends.",
      8,
      "toggleBold",
    );

    expect(pressed.runs).toEqual(["The ", "*contract*", " ends."]);
    expect(pressed.formatAuthors).toEqual(["Reviewer"]);
    expect(pressed.restored).toBe(true);
  });

  test("arms the next typed text at a word edge", () => {
    for (const offset of [4, 12]) {
      const pressed = press("The contract ends.", offset, "toggleBold");

      expect(pressed.runs).toEqual(["The contract ends."]);
      expect(pressed.storedMarks).toContain("bold");
      expect(pressed.undone).toBe(false);
    }
  });

  test("stops the word at a hyphen", () => {
    const pressed = press("a well-known term", 10, "toggleBold");

    expect(pressed.runs).toEqual(["a well-", "*known*", " term"]);
  });

  test("leaves the word alone for a highlight", () => {
    const pressed = press("The contract ends.", 8, "setHighlight", "yellow");

    expect(pressed.runs).toEqual(["The contract ends."]);
    expect(pressed.undone).toBe(false);
  });
});

describe("caretWordAt", () => {
  const at = (text: string, offset: number) => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text(text)]),
    ]);
    const word = caretWordAt(
      EditorState.create({
        doc,
        selection: TextSelection.create(doc, 1 + offset),
      }),
    );
    return word === null ? null : text.slice(word.from - 1, word.to - 1);
  };

  test("joins letters, digits and apostrophes", () => {
    expect(at("the party’s 2nd term", 7)).toBe("party’s");
    expect(at("the party’s 2nd term", 13)).toBe("2nd");
    expect(at("naïve", 2)).toBe("naïve");
  });

  test("ends a word at spaces and punctuation", () => {
    expect(at("one, two", 1)).toBe("one");
    expect(at("one, two", 3)).toBeNull();
    expect(at("snake_case", 2)).toBe("snake");
  });
});
