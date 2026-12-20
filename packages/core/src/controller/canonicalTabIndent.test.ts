import { panic } from "better-result";
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { paragraphNumberingReference } from "@stll/docx-core/model";
import { OP_STORIES } from "@stll/docx-core/ops";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { documentShape } from "../__tests__/documentShapes";
import {
  createHarnessState,
  type EditorMode,
  HeadlessEditorView,
  parseShapeDocument,
  resolveAllChanges,
  summarizeState,
} from "../__tests__/editorHarness";
import {
  type CanonicalSession,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { BaseKeymapExtension } from "../prosemirror/extensions/features/BaseKeymapExtension";
import { ListExtension } from "../prosemirror/extensions/features/ListExtension";
import { tabKeyAction } from "../prosemirror/paragraphIndentStep";
import { schema } from "../prosemirror/schema";
import type { Document, Paragraph } from "../types/document";
import {
  type CanonicalStructureInput,
  createCanonicalInputBoundary,
} from "./canonicalInput";
import { prepareCanonicalStructure } from "./canonicalStructure";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

const TEXTS = ["Alpha", "Beta", "Gamma"] as const;

const paragraphBlock = (index: number, text: string): Paragraph => ({
  type: "paragraph",
  paraId: `4${index}000000`,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const threeParagraphs = (): Document => ({
  package: {
    document: {
      content: TEXTS.map((text, index) => paragraphBlock(index, text)),
    },
  },
});

type Point = { paragraph: number; offset: number };

/** The document position `offset` characters into paragraph `paragraph`. */
const positionOf = (state: EditorState, { paragraph, offset }: Point) => {
  let found: number | undefined;
  let index = 0;
  state.doc.descendants((node, position) => {
    if (node.type.name !== "paragraph") return true;
    if (index++ === paragraph) found = position + 1 + offset;
    return false;
  });
  return found ?? panic(`No paragraph ${paragraph}.`);
};

const select = (state: EditorState, from: Point, to: Point) =>
  state.apply(
    state.tr.setSelection(
      TextSelection.create(
        state.doc,
        positionOf(state, from),
        positionOf(state, to),
      ),
    ),
  );

/** Each paragraph's text (a tab as `\t`) and stated left indent. */
const paragraphs = (state: EditorState) => {
  const read: { text: string; indentLeft: unknown }[] = [];
  state.doc.descendants((node) => {
    if (node.type.name !== "paragraph") return true;
    let text = "";
    node.descendants((child) => {
      if (child.isText) text += child.text ?? "";
      else if (child.type.name === "tab") text += "\t";
      return true;
    });
    read.push({ text, indentLeft: node.attrs["indentLeft"] ?? null });
    return false;
  });
  return read;
};

type Key = "Tab" | "Shift-Tab";

/** The key through the editor keymap. */
const pressInKeymap = (state: EditorState, key: Key): EditorState => {
  const command =
    ListExtension().onSchemaReady({ schema }).keyboardShortcuts?.[key] ??
    panic(`No ${key} binding.`);
  let next = state;
  command(state, (transaction) => {
    next = state.apply(transaction);
  });
  return next;
};

/** What the canonical input boundary asks for when the key goes down. */
const structureFor = (state: EditorState, key: Key) => {
  const asked: CanonicalStructureInput[] = [];
  const boundary = createCanonicalInputBoundary({
    structure: (type) => asked.push(type),
    replace: () => panic("Tab is not a text replacement."),
    refuse: (reason) => panic(reason),
    undo: () => false,
    redo: () => false,
  });
  const mount = document.createElement("div");
  document.body.append(mount);
  const view = new EditorView(mount, { state });
  const event = new KeyboardEvent("keydown", {
    key: "Tab",
    shiftKey: key === "Shift-Tab",
    cancelable: true,
  });
  expect(boundary.handleKeyDown(view, event)).toBe(true);
  view.destroy();
  mount.remove();
  return asked;
};

/** The key through a canonical session, and the document it commits. */
const pressInSession = (
  session: CanonicalSession,
  state: EditorState,
  key: Key,
) => {
  const [type, ...rest] = structureFor(state, key);
  expect(rest).toEqual([]);
  if (type === undefined) return { state, document: undefined, type };
  if (type === "deleteTable" || type === "addRowBelow")
    return panic("No table in the Tab fixture.");
  const commit = prepareCanonicalStructure(
    session,
    state,
    OP_STORIES.MAIN,
    type,
  ).unwrap();
  const published = publishCanonicalProjection({
    session,
    state,
    commit,
  }).unwrap();
  return { state: published.state, document: commit.document, type };
};

const start = () => {
  const session = createCanonicalSession(threeParagraphs()).unwrap();
  const state = EditorState.create({ schema, doc: session.projection.doc });
  return { session, state };
};

const indentsInDocument = (document: Document | undefined) =>
  (document?.package.document.content ?? []).map((block) =>
    block.type === "paragraph" ? (block.formatting?.indentLeft ?? null) : null,
  );

describe("Tab over a selection outside a list", () => {
  test("over two paragraphs, Tab indents both and keeps their text; Shift+Tab reverses it", () => {
    const { session, state } = start();
    const selected = select(
      state,
      { paragraph: 0, offset: 2 },
      { paragraph: 1, offset: 2 },
    );

    const keymap = pressInKeymap(selected, "Tab");
    const canonical = pressInSession(session, selected, "Tab");
    const indented = [
      { text: "Alpha", indentLeft: 720 },
      { text: "Beta", indentLeft: 720 },
      { text: "Gamma", indentLeft: null },
    ];
    expect(canonical.type).toBe("indentParagraphs");
    expect(paragraphs(keymap)).toEqual(indented);
    expect(paragraphs(canonical.state)).toEqual(indented);
    expect(indentsInDocument(canonical.document)).toEqual([720, 720, null]);

    const back = select(
      canonical.state,
      { paragraph: 0, offset: 2 },
      { paragraph: 1, offset: 2 },
    );
    const keymapBack = pressInKeymap(keymap, "Shift-Tab");
    const canonicalBack = pressInSession(session, back, "Shift-Tab");
    const plain = TEXTS.map((text) => ({ text, indentLeft: null }));
    expect(canonicalBack.type).toBe("outdentParagraphs");
    expect(paragraphs(keymapBack)).toEqual(plain);
    expect(paragraphs(canonicalBack.state)).toEqual(plain);
    expect(indentsInDocument(canonicalBack.document)).toEqual([
      null,
      null,
      null,
    ]);
  });

  test("a selection ending at a paragraph's start leaves that paragraph alone", () => {
    const { session, state } = start();
    const selected = select(
      state,
      { paragraph: 0, offset: 0 },
      { paragraph: 2, offset: 0 },
    );
    const expected = [
      { text: "Alpha", indentLeft: 720 },
      { text: "Beta", indentLeft: 720 },
      { text: "Gamma", indentLeft: null },
    ];
    expect(paragraphs(pressInKeymap(selected, "Tab"))).toEqual(expected);
    expect(paragraphs(pressInSession(session, selected, "Tab").state)).toEqual(
      expected,
    );
  });

  test("a selection to the empty last paragraph, as select all makes, holds that paragraph too", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Alpha")]),
      schema.node("paragraph", null, [schema.text("Beta")]),
      schema.node("paragraph"),
    ]);
    const indented = (to: number) => {
      const action = tabKeyAction(
        EditorState.create({
          schema,
          doc,
          selection: TextSelection.create(doc, 1, to),
        }),
        "increase",
      );
      return action.kind === "indent"
        ? action.edits.map(({ position }) => position)
        : action.kind;
    };
    expect(indented(doc.content.size - 1)).toEqual([0, 7, 13]);
    // Ending at the start of a paragraph with text holds only the one before.
    expect(indented(8)).toEqual([0]);
  });

  test("inside one paragraph, Tab still types a tab over the selection", () => {
    const { session, state } = start();
    const selected = select(
      state,
      { paragraph: 0, offset: 1 },
      { paragraph: 0, offset: 3 },
    );
    const typed = [
      { text: "A\tha", indentLeft: null },
      { text: "Beta", indentLeft: null },
      { text: "Gamma", indentLeft: null },
    ];
    const canonical = pressInSession(session, selected, "Tab");
    expect(canonical.type).toBe("tab");
    expect(paragraphs(pressInKeymap(selected, "Tab"))).toEqual(typed);
    expect(paragraphs(canonical.state)).toEqual(typed);
  });

  test("inside one paragraph, Shift+Tab changes nothing", () => {
    const { session, state } = start();
    const selected = select(
      state,
      { paragraph: 0, offset: 1 },
      { paragraph: 0, offset: 3 },
    );
    expect(pressInSession(session, selected, "Shift-Tab").type).toBeUndefined();
    expect(paragraphs(pressInKeymap(selected, "Shift-Tab"))).toEqual(
      paragraphs(selected),
    );
  });

  test("Shift+Tab to the margin states zero over a style's indent", () => {
    const styled = (index: number, text: string): Paragraph => ({
      ...paragraphBlock(index, text),
      formatting: { styleId: "Indented", indentLeft: 720 },
    });
    const session = createCanonicalSession({
      package: {
        document: { content: [styled(0, "Alpha"), styled(1, "Beta")] },
        styles: {
          styles: [
            {
              styleId: "Indented",
              type: "paragraph",
              name: "Indented",
              pPr: { indentLeft: 1440 },
            },
          ],
        },
      },
    }).unwrap();
    const state = EditorState.create({ schema, doc: session.projection.doc });
    const selected = select(
      state,
      { paragraph: 0, offset: 2 },
      { paragraph: 1, offset: 2 },
    );
    const atMargin = [
      { text: "Alpha", indentLeft: 0 },
      { text: "Beta", indentLeft: 0 },
    ];
    const canonical = pressInSession(session, selected, "Shift-Tab");
    expect(paragraphs(pressInKeymap(selected, "Shift-Tab"))).toEqual(atMargin);
    expect(paragraphs(canonical.state)).toEqual(atMargin);
    expect(indentsInDocument(canonical.document)).toEqual([0, 0]);
  });

  test("a selection holding a list paragraph is left to the list", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Plain")]),
      schema.node(
        "paragraph",
        { numPr: { kind: "reference", numId: 1, ilvl: 0 } },
        [schema.text("Listed")],
      ),
    ]);
    const state = EditorState.create({
      schema,
      doc,
      selection: TextSelection.create(doc, 2, 10),
    });
    expect(tabKeyAction(state, "increase").kind).toBe("list");
    const plain = EditorState.create({
      schema,
      doc: schema.node("doc", null, [
        schema.node("paragraph", null, [schema.text("Plain")]),
        schema.node("paragraph", null, [schema.text("Other")]),
      ]),
    });
    expect(
      tabKeyAction(
        plain.apply(
          plain.tr.setSelection(TextSelection.create(plain.doc, 2, 10)),
        ),
        "increase",
      ),
    ).toEqual({
      kind: "indent",
      edits: [
        { position: 0, patch: { indentLeft: 720 } },
        { position: 7, patch: { indentLeft: 720 } },
      ],
    });
  });

  test("a caret in a paragraph its style numbers is the list's", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { numPrFromStyle: { kind: "reference", numId: 1, ilvl: 0 } },
        [schema.text("Styled")],
      ),
    ]);
    const state = EditorState.create({
      schema,
      doc,
      selection: TextSelection.create(doc, 1),
    });
    expect(tabKeyAction(state, "increase").kind).toBe("list");
    expect(tabKeyAction(state, "decrease").kind).toBe("list");
  });
});

const LEVELS = Array.from({ length: 9 }, (_, ilvl) => ({
  ilvl,
  start: 1,
  numFmt: "decimal" as const,
  lvlText: `%${ilvl + 1}.`,
}));

/** Plain, a list paragraph at level 0, plain. */
const plainListPlain = (): Document => ({
  package: {
    numbering: {
      abstractNums: [
        {
          abstractNumId: 1,
          multiLevelType: "hybridMultilevel",
          levels: LEVELS,
        },
      ],
      nums: [{ numId: 1, abstractNumId: 1 }],
    },
    document: {
      content: [
        paragraphBlock(0, "Plain"),
        {
          ...paragraphBlock(1, "Listed"),
          formatting: {
            numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
          },
        },
        paragraphBlock(2, "Tail"),
      ],
    },
  },
});

/**
 * Each paragraph's text (a tab as `\t`) and list level, and the stated left
 * indent of a paragraph outside the list (a list paragraph's follows its
 * level).
 */
const listParagraphs = (state: EditorState) => {
  const levels: unknown[] = [];
  state.doc.descendants((node) => {
    if (node.type.name !== "paragraph") return true;
    const numPr = node.attrs["numPr"];
    levels.push(numPr?.kind === "reference" ? numPr.ilvl : null);
    return false;
  });
  return paragraphs(state).map(({ text, indentLeft }, index) => {
    const level = levels[index];
    return level === null ? { text, indentLeft, level } : { text, level };
  });
};

const levelsInDocument = (document: Document | undefined) =>
  (document?.package.document.content ?? []).map((block) =>
    block.type === "paragraph" && block.formatting?.numPr?.kind === "reference"
      ? block.formatting.numPr.ilvl
      : null,
  );

describe("Tab over a selection that meets a list", () => {
  test.each([
    [
      "starts in a plain paragraph",
      { paragraph: 0, offset: 2 },
      { paragraph: 1, offset: 3 },
    ],
    [
      "starts in the list paragraph",
      { paragraph: 1, offset: 2 },
      { paragraph: 2, offset: 2 },
    ],
  ] as const)(
    "a selection that %s changes the list level on both paths and keeps plain paragraphs as they are",
    (_name, from, to) => {
      const session = createCanonicalSession(plainListPlain()).unwrap();
      const state = EditorState.create({ schema, doc: session.projection.doc });
      const selected = select(state, from, to);

      const keymap = pressInKeymap(selected, "Tab");
      const canonical = pressInSession(session, selected, "Tab");
      const demoted = [
        { text: "Plain", indentLeft: null, level: null },
        { text: "Listed", level: 1 },
        { text: "Tail", indentLeft: null, level: null },
      ];
      expect(canonical.type).toBe("indent");
      expect(listParagraphs(keymap)).toEqual(demoted);
      expect(listParagraphs(canonical.state)).toEqual(demoted);
      expect(levelsInDocument(canonical.document)).toEqual([null, 1, null]);
      expect(indentsInDocument(canonical.document)).toEqual([null, null, null]);

      const keymapBack = pressInKeymap(keymap, "Shift-Tab");
      const canonicalBack = pressInSession(
        session,
        select(canonical.state, from, to),
        "Shift-Tab",
      );
      const promoted = [
        { text: "Plain", indentLeft: null, level: null },
        { text: "Listed", level: 0 },
        { text: "Tail", indentLeft: null, level: null },
      ];
      expect(canonicalBack.type).toBe("outdent");
      expect(listParagraphs(keymapBack)).toEqual(promoted);
      expect(listParagraphs(canonicalBack.state)).toEqual(promoted);
    },
  );

  test("a list paragraph at the deepest level stays while the others move, on both paths", () => {
    const base = plainListPlain();
    const listed = (index: number, text: string, ilvl: number): Paragraph => ({
      ...paragraphBlock(index, text),
      formatting: { numPr: paragraphNumberingReference({ numId: 1, ilvl }) },
    });
    const session = createCanonicalSession({
      package: {
        ...base.package,
        document: {
          content: [
            paragraphBlock(0, "Plain"),
            listed(1, "Top", 0),
            listed(2, "Deepest", 8),
          ],
        },
      },
    }).unwrap();
    const state = EditorState.create({ schema, doc: session.projection.doc });
    const selected = select(
      state,
      { paragraph: 0, offset: 2 },
      { paragraph: 2, offset: 2 },
    );
    const moved = [
      { text: "Plain", indentLeft: null, level: null },
      { text: "Top", level: 1 },
      { text: "Deepest", level: 8 },
    ];
    const canonical = pressInSession(session, selected, "Tab");
    expect(listParagraphs(pressInKeymap(selected, "Tab"))).toEqual(moved);
    expect(listParagraphs(canonical.state)).toEqual(moved);
    expect(levelsInDocument(canonical.document)).toEqual([null, 1, 8]);
  });

  test("past a list paragraph, a list paragraph the selection reaches only at its start keeps its level", () => {
    const base = plainListPlain();
    const listed = (index: number, text: string): Paragraph => ({
      ...paragraphBlock(index, text),
      formatting: { numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }) },
    });
    const session = createCanonicalSession({
      package: {
        ...base.package,
        document: {
          content: [
            paragraphBlock(0, "Plain"),
            listed(1, "First"),
            listed(2, "Second"),
          ],
        },
      },
    }).unwrap();
    const state = EditorState.create({ schema, doc: session.projection.doc });
    const selected = select(
      state,
      { paragraph: 0, offset: 2 },
      { paragraph: 2, offset: 0 },
    );
    const moved = [
      { text: "Plain", indentLeft: null, level: null },
      { text: "First", level: 1 },
      { text: "Second", level: 0 },
    ];
    const canonical = pressInSession(session, selected, "Tab");
    expect(listParagraphs(pressInKeymap(selected, "Tab"))).toEqual(moved);
    expect(listParagraphs(canonical.state)).toEqual(moved);
    expect(levelsInDocument(canonical.document)).toEqual([null, 1, 0]);
  });

  test("a list paragraph the selection reaches only at its start is not the selection's", () => {
    const session = createCanonicalSession(plainListPlain()).unwrap();
    const state = EditorState.create({ schema, doc: session.projection.doc });
    const selected = select(
      state,
      { paragraph: 0, offset: 0 },
      { paragraph: 1, offset: 0 },
    );
    // The whole plain paragraph, from its start: Tab indents its first line.
    const keymap = pressInKeymap(selected, "Tab");
    const canonical = pressInSession(session, selected, "Tab");
    expect(canonical.type).toBe("indentParagraphs");
    for (const next of [keymap, canonical.state])
      expect(listParagraphs(next)).toEqual([
        { text: "Plain", indentLeft: null, level: null },
        { text: "Listed", level: 0 },
        { text: "Tail", indentLeft: null, level: null },
      ]);
    expect(firstLinesInDocument(canonical.document)).toEqual([720, null, null]);
  });
});

/** Each paragraph's text (a tab as `\t`) and stated first-line and left indents. */
const indents = (state: EditorState) => {
  const firstLines: unknown[] = [];
  state.doc.descendants((node) => {
    if (node.type.name !== "paragraph") return true;
    firstLines.push(node.attrs["indentFirstLine"] ?? null);
    return false;
  });
  return paragraphs(state).map(({ text, indentLeft }, index) => ({
    text,
    indentFirstLine: firstLines[index],
    indentLeft,
  }));
};

function firstLinesInDocument(document: Document | undefined) {
  return (document?.package.document.content ?? []).map((block) =>
    block.type === "paragraph"
      ? (block.formatting?.indentFirstLine ?? null)
      : null,
  );
}

/** Backspace through the editor keymap. */
const backspaceInKeymap = (state: EditorState): EditorState => {
  const command =
    BaseKeymapExtension().onSchemaReady({ schema }).keyboardShortcuts?.[
      "Backspace"
    ] ?? panic("No Backspace binding.");
  let next = state;
  command(state, (transaction) => {
    next = state.apply(transaction);
  });
  return next;
};

/** Backspace at a paragraph start through a canonical session. */
const backspaceInSession = (session: CanonicalSession, state: EditorState) => {
  const commit = prepareCanonicalStructure(
    session,
    state,
    OP_STORIES.MAIN,
    "joinBackward",
  ).unwrap();
  const published = publishCanonicalProjection({
    session,
    state,
    commit,
  }).unwrap();
  return { state: published.state, document: commit.document };
};

const BETA_START = { paragraph: 1, offset: 0 } as const;

describe("Tab at the very start of one paragraph", () => {
  test.each([
    ["a caret", BETA_START],
    ["a selection", { paragraph: 1, offset: 2 }],
  ] as const)(
    "with %s there, Tab indents the first line and keeps the text; Shift+Tab takes it back",
    (_name, to) => {
      const { session, state } = start();
      const selected = select(state, BETA_START, to);

      const keymap = pressInKeymap(selected, "Tab");
      const canonical = pressInSession(session, selected, "Tab");
      const indented = [
        { text: "Alpha", indentFirstLine: null, indentLeft: null },
        { text: "Beta", indentFirstLine: 720, indentLeft: null },
        { text: "Gamma", indentFirstLine: null, indentLeft: null },
      ];
      expect(canonical.type).toBe("indentParagraphs");
      expect(indents(keymap)).toEqual(indented);
      expect(indents(canonical.state)).toEqual(indented);
      expect(firstLinesInDocument(canonical.document)).toEqual([
        null,
        720,
        null,
      ]);

      const keymapBack = pressInKeymap(keymap, "Shift-Tab");
      const canonicalBack = pressInSession(
        session,
        select(canonical.state, BETA_START, to),
        "Shift-Tab",
      );
      const plain = TEXTS.map((text) => ({
        text,
        indentFirstLine: null,
        indentLeft: null,
      }));
      expect(canonicalBack.type).toBe("outdentParagraphs");
      expect(indents(keymapBack)).toEqual(plain);
      expect(indents(canonicalBack.state)).toEqual(plain);
      expect(firstLinesInDocument(canonicalBack.document)).toEqual([
        null,
        null,
        null,
      ]);
    },
  );

  test("Backspace at the start takes the first-line indent back", () => {
    const { session, state } = start();
    const caret = select(state, BETA_START, BETA_START);
    const keymap = pressInKeymap(caret, "Tab");
    const canonical = pressInSession(session, caret, "Tab");

    const keymapBack = backspaceInKeymap(
      select(keymap, BETA_START, BETA_START),
    );
    const canonicalBack = backspaceInSession(
      session,
      select(canonical.state, BETA_START, BETA_START),
    );
    const plain = TEXTS.map((text) => ({
      text,
      indentFirstLine: null,
      indentLeft: null,
    }));
    expect(indents(keymapBack)).toEqual(plain);
    expect(indents(canonicalBack.state)).toEqual(plain);
    expect(firstLinesInDocument(canonicalBack.document)).toEqual([
      null,
      null,
      null,
    ]);
  });

  test("a second Tab steps the left indent, and Shift+Tab undoes them in turn", () => {
    const { session, state } = start();
    const caret = (from: EditorState) => select(from, BETA_START, BETA_START);
    let keymap = caret(state);
    let canonical = caret(state);
    const both = (key: Key) => {
      keymap = caret(pressInKeymap(keymap, key));
      canonical = caret(pressInSession(session, canonical, key).state);
      expect(indents(keymap)).toEqual(indents(canonical));
      return indents(canonical)[1];
    };
    expect(both("Tab")).toEqual({
      text: "Beta",
      indentFirstLine: 720,
      indentLeft: null,
    });
    expect(both("Tab")).toEqual({
      text: "Beta",
      indentFirstLine: 720,
      indentLeft: 720,
    });
    expect(both("Shift-Tab")).toEqual({
      text: "Beta",
      indentFirstLine: null,
      indentLeft: 720,
    });
    expect(both("Shift-Tab")).toEqual({
      text: "Beta",
      indentFirstLine: null,
      indentLeft: null,
    });
    // Nothing left to take back: Shift+Tab leaves the paragraph alone.
    expect(tabKeyAction(canonical, "decrease")).toEqual({ kind: "plain" });
    expect(
      pressInSession(session, canonical, "Shift-Tab").type,
    ).toBeUndefined();
  });

  // The parser stores `w:hanging` as a negative first line beside the flag;
  // other producers state the magnitude.
  test.each([-360, 360])(
    "over a hanging first line (%p), Tab steps the left indent and Shift+Tab steps it back",
    (indentFirstLine) => {
      const doc = schema.node("doc", null, [
        schema.node(
          "paragraph",
          { indentFirstLine, hangingIndent: true, indentLeft: 360 },
          [schema.text("Hanging")],
        ),
      ]);
      const state = EditorState.create({
        schema,
        doc,
        selection: TextSelection.create(doc, 1),
      });
      expect(tabKeyAction(state, "increase")).toEqual({
        kind: "indent",
        edits: [{ position: 0, patch: { indentLeft: 1080 } }],
      });
      expect(indents(pressInKeymap(state, "Tab"))).toEqual([
        { text: "Hanging", indentFirstLine, indentLeft: 1080 },
      ]);
      expect(tabKeyAction(state, "decrease")).toEqual({
        kind: "indent",
        edits: [{ position: 0, patch: { indentLeft: null } }],
      });
    },
  );

  test("elsewhere in the paragraph, Tab types a tab and Shift+Tab changes nothing", () => {
    const { session, state } = start();
    const caret = select(
      state,
      { paragraph: 1, offset: 2 },
      { paragraph: 1, offset: 2 },
    );
    const typed = [
      { text: "Alpha", indentFirstLine: null, indentLeft: null },
      { text: "Be\tta", indentFirstLine: null, indentLeft: null },
      { text: "Gamma", indentFirstLine: null, indentLeft: null },
    ];
    const canonical = pressInSession(session, caret, "Tab");
    expect(canonical.type).toBe("tab");
    expect(indents(pressInKeymap(caret, "Tab"))).toEqual(typed);
    expect(indents(canonical.state)).toEqual(typed);
    expect(pressInSession(session, caret, "Shift-Tab").type).toBeUndefined();
    expect(indents(pressInKeymap(caret, "Shift-Tab"))).toEqual(indents(caret));
  });

  test("a caret in an empty paragraph types a tab", () => {
    const doc = schema.node("doc", null, [schema.node("paragraph")]);
    const state = EditorState.create({
      schema,
      doc,
      selection: TextSelection.create(doc, 1),
    });
    expect(tabKeyAction(state, "increase")).toEqual({ kind: "plain" });
    expect(indents(pressInKeymap(state, "Tab"))).toEqual([
      { text: "\t", indentFirstLine: null, indentLeft: null },
    ]);
  });

  test("suggesting, Tab at a paragraph start is a tracked first-line indent", async () => {
    const open = async (mode: EditorMode) => {
      const shape = documentShape("plain-markdown");
      const state = createHarnessState(
        await parseShapeDocument(await shape.build()),
        mode,
      );
      return state.apply(
        state.tr.setSelection(TextSelection.create(state.doc, 1)),
      );
    };
    const press = (state: EditorState) => {
      const view = new HeadlessEditorView(state);
      view.pressKey("Tab");
      return view.state;
    };
    const before = await open("suggesting");
    const suggesting = press(before);
    const direct = press(await open("editing"));
    expect(direct.doc.firstChild?.attrs["indentFirstLine"]).toBe(720);
    expect(summarizeState(resolveAllChanges(suggesting, "reject"))).toEqual(
      summarizeState(resolveAllChanges(before, "reject")),
    );
    expect(summarizeState(resolveAllChanges(suggesting, "accept"))).toEqual(
      summarizeState(resolveAllChanges(direct, "accept")),
    );
  });
});
