import { panic } from "better-result";
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { OP_STORIES } from "@stll/docx-core/ops";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  type CanonicalSession,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { ListExtension } from "../prosemirror/extensions/features/ListExtension";
import { tabIndentParagraphs } from "../prosemirror/paragraphIndentStep";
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
  if (type === "deleteTable") return panic("Tab does not delete a table.");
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
    const all = (to: number) =>
      tabIndentParagraphs(
        EditorState.create({
          schema,
          doc,
          selection: TextSelection.create(doc, 1, to),
        }),
      );
    expect(all(doc.content.size - 1)).toEqual([0, 7, 13]);
    // Ending at the start of a paragraph with text holds only the one before.
    expect(all(8)).toBeNull();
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
    expect(tabIndentParagraphs(state)).toBeNull();
    const plain = EditorState.create({
      schema,
      doc: schema.node("doc", null, [
        schema.node("paragraph", null, [schema.text("Plain")]),
        schema.node("paragraph", null, [schema.text("Other")]),
      ]),
    });
    expect(
      tabIndentParagraphs(
        plain.apply(
          plain.tr.setSelection(TextSelection.create(plain.doc, 2, 10)),
        ),
      ),
    ).toEqual([0, 7]);
  });
});
