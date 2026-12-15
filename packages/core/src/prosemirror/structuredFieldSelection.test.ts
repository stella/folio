/**
 * A field whose result is kept in runs is one thing to an edit, wherever a
 * selection is set: it is kept as it was or removed whole, never edited inside.
 */

import { describe, expect, test } from "bun:test";
import type { Node as PMNode } from "prosemirror-model";
import { NodeSelection, TextSelection } from "prosemirror-state";

import {
  createHarnessState,
  HeadlessEditorView,
  textblocks,
} from "../__tests__/editorHarness";
import type { Document, ParagraphContent, Run } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { dispatchEditorTextInput } from "./textInput";
import { validateProseMirrorDocument } from "./validation";

const run = (text: string, bold = false): Run => ({
  type: "run",
  ...(bold ? { formatting: { bold: true } } : {}),
  content: [{ type: "text", text }],
});
const RESULT = [run("20", true), run("14")];
const FIELDS = {
  complex: {
    type: "complexField",
    instruction: " DATE ",
    fieldType: "DATE",
    fieldCode: [
      { type: "run", content: [{ type: "instrText", text: " DATE " }] },
    ],
    fieldResult: RESULT,
  },
  simple: {
    type: "simpleField",
    instruction: " DATE ",
    fieldType: "DATE",
    content: RESULT,
  },
} as const satisfies Record<string, ParagraphContent>;

const documentWith = (field: ParagraphContent): Document => {
  const document = createEmptyDocument();
  document.package.document.content = [
    { type: "paragraph", content: [run("ab"), field, run("cd")] },
    { type: "paragraph", content: [run("ef")] },
  ];
  return document;
};

const EDITS = {
  type: (view) => view.typeText("xy"),
  backspace: (view) => view.pressKey("Backspace"),
  delete: (view) => view.pressKey("Delete"),
  enter: (view) => view.pressKey("Enter"),
  paste: (view) => view.pasteText("xy"),
} as const satisfies Record<string, (view: HeadlessEditorView) => unknown>;

const structuredFields = (doc: PMNode): PMNode[] => {
  const found: PMNode[] = [];
  doc.descendants((node) => {
    if (node.type.name === "structuredField") found.push(node);
  });
  return found;
};

const isInsideField = (doc: PMNode, position: number): boolean => {
  const $pos = doc.resolve(position);
  for (let depth = 1; depth <= $pos.depth; depth += 1)
    if ($pos.node(depth).type.name === "structuredField") return true;
  return false;
};

describe.each(
  (["complex", "simple"] as const).flatMap((kind) =>
    (["editing", "suggesting"] as const).map((mode) => ({ kind, mode })),
  ),
)("a $kind field with its result in runs, $mode", ({ kind, mode }) => {
  const state = createHarnessState(documentWith(FIELDS[kind]), mode);
  const [source] = structuredFields(state.doc);
  const positions = textblocks(state.doc).flatMap(({ node, pos }) =>
    Array.from(
      { length: node.content.size + 1 },
      (_, offset) => pos + 1 + offset,
    ),
  );
  const pairs = positions.flatMap((anchor) =>
    positions.map((head) => ({ anchor, head })),
  );
  const selected = (anchor: number, head: number): HeadlessEditorView => {
    const view = new HeadlessEditorView(state);
    view.dispatch(
      state.tr.setSelection(TextSelection.create(state.doc, anchor, head)),
    );
    return view;
  };

  const [field] = positions.flatMap((position) =>
    state.doc.nodeAt(position)?.type.name === "structuredField"
      ? [{ before: position, after: position + (source?.nodeSize ?? 0) }]
      : [],
  );
  if (source === undefined || field === undefined)
    throw new TypeError("The document holds the field.");
  const { before, after } = field;
  /** The document holds the field as it was, or not at all, and is valid. */
  const expectWhole = (doc: PMNode, copies = 1): void => {
    expect(validateProseMirrorDocument(doc).issues).toEqual([]);
    const fields = structuredFields(doc);
    expect(fields.length).toBeLessThanOrEqual(copies);
    for (const kept of fields) {
      expect(kept.attrs).toEqual(source.attrs);
      // A tracked deletion marks the field and what it holds together.
      const marks = kept.marks.filter((mark) => !mark.isInSet(source.marks));
      expect(
        kept.content.content.map((child) =>
          child
            .mark(child.marks.filter((mark) => !mark.isInSet(marks)))
            .toJSON(),
        ),
      ).toEqual(source.content.toJSON());
    }
  };

  test("a caret goes to its nearer edge, and a range takes in all of it", () => {
    expect(source.textContent).toBe("2014");
    expect(
      positions.filter((position) => isInsideField(state.doc, position)),
    ).toHaveLength(source.content.size + 1);
    const inside = (position: number) => isInsideField(state.doc, position);
    for (const { anchor, head } of pairs) {
      const { selection } = selected(anchor, head).state;
      const low = Math.min(anchor, head);
      const high = Math.max(anchor, head);
      if (anchor === head) {
        const nearer = head - before < after - head ? before : after;
        expect(selection.empty).toBe(true);
        expect(selection.head).toBe(inside(head) ? nearer : head);
        continue;
      }
      expect(selection.from).toBe(inside(low) ? before : low);
      expect(selection.to).toBe(inside(high) ? after : high);
      expect(selection.anchor < selection.head).toBe(anchor < head);
    }
  });

  test("a step into it from either edge passes it", () => {
    for (const anchor of positions.filter(
      (position) => !isInsideField(state.doc, position),
    ))
      for (const [edge, step, far] of [
        [before, before + 1, after],
        [after, after - 1, before],
      ] as const) {
        const view = selected(anchor, edge);
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(view.state.doc, anchor, step),
          ),
        );
        expect(view.state.selection.anchor).toBe(anchor);
        expect(view.state.selection.head).toBe(far);
      }
  });

  test("a range inside it takes in all of it, wherever the caret was", () => {
    const within = positions.filter((position) =>
      isInsideField(state.doc, position),
    );
    for (const caret of [before, after])
      for (const anchor of within)
        for (const head of within) {
          if (anchor === head) continue;
          const view = selected(caret, caret);
          view.dispatch(
            view.state.tr.setSelection(
              TextSelection.create(view.state.doc, anchor, head),
            ),
          );
          expect([view.state.selection.from, view.state.selection.to]).toEqual([
            before,
            after,
          ]);
        }
  });

  test("a node selected inside it gives way to the field", () => {
    const view = new HeadlessEditorView(state);
    view.dispatch(
      state.tr.setSelection(NodeSelection.create(state.doc, before + 1)),
    );
    expect(view.state.selection.toJSON()).toEqual(
      NodeSelection.create(state.doc, before).toJSON(),
    );
  });

  test("text the browser puts at any range keeps it whole or replaces it", () => {
    for (const { anchor, head } of pairs) {
      if (anchor > head) continue;
      const view = new HeadlessEditorView(state);
      dispatchEditorTextInput(view as never, {
        text: "x",
        from: anchor,
        to: head,
      });
      expect(view.state.doc.textContent).toContain("x");
      expectWhole(view.state.doc);
    }
  });

  test.each(Object.keys(EDITS) as (keyof typeof EDITS)[])(
    "%s at any selection keeps it whole or removes it whole",
    (edit) => {
      for (const { anchor, head } of pairs) {
        const view = selected(anchor, head);
        EDITS[edit](view);
        expectWhole(view.state.doc);
        if (anchor !== head) expect(view.state.doc.eq(state.doc)).toBe(false);
        if (edit === "type" || edit === "paste")
          expect(view.state.doc.textContent).toContain("xy");
      }
    },
  );

  test.each([true, false])(
    "any selection dropped at any place keeps it whole, moved: %p",
    (move) => {
      for (const { anchor, head } of pairs) {
        if (anchor >= head) continue;
        for (const place of positions) {
          const view = selected(anchor, head);
          view.drag(place, { move });
          if (isInsideField(state.doc, place))
            expect(view.state.doc.eq(state.doc)).toBe(true);
          // A suggested move keeps its source, marked as deleted.
          const copies = move && mode === "editing" ? 1 : 2;
          expectWhole(view.state.doc, copies);
        }
      }
    },
  );
});
