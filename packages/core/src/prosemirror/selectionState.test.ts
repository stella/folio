import { describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import { schema } from "./schema";
import {
  extractSelectionSnapshot,
  extractSelectionState,
} from "./selectionState";

const bold = schema.marks["bold"]!;
const underline = schema.marks["underline"]!;

function paragraphWithBoldRun() {
  // Text node layout: "before " (plain) + "Parent" (bold) + " after" (plain).
  // Cursor positions (1-indexed inside paragraph):
  //   1               start of "before "
  //   8               just after "before " — same-paragraph boundary entering bold
  //   14              end of "Parent"
  //   20              end of " after"
  return schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.text("before "),
      schema.text("Parent", [bold.create()]),
      schema.text(" after"),
    ]),
  ]);
}

function stateAt(from: number, to: number): EditorState {
  const doc = paragraphWithBoldRun();
  return EditorState.create({ doc }).apply(
    EditorState.create({ doc }).tr.setSelection(
      TextSelection.create(doc, from, to),
    ),
  );
}

describe("extractSelectionState — bold detection", () => {
  test("reports bold for a selection that starts at a same-paragraph non-bold→bold boundary", () => {
    // Selection: from boundary (8) to 2 chars into "Parent" (10).
    // $from.marks() is left-biased and would return the prior text node's
    // marks (non-bold), making the toolbar misreport bold as inactive even
    // though the selected content is entirely bold. The range walk fixes it.
    const state = stateAt(8, 10);
    const result = extractSelectionState(state);

    expect(result?.textFormatting.bold).toBe(true);
  });

  test("reports bold for a selection fully inside a bold run", () => {
    const state = stateAt(9, 13);
    const result = extractSelectionState(state);

    expect(result?.textFormatting.bold).toBe(true);
  });

  test("reports bold for a mixed selection that crosses bold and non-bold text", () => {
    // Spans the boundary on both sides: "before " (plain) + "Parent" (bold).
    // Match toggleMark semantics — bold present anywhere in the range counts.
    const state = stateAt(3, 12);
    const result = extractSelectionState(state);

    expect(result?.textFormatting.bold).toBe(true);
  });

  test("reports bold=false for a selection entirely inside non-bold text", () => {
    const state = stateAt(2, 6);
    const result = extractSelectionState(state);

    expect(result?.textFormatting.bold).toBeUndefined();
  });

  test("empty cursor at a non-bold→bold boundary keeps left-biased semantics", () => {
    // Empty selection uses storedMarks || $from.marks(); preserves the
    // existing typing-into-cursor behavior.
    const state = stateAt(8, 8);
    const result = extractSelectionState(state);

    expect(result?.textFormatting.bold).toBeUndefined();
  });

  test("preserves zero line spacing in paragraph selection state", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          lineSpacing: 0,
          lineSpacingRule: "auto",
        },
        [schema.text("Zero")],
      ),
    ]);
    const state = EditorState.create({
      doc,
      selection: TextSelection.create(doc, 2, 2),
    });

    const result = extractSelectionState(state);

    expect(result?.paragraphFormatting.lineSpacing).toBe(0);
    expect(result?.paragraphFormatting.lineSpacingRule).toBe("auto");
  });

  test("preserves explicit zero and false paragraph attributes", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          indentLeft: 0,
          indentRight: 0,
          indentFirstLine: 0,
          hangingIndent: false,
          snapToGrid: false,
          styleId: "",
        },
        [schema.text("Explicit")],
      ),
    ]);
    const state = EditorState.create({
      doc,
      selection: TextSelection.create(doc, 2, 2),
    });

    const result = extractSelectionState(state);

    expect(result?.paragraphFormatting).toMatchObject({
      indentLeft: 0,
      indentRight: 0,
      indentFirstLine: 0,
      hangingIndent: false,
      snapToGrid: false,
    });
    expect(result?.styleId).toBe("");
  });

  test("keeps every canonical font-family slot in the selection snapshot", () => {
    const fontFamily = schema.marks["fontFamily"];
    if (!fontFamily) {
      throw new Error("Expected fontFamily mark in schema");
    }
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("Fonts", [
          fontFamily.create({
            ascii: "Aptos",
            hAnsi: "Aptos",
            eastAsia: "Yu Gothic",
            cs: "Noto Naskh Arabic",
            asciiTheme: "majorAscii",
            hAnsiTheme: "majorHAnsi",
            eastAsiaTheme: "majorEastAsia",
            csTheme: "majorBidi",
          }),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      doc,
      selection: TextSelection.create(doc, 1, 6),
    });

    expect(extractSelectionSnapshot(state).textFormatting.fontFamily).toEqual({
      ascii: "Aptos",
      hAnsi: "Aptos",
      eastAsia: "Yu Gothic",
      cs: "Noto Naskh Arabic",
      asciiTheme: "majorAscii",
      hAnsiTheme: "majorHAnsi",
      eastAsiaTheme: "majorEastAsia",
      csTheme: "majorBidi",
    });
  });
});

describe("extractSelectionState — underline none", () => {
  test('treats underline style "none" as inactive for toolbar state', () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("text", [
          underline.create({ style: "none", color: { rgb: "FF0000" } }),
        ]),
      ]),
    ]);
    const state = EditorState.create({ doc }).apply(
      EditorState.create({ doc }).tr.setSelection(
        TextSelection.create(doc, 3, 3),
      ),
    );

    const result = extractSelectionState(state);

    expect(result?.textFormatting.underline).toBeUndefined();
  });

  test("prefers visible underline when hidden underline occurs first", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("hidden", [underline.create({ style: "none" })]),
        schema.text("visible", [underline.create({ style: "single" })]),
      ]),
    ]);
    const state = EditorState.create({
      doc,
      selection: TextSelection.create(doc, 1, 14),
    });

    expect(
      extractSelectionState(state)?.textFormatting.underline,
    ).toMatchObject({
      style: "single",
    });
  });
});
