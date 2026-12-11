/**
 * Focused unit tests for list toggle ergonomics:
 * - Rewriting a plain paragraph's own `w:ind` when toggling a list on (clearing
 *   margin/marker-position overrides while preserving intentional user indents).
 * - Continuing a nearby list earlier or below across a plain empty separator
 *   paragraph.
 * - Removing the `List Paragraph` style when toggling a list off.
 */
import { describe, expect, test } from "bun:test";
import { type Command, EditorState, TextSelection } from "prosemirror-state";

import { finalizeParagraphFormatting } from "@stll/docx-core/model";

import { createReferenceEditorKit } from "../../../__tests__/createReferenceEditorKit";
import { paragraphNumberingReferenceId } from "../../../docx/numberingReference";
import { fromMarkdown } from "../../../markdown/fromMarkdown";
import type { Document } from "../../../types/document";
import { expectParagraphAttrs } from "../../attrs";
import { toProseDoc } from "../../conversion/toProseDoc";
import { createDocumentNumberingPlugin } from "../../plugins/documentNumbering";
import { createDocumentStylesPlugin } from "../../plugins/documentStyles";
import { ExtensionManager } from "../ExtensionManager";
import { toggleBulletList, toggleNumberedList } from "./ListExtension";

const createState = (docModel: Document): EditorState => {
  const manager = new ExtensionManager(createReferenceEditorKit());
  const pmDoc = toProseDoc(docModel, {
    ...(docModel.package.styles === undefined
      ? {}
      : { styles: docModel.package.styles }),
    ...(docModel.package.theme === undefined
      ? {}
      : { theme: docModel.package.theme }),
  });
  return EditorState.create({
    doc: pmDoc,
    plugins: [
      createDocumentNumberingPlugin(docModel.package.numbering),
      createDocumentStylesPlugin(docModel.package.styles),
      ...manager.getPlugins(),
    ],
  });
};

const runOnParagraph = (
  state: EditorState,
  targetText: string,
  command: Command,
): EditorState => {
  let targetPos = -1;
  state.doc.descendants((node, pos) => {
    if (node.type.name === "paragraph" && node.textContent === targetText) {
      targetPos = pos + 1;
      return false;
    }
    return true;
  });
  if (targetPos < 0) {
    throw new Error(`Paragraph "${targetText}" not found`);
  }
  const selected = state.apply(
    state.tr.setSelection(TextSelection.create(state.doc, targetPos)),
  );
  let next = selected;
  const handled = command(selected, (tr) => {
    next = selected.apply(tr);
  });
  expect(handled).toBe(true);
  return next;
};

const attrsOf = (state: EditorState, targetText: string) => {
  const matches: ReturnType<typeof expectParagraphAttrs>[] = [];
  state.doc.descendants((node) => {
    if (node.type.name === "paragraph" && node.textContent === targetText) {
      matches.push(expectParagraphAttrs(node));
      return false;
    }
    return true;
  });
  const found = matches.at(0);
  if (found === undefined) {
    throw new Error(`Paragraph "${targetText}" not found`);
  }
  return found;
};

describe("ListExtension toggle ergonomics", () => {
  test("toggling a plain list on clears explicit left=0/firstLine=0 so the list level indent applies", () => {
    const model = fromMarkdown("Margin paragraph");
    const [para] = model.package.document.content;
    if (para?.type !== "paragraph") throw new Error("Missing paragraph");
    const formatted = finalizeParagraphFormatting({
      indentLeft: 0,
      indentFirstLine: 0,
      indentRight: 240,
    });
    if (formatted !== undefined) {
      para.formatting = formatted;
    }

    const state = createState(model);
    const toggled = runOnParagraph(state, "Margin paragraph", toggleBulletList);
    const attrs = attrsOf(toggled, "Margin paragraph");
    // Level 0 default bullet indent is 720 twips with 360 hanging (-360).
    expect(attrs.indentLeft).toBe(720);
    expect(attrs.indentFirstLine).toBe(-360);
    expect(attrs.hangingIndent).toBe(true);
    // Trailing indent is preserved.
    expect(attrs.indentRight).toBe(240);
  });

  test("toggling a plain list on clears marker-position indentLeft while preserving intentional user indents", () => {
    const model = fromMarkdown("At marker\n\nCustom indent");
    const [atMarker, custom] = model.package.document.content;
    if (atMarker?.type !== "paragraph" || custom?.type !== "paragraph") {
      throw new Error("Missing paragraphs");
    }
    // Level 0 marker position is 720 - 360 = 360 twips.
    const markerFmt = finalizeParagraphFormatting({ indentLeft: 360 });
    if (markerFmt !== undefined) {
      atMarker.formatting = markerFmt;
    }
    const customFmt = finalizeParagraphFormatting({
      indentLeft: 1440,
      indentFirstLine: 180,
    });
    if (customFmt !== undefined) {
      custom.formatting = customFmt;
    }

    let state = createState(model);
    state = runOnParagraph(state, "At marker", toggleNumberedList);
    state = runOnParagraph(state, "Custom indent", toggleNumberedList);

    const markerAttrs = attrsOf(state, "At marker");
    expect(markerAttrs.indentLeft).toBe(720);
    expect(markerAttrs.hangingIndent).toBe(true);

    const customAttrs = attrsOf(state, "Custom indent");
    expect(customAttrs.indentLeft).toBe(1440);
    expect(customAttrs.indentFirstLine).toBe(180);
    expect(customAttrs.hangingIndent).toBe(false);
  });

  test("continues an earlier list across an empty plain separator paragraph", () => {
    const model = fromMarkdown("1. First\n2. Second");
    model.package.document.content.push(
      { type: "paragraph", content: [] },
      {
        type: "paragraph",
        content: [{ type: "run", content: [{ type: "text", text: "Third" }] }],
      },
    );

    const state = createState(model);
    const firstNumId = paragraphNumberingReferenceId(
      attrsOf(state, "First").numPr ?? undefined,
    );
    expect(firstNumId).toBeDefined();

    const next = runOnParagraph(state, "Third", toggleNumberedList);
    const thirdNumId = paragraphNumberingReferenceId(
      attrsOf(next, "Third").numPr ?? undefined,
    );
    expect(thirdNumId).toBe(firstNumId);
  });

  test("continues a nearby list below across an empty plain separator paragraph", () => {
    const model = fromMarkdown("1. Existing\n2. Following");
    model.package.document.content.unshift(
      {
        type: "paragraph",
        content: [
          { type: "run", content: [{ type: "text", text: "Leading" }] },
        ],
      },
      { type: "paragraph", content: [] },
    );

    const state = createState(model);
    const existingNumId = paragraphNumberingReferenceId(
      attrsOf(state, "Existing").numPr ?? undefined,
    );
    expect(existingNumId).toBeDefined();

    const next = runOnParagraph(state, "Leading", toggleNumberedList);
    const leadingNumId = paragraphNumberingReferenceId(
      attrsOf(next, "Leading").numPr ?? undefined,
    );
    expect(leadingNumId).toBe(existingNumId);
  });

  test("removes the List Paragraph style when toggling a list off", () => {
    const model = fromMarkdown("- Styled item");
    const styles = model.package.styles;
    if (!styles) throw new Error("Missing styles");
    if (!styles.styles.some((s) => s.styleId === "ListParagraph")) {
      styles.styles.push({
        type: "paragraph",
        styleId: "ListParagraph",
        name: "List Paragraph",
        basedOn: "Normal",
        pPr: { indentLeft: 720, contextualSpacing: true },
      });
    }
    const [para] = model.package.document.content;
    if (para?.type !== "paragraph") throw new Error("Missing paragraph");
    para.formatting = {
      ...para.formatting,
      styleId: "ListParagraph",
    };

    const state = createState(model);
    expect(attrsOf(state, "Styled item").styleId).toBe("ListParagraph");

    const toggledOff = runOnParagraph(state, "Styled item", toggleBulletList);
    const offAttrs = attrsOf(toggledOff, "Styled item");
    expect(offAttrs.numPr ?? null).toBeNull();
    expect(offAttrs.styleId ?? null).toBeNull();
    expect(offAttrs.indentLeft ?? null).toBeNull();
  });

  test("reprojects inherited style fields like keepNext when removing List Paragraph style while keeping direct overrides", () => {
    const model = fromMarkdown("- Styled item");
    const styles = model.package.styles;
    if (!styles) throw new Error("Missing styles");
    const existing = styles.styles.find((s) => s.styleId === "ListParagraph");
    if (existing) {
      existing.pPr = {
        ...existing.pPr,
        indentLeft: 720,
        contextualSpacing: true,
        keepNext: true,
        widowControl: false,
      };
    } else {
      styles.styles.push({
        type: "paragraph",
        styleId: "ListParagraph",
        name: "List Paragraph",
        basedOn: "Normal",
        pPr: {
          indentLeft: 720,
          contextualSpacing: true,
          keepNext: true,
          widowControl: false,
        },
      });
    }
    const [para] = model.package.document.content;
    if (para?.type !== "paragraph") throw new Error("Missing paragraph");
    para.formatting = {
      ...para.formatting,
      styleId: "ListParagraph",
      keepLines: true,
    };

    const state = createState(model);
    expect(attrsOf(state, "Styled item").keepNext).toBe(true);
    expect(attrsOf(state, "Styled item").widowControl).toBe(false);

    const toggledOff = runOnParagraph(state, "Styled item", toggleBulletList);
    const offAttrs = attrsOf(toggledOff, "Styled item");
    expect(offAttrs.styleId ?? null).toBeNull();
    expect(offAttrs.keepNext ?? null).toBeNull();
    expect(offAttrs.widowControl ?? null).toBeNull();
    // Direct override is preserved.
    expect(offAttrs.keepLines).toBe(true);
  });

  test("does not treat a paragraph holding a non-text inline node as an empty separator", () => {
    const model = fromMarkdown("1. First\n2. Second");
    model.package.document.content.push(
      {
        type: "paragraph",
        content: [{ type: "run", content: [{ type: "tab" }] }],
      },
      {
        type: "paragraph",
        content: [{ type: "run", content: [{ type: "text", text: "Third" }] }],
      },
    );

    const state = createState(model);
    const firstNumId = paragraphNumberingReferenceId(
      attrsOf(state, "First").numPr ?? undefined,
    );
    const next = runOnParagraph(state, "Third", toggleNumberedList);
    const thirdNumId = paragraphNumberingReferenceId(
      attrsOf(next, "Third").numPr ?? undefined,
    );
    expect(thirdNumId).toBeDefined();
    expect(thirdNumId).not.toBe(firstNumId);
  });

  test("preserves non-List-Paragraph styles when toggling a list off", () => {
    const model = fromMarkdown("- Quoted item");
    const styles = model.package.styles;
    if (!styles) throw new Error("Missing styles");
    styles.styles.push({
      type: "paragraph",
      styleId: "CustomQuote",
      name: "Custom Quote",
      basedOn: "Normal",
      pPr: { indentLeft: 720 },
    });
    const [para] = model.package.document.content;
    if (para?.type !== "paragraph") throw new Error("Missing paragraph");
    para.formatting = {
      ...para.formatting,
      styleId: "CustomQuote",
    };

    const state = createState(model);
    const toggledOff = runOnParagraph(state, "Quoted item", toggleBulletList);
    const offAttrs = attrsOf(toggledOff, "Quoted item");
    expect(offAttrs.numPr ?? null).toBeNull();
    expect(offAttrs.styleId).toBe("CustomQuote");
  });
});
