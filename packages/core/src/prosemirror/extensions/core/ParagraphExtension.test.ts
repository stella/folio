import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import type { Transaction } from "prosemirror-state";

import { expectParagraphFlowBlock } from "../../../../../../test/paragraphBlock";
import { requireNodeType } from "../../../../../../test/schemaTypes";
import { toFlowBlocks } from "../../../layout-bridge/convert/toFlowBlocks";
import type { Document } from "../../../types/document";
import { PARAGRAPH_ALIGNMENT_VALUES } from "../../../types/documentEnumValues";
import { AUTO_PARAGRAPH_SPACING_PX, formatPx } from "../../../utils/units";
import { fromProseDoc } from "../../conversion/fromProseDoc";
import { toProseDoc } from "../../conversion/toProseDoc";
import { schema, singletonManager } from "../../schema";

const paragraphDomAttrs = (
  attrs: Record<string, unknown>,
): Record<string, string> => {
  const paragraph = schema.node("paragraph", attrs);
  const toDOM = paragraph.type.spec.toDOM;
  if (!toDOM) {
    throw new Error("Expected paragraph node to provide toDOM");
  }

  const domSpec = toDOM(paragraph) as [string, Record<string, string>, number];

  return domSpec[1];
};

class FakeParagraphElement {
  readonly dataset: Record<string, string>;
  readonly style = {};

  constructor(dataset: Record<string, string>) {
    this.dataset = dataset;
  }
}

const parseParagraphDomAttrs = (dataset: Record<string, string>) => {
  const getAttrs = requireNodeType(schema, "paragraph").spec.parseDOM?.at(
    0,
  )?.getAttrs;
  if (!getAttrs) {
    panic("ParagraphExtension must define parseDOM[0].getAttrs");
  }

  const originalElement = globalThis.HTMLElement;
  Object.defineProperty(globalThis, "HTMLElement", {
    configurable: true,
    value: FakeParagraphElement,
  });

  try {
    return getAttrs(
      new FakeParagraphElement(dataset) as unknown as HTMLElement,
    );
  } finally {
    if (originalElement) {
      Object.defineProperty(globalThis, "HTMLElement", {
        configurable: true,
        value: originalElement,
      });
    } else {
      Reflect.deleteProperty(globalThis, "HTMLElement");
    }
  }
};

describe("ParagraphExtension", () => {
  test.each([
    "idStability",
    "alignmentFromStyle",
    "listMarkerTemplate",
    "reviewCarrier",
  ] as const)(
    "omits absent optional paragraph attribute %s from serialized state",
    (attribute) => {
      expect(
        requireNodeType(schema, "paragraph").spec.attrs?.[attribute]?.default,
      ).toBeUndefined();
      expect(JSON.stringify(schema.node("paragraph").toJSON())).not.toContain(
        `"${attribute}"`,
      );
    },
  );

  test("carries an imported TOC level through editor DOM", () => {
    expect(paragraphDomAttrs({ _tableOfContentsLevel: 2 })).toMatchObject({
      "data-table-of-contents-level": "2",
    });
    expect(paragraphDomAttrs({})).not.toHaveProperty(
      "data-table-of-contents-level",
    );
  });

  test("keeps direct and inherited alignment provenance distinct in editor DOM", () => {
    expect(
      paragraphDomAttrs({ alignment: "right", alignmentFromStyle: "right" }),
    ).toMatchObject({
      "data-alignment": "right",
      "data-alignment-from-style": "right",
    });
    expect(
      paragraphDomAttrs({ alignment: "right", alignmentFromStyle: "right" }),
    ).not.toHaveProperty("data-direct-alignment");
    expect(
      paragraphDomAttrs({
        alignment: "right",
        alignmentFromStyle: "right",
        _originalFormatting: { alignment: "right" },
      }),
    ).toMatchObject({
      "data-alignment": "right",
      "data-alignment-from-style": "right",
      "data-direct-alignment": "right",
    });
  });

  test.each(PARAGRAPH_ALIGNMENT_VALUES)(
    "parses every alignment value from each editor DOM attribute: %s",
    (alignment) => {
      expect(parseParagraphDomAttrs({ alignment })).toMatchObject({
        alignment,
        _originalFormatting: { alignment },
      });
      expect(
        parseParagraphDomAttrs({ directAlignment: alignment }),
      ).toMatchObject({
        _originalFormatting: { alignment },
      });
      expect(
        parseParagraphDomAttrs({ alignmentFromStyle: alignment }),
      ).toMatchObject({
        alignmentFromStyle: alignment,
      });
    },
  );

  test("ignores invalid alignment values from every editor DOM attribute", () => {
    expect(
      parseParagraphDomAttrs({
        alignment: "invalid",
        directAlignment: "invalid",
        alignmentFromStyle: "invalid",
      }),
    ).toEqual({});
  });

  test("recomputes the TOC role when paragraph styles change", () => {
    const hyperlink = schema.marks["hyperlink"]?.create({
      href: "#generic-section",
    });
    if (!hyperlink) {
      throw new Error("Expected hyperlink mark");
    }
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { styleId: "LocalizedTocEntry", _tableOfContentsLevel: 1 },
        [schema.text("Generic entry", [hyperlink])],
      ),
    ]);
    let state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, 1),
    });
    const applyStyle = singletonManager.getCommand("applyStyle");
    const clearStyle = singletonManager.getCommand("clearStyle");
    if (!applyStyle || !clearStyle) {
      throw new Error("Missing paragraph style commands");
    }

    applyStyle("LocalizedBody", { styleName: "Body Text" })(
      state,
      (tr: Transaction) => {
        state = state.apply(tr);
      },
    );
    expect(state.doc.firstChild?.attrs["_tableOfContentsLevel"]).toBeNull();
    const bodyRun = expectParagraphFlowBlock(
      toFlowBlocks(state.doc).at(0),
    ).runs.at(0);
    expect(bodyRun?.hyperlink?.noDefaultStyle).toBeUndefined();

    applyStyle("LocalizedTocEntry", { styleName: "toc 1" })(
      state,
      (tr: Transaction) => {
        state = state.apply(tr);
      },
    );
    expect(state.doc.firstChild?.attrs["_tableOfContentsLevel"]).toBe(1);

    clearStyle()(state, (tr: Transaction) => {
      state = state.apply(tr);
    });
    expect(state.doc.firstChild?.attrs["_tableOfContentsLevel"]).toBeNull();
  });

  test("preserves explicit list paragraph left indent", () => {
    const attrs = paragraphDomAttrs({
      indentLeft: 1440,
      numPr: { kind: "reference", numId: 1, ilvl: 0 },
    });

    expect(attrs["style"]).toContain("margin-left: 96px");
    expect(attrs["style"]).not.toContain("margin-left: 48px");
  });

  test("uses the synthetic list indent when left indent is null", () => {
    const attrs = paragraphDomAttrs({
      indentLeft: null,
      numPr: { kind: "reference", numId: 1, ilvl: 1 },
    });

    expect(attrs["style"]).toContain("margin-left: 96px");
  });

  test("spacing edits make the DOM gate ignore imported auto-spacing (#823)", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 200,
          _originalFormatting: {
            beforeAutospacing: true,
            afterAutospacing: true,
          },
          _autospacingBase: { before: 200 },
        },
        [schema.text("x")],
      ),
    ]);
    let state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, 1),
    });

    const setSpaceBefore = singletonManager.getCommand("setSpaceBefore");
    if (!setSpaceBefore) {
      throw new Error("Missing setSpaceBefore command");
    }
    setSpaceBefore(240)(state, (tr: Transaction) => {
      state = state.apply(tr);
    });

    const para = state.doc.firstChild;
    expect(para?.attrs["spaceBefore"]).toBe(240);
    const original = para?.attrs["_originalFormatting"] as
      | {
          beforeAutospacing?: boolean;
          afterAutospacing?: boolean;
          spaceBefore?: number;
        }
      | undefined;
    expect(original?.beforeAutospacing).toBe(true);
    expect(original?.afterAutospacing).toBe(true);
    expect(original?.spaceBefore).toBeUndefined();

    const domAttrs = paragraphDomAttrs(para?.attrs ?? {});
    expect(domAttrs["style"]).toContain("margin-top: 16px");
    expect(domAttrs["style"]).not.toContain(
      `margin-top: ${formatPx(AUTO_PARAGRAPH_SPACING_PX)}`,
    );
  });

  test("line-spacing edits preserve the imported before and after sides", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 120,
          spaceAfter: 240,
          lineSpacing: 240,
          lineSpacingRule: "auto",
          _originalFormatting: {
            spaceBefore: 120,
            spaceAfter: 240,
            lineSpacing: 240,
            lineSpacingRule: "auto",
          },
        },
        [schema.text("x")],
      ),
    ]);
    let state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, 1),
    });

    const setLineSpacing = singletonManager.getCommand("setLineSpacing");
    if (!setLineSpacing) {
      throw new Error("Missing setLineSpacing command");
    }
    setLineSpacing(480)(state, (tr: Transaction) => {
      state = state.apply(tr);
    });

    expect(state.doc.firstChild?.attrs["lineSpacingExplicit"]).toBe("both");
    const baseDocument: Document = { package: { document: { content: [] } } };
    const paragraph = fromProseDoc(state.doc, baseDocument, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    expect(paragraph.formatting?.lineSpacing).toBe(480);
    expect(paragraph.formatting?.spaceBefore).toBe(120);
    expect(paragraph.formatting?.spaceAfter).toBe(240);
  });

  test("setting zero line spacing writes a direct override", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("x")]),
    ]);
    let state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, 1),
    });

    const setLineSpacing = singletonManager.getCommand("setLineSpacing");
    if (!setLineSpacing) {
      throw new Error("Missing setLineSpacing command");
    }
    setLineSpacing(0)(state, (tr: Transaction) => {
      state = state.apply(tr);
    });

    expect(state.doc.firstChild?.attrs["lineSpacingExplicit"]).toBe("both");
    const baseDocument: Document = { package: { document: { content: [] } } };
    const paragraph = fromProseDoc(state.doc, baseDocument, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    expect(paragraph.formatting?.lineSpacing).toBe(0);
    expect(paragraph.formatting?.lineSpacingRule).toBe("auto");
  });

  test("removing inherited spacing writes an explicit zero", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 200,
          _originalFormatting: { styleId: "Normal" },
        },
        [schema.text("x")],
      ),
    ]);
    let state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, 1),
    });

    const setSpaceBefore = singletonManager.getCommand("setSpaceBefore");
    if (!setSpaceBefore) {
      throw new Error("Missing setSpaceBefore command");
    }
    setSpaceBefore(0)(state, (tr: Transaction) => {
      state = state.apply(tr);
    });

    const baseDocument: Document = { package: { document: { content: [] } } };
    const paragraph = fromProseDoc(state.doc, baseDocument, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    expect(paragraph.formatting?.spaceBefore).toBe(0);
  });

  test("applying a style with spacing overrides imported auto-spacing (#823)", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 200,
          _originalFormatting: {
            beforeAutospacing: true,
          },
          _autospacingBase: { before: 200 },
        },
        [schema.text("x")],
      ),
    ]);
    let state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, 1),
    });

    const applyStyle = singletonManager.getCommand("applyStyle");
    if (!applyStyle) {
      throw new Error("Missing applyStyle command");
    }
    applyStyle("Spaced", {
      paragraphFormatting: { spaceBefore: 360 },
    })(state, (tr: Transaction) => {
      state = state.apply(tr);
    });

    const para = state.doc.firstChild;
    expect(para?.attrs["styleId"]).toBe("Spaced");
    expect(para?.attrs["spaceBefore"]).toBe(360);

    const domAttrs = paragraphDomAttrs(para?.attrs ?? {});
    expect(domAttrs["style"]).toContain("margin-top: 24px");
    expect(domAttrs["style"]).not.toContain(
      `margin-top: ${formatPx(AUTO_PARAGRAPH_SPACING_PX)}`,
    );

    const block = expectParagraphFlowBlock(toFlowBlocks(state.doc).at(0));
    expect(block.attrs?.spacing?.before).toBe(24);

    const saved = fromProseDoc(
      state.doc,
      { package: { document: { content: [] } } },
      {
        stylesheetSource: {
          type: "supplied",
          styles: {
            styles: [
              {
                type: "paragraph",
                styleId: "Spaced",
                name: "Spaced",
                pPr: { spaceBefore: 360 },
              },
            ],
          },
        },
      },
    );
    const paragraph = saved.package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    expect(paragraph.formatting?.styleId).toBe("Spaced");
    expect(paragraph.formatting?.spaceBefore).toBeUndefined();
    expect(paragraph.formatting?.beforeAutospacing).toBeUndefined();
  });

  test("applying a style does not inline any resolved spacing attribute", () => {
    const targetFormatting = {
      spaceBefore: 480,
      spaceAfter: 600,
      lineSpacing: 240,
      lineSpacingRule: "auto",
      beforeAutospacing: true,
      afterAutospacing: false,
    } as const;
    const source: Document = {
      package: {
        styles: {
          styles: [
            { type: "paragraph", styleId: "Target", pPr: targetFormatting },
          ],
        },
        document: {
          content: [
            {
              type: "paragraph",
              formatting: {
                styleId: "Source",
                spaceBefore: 120,
                spaceAfter: 240,
                lineSpacing: 360,
                lineSpacingRule: "exact",
                beforeAutospacing: false,
                afterAutospacing: true,
              },
              content: [
                { type: "run", content: [{ type: "text", text: "Restyle" }] },
              ],
            },
          ],
        },
      },
    };
    const doc = toProseDoc(source);
    let state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, 1),
    });
    const applyStyle = singletonManager.getCommand("applyStyle");
    if (!applyStyle) {
      throw new Error("Missing applyStyle command");
    }

    applyStyle("Target", {
      paragraphFormatting: targetFormatting,
    })(state, (tr: Transaction) => {
      state = state.apply(tr);
    });

    expect(state.doc.firstChild?.attrs["lineSpacingExplicit"]).toBeNull();
    const saved = fromProseDoc(state.doc, source, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = saved.package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    expect(paragraph.formatting).toEqual({ styleId: "Target" });
  });

  test("applying a style without auto spacing clears the imported auto-spacing baseline (#823)", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          _originalFormatting: {
            beforeAutospacing: true,
          },
          _autospacingBase: { before: null },
        },
        [schema.text("x")],
      ),
    ]);
    let state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, 1),
    });

    const applyStyle = singletonManager.getCommand("applyStyle");
    if (!applyStyle) {
      throw new Error("Missing applyStyle command");
    }
    applyStyle("Normal", {
      paragraphFormatting: {},
    })(state, (tr: Transaction) => {
      state = state.apply(tr);
    });

    const para = state.doc.firstChild;
    expect(para?.attrs["styleId"]).toBe("Normal");
    expect(para?.attrs["_autospacingBase"]).toBeNull();

    const domAttrs = paragraphDomAttrs(para?.attrs ?? {});
    expect(domAttrs["style"] ?? "").not.toContain(
      `margin-top: ${formatPx(AUTO_PARAGRAPH_SPACING_PX)}`,
    );

    const block = expectParagraphFlowBlock(toFlowBlocks(state.doc).at(0));
    expect(block.attrs?.spacing?.before).not.toBe(AUTO_PARAGRAPH_SPACING_PX);
  });

  test("the DOM gate applies style-sourced auto spacing with no numeric baseline (#823)", () => {
    const domAttrs = paragraphDomAttrs({
      _originalFormatting: { styleId: "AutoSpacing" },
      _autospacingBase: { before: null },
    });

    expect(domAttrs["style"]).toContain(
      `margin-top: ${formatPx(AUTO_PARAGRAPH_SPACING_PX)}`,
    );
  });
});
