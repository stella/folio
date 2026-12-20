import { describe, expect, test } from "bun:test";
import { DOMParser, Fragment, Slice } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  BODY_TEXT_OUTLINE_LEVEL,
  headingOutlineLevel,
} from "@stll/docx-core/model";
import { paragraphLogicalText } from "@stll/docx-core/ops";

import { assertExactModel } from "../../../../test/exactModel";
import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { assignDocumentParagraphPropertySourceContract } from "../docx/paragraphPropertySource";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
import type { Document, Paragraph, StyleDefinitions } from "../types/document";
import { readModel } from "../types/documentModel";
import { prepareCanonicalPaste } from "./canonicalClipboard";

const requireHeadingLevel = (level: number) => {
  const outlineLevel = headingOutlineLevel(level);
  if (outlineLevel === undefined)
    throw new TypeError(`Invalid heading level ${level}.`);
  return outlineLevel;
};

const LOCALIZED_STYLES: StyleDefinitions = {
  styles: [
    { styleId: "Normal", type: "paragraph", name: "Normal", default: true },
    {
      styleId: "Nadpis1",
      type: "paragraph",
      name: "heading 1",
      basedOn: "Normal",
      pPr: { outlineLevel: requireHeadingLevel(0) },
      rPr: { bold: true },
    },
    {
      styleId: "Nadpis2",
      type: "paragraph",
      name: "heading 2",
      basedOn: "Normal",
      pPr: { outlineLevel: requireHeadingLevel(1) },
    },
    {
      styleId: "Citace",
      type: "paragraph",
      name: "Quote",
      basedOn: "Normal",
      pPr: { indentLeft: 720 },
    },
    {
      styleId: "CustomForeign",
      type: "paragraph",
      rPr: { italic: true },
    },
  ],
};

const makeDestination = ({
  paragraphs,
  styles = LOCALIZED_STYLES,
}: {
  paragraphs: Paragraph[];
  styles?: StyleDefinitions;
}): Document => {
  const document: Document = {
    package: {
      document: { content: paragraphs },
      styles: structuredClone(styles),
    },
  };
  assignDocumentParagraphPropertySourceContract(document, "c".repeat(64));
  return document;
};

const modelParagraphs = (document: Document): Paragraph[] =>
  document.package.document.content.filter(
    (block): block is Paragraph => block.type === "paragraph",
  );

describe("canonical clipboard rich paste", () => {
  test("External HTML heading classes, built-in styles and empty target properties survive paste, DOCX reopen, undo and redo", async () => {
    const destination = makeDestination({
      paragraphs: [
        {
          type: "paragraph",
          paraId: "11111111",
          formatting: {
            alignment: "center",
            spaceBefore: 480,
            styleId: "CustomForeign",
          },
          content: [],
        },
      ],
    });
    const session = createCanonicalSession(destination).unwrap();
    let state = EditorState.create({ schema, doc: session.projection.doc });
    const before = session.document;
    const beforeSelection = state.selection.toJSON();
    const release = acquireHarnessDom();
    const slice = (() => {
      try {
        const container = document.createElement("div");
        container.innerHTML = `<p class="extra MsoUnknown MsoHeading1" style="text-align:left"><strong>Article One</strong></p>
          <p style="vendor-outline-level:4">Deep Heading</p>
          <p data-style-id="CustomForeign" style="text-align:justify">Foreign Style</p>
          <p class="MsoQuote" style="text-align:right">Closing Quote</p>`;
        return DOMParser.fromSchema(schema).parseSlice(container);
      } finally {
        release();
      }
    })();
    const commit = prepareCanonicalPaste({ session, state, slice }).unwrap();
    state = publishCanonicalProjection({ session, state, commit }).unwrap()
      .state;

    const pasted = modelParagraphs(readModel(session.document));
    expect(pasted.map(paragraphLogicalText)).toEqual([
      "Article One",
      "Deep Heading",
      "Foreign Style",
      "Closing Quote",
    ]);

    const first = pasted.at(0);
    const second = pasted.at(1);
    const third = pasted.at(2);
    const last = pasted.at(3);
    expect(first?.formatting?.styleId).toBe("Nadpis1");
    expect(first?.formatting?.outlineLevel).toEqual(headingOutlineLevel(0));
    expect(first?.formatting?.alignment).toBe("left");
    expect(first?.formatting?.spaceBefore).toBeUndefined();

    expect(second?.formatting?.styleId).toBe("Nadpis2");
    expect(second?.formatting?.outlineLevel).toEqual(headingOutlineLevel(3));

    expect(third?.formatting?.styleId).toBeUndefined();
    expect(third?.formatting?.alignment).toBe("both");

    expect(last?.formatting?.styleId).toBe("Citace");
    expect(last?.formatting?.alignment).toBe("right");
    expect(last?.formatting?.spaceBefore).toBeUndefined();

    const reopened = await parseDocx(
      await createDocx(readModel(session.document)),
      { preloadFonts: false },
    );
    const reopenedParagraphs = modelParagraphs(reopened);
    expect(reopenedParagraphs.map(paragraphLogicalText)).toEqual([
      "Article One",
      "Deep Heading",
      "Foreign Style",
      "Closing Quote",
    ]);
    expect(reopenedParagraphs.at(0)?.formatting?.styleId).toBe("Nadpis1");
    expect(reopenedParagraphs.at(0)?.formatting?.outlineLevel).toEqual(
      headingOutlineLevel(0),
    );
    expect(reopenedParagraphs.at(0)?.formatting?.alignment).toBe("left");
    expect(reopenedParagraphs.at(0)?.formatting?.spaceBefore).toBeUndefined();
    expect(reopenedParagraphs.at(1)?.formatting?.styleId).toBe("Nadpis2");
    expect(reopenedParagraphs.at(1)?.formatting?.outlineLevel).toEqual(
      headingOutlineLevel(3),
    );
    expect(reopenedParagraphs.at(2)?.formatting?.styleId).toBeUndefined();
    expect(reopenedParagraphs.at(2)?.formatting?.alignment).toBe("both");
    expect(reopenedParagraphs.at(3)?.formatting?.styleId).toBe("Citace");
    expect(reopenedParagraphs.at(3)?.formatting?.alignment).toBe("right");
    expect(reopenedParagraphs.at(3)?.formatting?.spaceBefore).toBeUndefined();

    const after = session.document;
    const afterSelection = state.selection.toJSON();
    state = publishCanonicalProjection({
      session,
      state,
      commit: session.prepareUndo(state).unwrap(),
    }).unwrap().state;
    assertExactModel(session.document, before);
    expect(state.selection.toJSON()).toEqual(beforeSelection);
    expect(session.canUndo).toBe(false);

    state = publishCanonicalProjection({
      session,
      state,
      commit: session.prepareRedo(state).unwrap(),
    }).unwrap().state;
    assertExactModel(session.document, after);
    expect(state.selection.toJSON()).toEqual(afterSelection);
  });

  test("direct outline levels map to destination heading styles and survive when no heading style exists", async () => {
    const localizedSession = createCanonicalSession(
      makeDestination({
        paragraphs: [
          {
            type: "paragraph",
            paraId: "22222221",
            formatting: { alignment: "right", spaceBefore: 360 },
            content: [],
          },
        ],
      }),
    ).unwrap();
    let localizedState = EditorState.create({
      schema,
      doc: localizedSession.projection.doc,
    });
    const outlineOnlySlice = new Slice(
      Fragment.from(
        schema.node(
          "paragraph",
          { outlineLevel: headingOutlineLevel(0) },
          schema.text("Direct Outline"),
        ),
      ),
      1,
      1,
    );
    localizedState = publishCanonicalProjection({
      session: localizedSession,
      state: localizedState,
      commit: prepareCanonicalPaste({
        session: localizedSession,
        state: localizedState,
        slice: outlineOnlySlice,
      }).unwrap(),
    }).unwrap().state;
    const mapped = modelParagraphs(readModel(localizedSession.document)).at(0);
    expect(mapped?.formatting?.styleId).toBe("Nadpis1");
    expect(mapped?.formatting?.outlineLevel).toEqual(headingOutlineLevel(0));
    expect(mapped?.formatting?.alignment).toBeUndefined();
    expect(mapped?.formatting?.spaceBefore).toBeUndefined();

    const bareSession = createCanonicalSession(
      makeDestination({
        styles: {
          styles: [
            {
              styleId: "Normal",
              type: "paragraph",
              name: "Normal",
              default: true,
            },
          ],
        },
        paragraphs: [
          {
            type: "paragraph",
            paraId: "22222222",
            formatting: { alignment: "center" },
            content: [],
          },
        ],
      }),
    ).unwrap();
    let bareState = EditorState.create({
      schema,
      doc: bareSession.projection.doc,
    });
    const bareSlice = new Slice(
      Fragment.fromArray([
        schema.node(
          "paragraph",
          { styleId: "MsoHeading2" },
          schema.text("Heading Without Style"),
        ),
        schema.node(
          "paragraph",
          { styleId: "MsoHeading1", outlineLevel: BODY_TEXT_OUTLINE_LEVEL },
          schema.text("Explicit Body Text"),
        ),
      ]),
      1,
      1,
    );
    bareState = publishCanonicalProjection({
      session: bareSession,
      state: bareState,
      commit: prepareCanonicalPaste({
        session: bareSession,
        state: bareState,
        slice: bareSlice,
      }).unwrap(),
    }).unwrap().state;
    const bareReopened = await parseDocx(
      await createDocx(readModel(bareSession.document)),
      { preloadFonts: false },
    );
    const bareParagraphs = modelParagraphs(bareReopened);
    expect(bareParagraphs.at(0)?.formatting?.styleId).toBeUndefined();
    expect(bareParagraphs.at(0)?.formatting?.outlineLevel).toEqual(
      headingOutlineLevel(1),
    );
    expect(bareParagraphs.at(1)?.formatting?.styleId).toBeUndefined();
    expect(bareParagraphs.at(1)?.formatting?.outlineLevel).toEqual(
      BODY_TEXT_OUTLINE_LEVEL,
    );
  });

  test("plain paste control preserves empty target paragraph formatting and strips pasted styles", () => {
    const destination = makeDestination({
      paragraphs: [
        {
          type: "paragraph",
          paraId: "33333333",
          formatting: {
            alignment: "center",
            spaceBefore: 480,
            styleId: "Citace",
          },
          content: [],
        },
      ],
    });
    const session = createCanonicalSession(destination).unwrap();
    let state = EditorState.create({ schema, doc: session.projection.doc });
    const before = session.document;
    const beforeSelection = state.selection.toJSON();

    const slice = new Slice(
      Fragment.fromArray([
        schema.node(
          "paragraph",
          { styleId: "MsoHeading1", alignment: "left" },
          schema.text("Plain First"),
        ),
        schema.node(
          "paragraph",
          { styleId: "MsoHeading2" },
          schema.text("Plain Middle"),
        ),
        schema.node(
          "paragraph",
          { styleId: "MsoQuote", alignment: "right" },
          schema.text("Plain Last"),
        ),
      ]),
      1,
      1,
    );

    const commit = prepareCanonicalPaste({
      session,
      state,
      slice,
      plain: true,
    }).unwrap();
    state = publishCanonicalProjection({ session, state, commit }).unwrap()
      .state;

    const pasted = modelParagraphs(readModel(session.document));
    expect(pasted.map(paragraphLogicalText)).toEqual([
      "Plain First",
      "Plain Middle",
      "Plain Last",
    ]);
    expect(pasted.at(0)?.formatting).toEqual({
      alignment: "center",
      spaceBefore: 480,
      styleId: "Citace",
    });
    expect(pasted.at(1)?.formatting).toBeUndefined();
    expect(pasted.at(2)?.formatting).toEqual({
      alignment: "center",
      spaceBefore: 480,
      styleId: "Citace",
    });

    state = publishCanonicalProjection({
      session,
      state,
      commit: session.prepareUndo(state).unwrap(),
    }).unwrap().state;
    assertExactModel(session.document, before);
    expect(state.selection.toJSON()).toEqual(beforeSelection);
  });

  test("nonempty target paragraph control keeps destination paragraph formatting on open edges", () => {
    const destination = makeDestination({
      paragraphs: [
        {
          type: "paragraph",
          paraId: "44444444",
          formatting: {
            alignment: "center",
            spaceBefore: 480,
            styleId: "Citace",
          },
          content: [
            { type: "run", content: [{ type: "text", text: "Hello world" }] },
          ],
        },
      ],
    });
    const session = createCanonicalSession(destination).unwrap();
    let state = EditorState.create({ schema, doc: session.projection.doc });
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 7, 7)),
    );
    const before = session.document;
    const beforeSelection = state.selection.toJSON();

    const slice = new Slice(
      Fragment.fromArray([
        schema.node(
          "paragraph",
          { styleId: "MsoHeading1", alignment: "left" },
          schema.text("First"),
        ),
        schema.node(
          "paragraph",
          { styleId: "MsoQuote", alignment: "right" },
          schema.text("Last"),
        ),
      ]),
      1,
      1,
    );

    const commit = prepareCanonicalPaste({ session, state, slice }).unwrap();
    state = publishCanonicalProjection({ session, state, commit }).unwrap()
      .state;

    const pasted = modelParagraphs(readModel(session.document));
    expect(pasted.map(paragraphLogicalText)).toEqual([
      "Hello First",
      "Lastworld",
    ]);
    expect(pasted.at(0)?.formatting).toEqual({
      alignment: "center",
      spaceBefore: 480,
      styleId: "Citace",
    });
    expect(pasted.at(1)?.formatting).toEqual({
      alignment: "center",
      spaceBefore: 480,
      styleId: "Citace",
    });

    state = publishCanonicalProjection({
      session,
      state,
      commit: session.prepareUndo(state).unwrap(),
    }).unwrap().state;
    assertExactModel(session.document, before);
    expect(state.selection.toJSON()).toEqual(beforeSelection);
  });
});
