import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { layoutResolvedDocument } from "../layout-engine/layoutResolvedDocument";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import { schema } from "../prosemirror/schema";
import {
  canShiftPlacement,
  hasLocalText,
  localParagraphEdit,
  measureLocalParagraph,
  paginationKey,
  reuseParagraphPages as replay,
} from "./paragraphPagination";

function reuseParagraphPages(
  input: Parameters<typeof localParagraphEdit>[0] & {
    current: ReturnType<typeof paginate>;
    optionsKey: string;
  },
) {
  const edit = localParagraphEdit(input);
  return (
    edit &&
    replay({
      edit,
      measures: input.current.measures,
      optionsKey: input.optionsKey,
    })
  );
}

const options = {
  pageSize: { w: 240, h: 120 },
  margins: { top: 10, bottom: 10, left: 10, right: 10 },
};
const initial = () =>
  EditorState.create({
    doc: schema.node(
      "doc",
      null,
      ["one ".repeat(120), "two ".repeat(120), "three ".repeat(80)].map(
        (text) => schema.node("paragraph", null, schema.text(text)),
      ),
    ),
  });

function paginate(
  state: EditorState,
  boundary: "nextPage" | "continuous" | "none" = "nextPage",
) {
  const flow = toFlowBlocks(state.doc);
  if (boundary !== "none")
    flow.splice(1, 0, { kind: "sectionBreak", id: "boundary", type: boundary });
  const blocks = resolveEffectiveParagraphSpacingTree(flow);
  const measures = measureBlocks(blocks, 220, NO_FIELD_VALUES);
  const layout = layoutResolvedDocument(blocks, measures, options);
  const optionsKey =
    paginationKey(options) ?? panic("Expected plain body flow");
  return {
    blocks,
    measures,
    blockWidths: blocks.map(() => 220),
    pagination: { layout, optionsKey },
  };
}

describe("paragraph pagination", () => {
  test.each([
    "a floating table",
    "a float across a continuous section break",
  ] as const)("measurement keeps wrap from %s", (kind) => {
    withFakeTextMeasure(() => {
      const anchor =
        kind === "a floating table"
          ? schema.node(
              "table",
              { floating: { vertAnchor: "text", tblpY: 0 } },
              [
                schema.node("tableRow", null, [
                  schema.node("tableCell", null, [
                    schema.node("paragraph", null, schema.text("Cell")),
                  ]),
                ]),
              ],
            )
          : schema.node("paragraph", null, [
              schema.text("Anchor"),
              schema.node("image", {
                src: "data:image/png;base64,AAAA",
                width: 32,
                height: 48,
                wrapType: "square",
                displayMode: "float",
                position: {
                  horizontal: { relativeTo: "margin", align: "left" },
                  vertical: { relativeTo: "paragraph", posOffset: 0 },
                },
              }),
            ]);
      const state = EditorState.create({
        doc: schema.node("doc", null, [
          anchor,
          schema.node("paragraph", null, schema.text("Neighbour")),
        ]),
      });
      const from = anchor.nodeSize + 2;
      const edited = state.apply(state.tr.insertText("x", from));
      const boundary = kind === "a floating table" ? "none" : "continuous";
      const edit =
        localParagraphEdit({
          previous: paginate(state, boundary),
          current: paginate(edited, boundary),
          before: state.doc,
          after: edited.doc,
          dirtyRange: { from, to: from + 1 },
        }) ?? panic("Expected a text edit");
      expect(
        measureLocalParagraph(edit, () =>
          panic("Cannot measure without wrapping"),
        ),
      ).toBeUndefined();
    });
  });

  test("distinguishes anchored dependencies from ordinary paragraphs", () => {
    const [paragraph] = toFlowBlocks(initial().doc);
    if (paragraph?.kind !== "paragraph") return panic("Expected paragraph");
    expect(hasLocalText(paragraph)).toBe(true);
    expect(canShiftPlacement({ kind: "columnBreak", id: "unhandled" })).toBe(
      false,
    );
    for (const run of [
      { kind: "field", fieldType: "PAGE", fallback: "1" },
      {
        kind: "image",
        displayMode: "float",
        width: 40,
        height: 20,
        src: "image",
      },
      { kind: "text", text: "1", footnoteRefId: 1 },
    ] as const) {
      expect(hasLocalText({ ...paragraph, id: "later", runs: [run] })).toBe(
        false,
      );
    }
  });

  test("note geometry participates in the placement key", () => {
    const height = new Map([[21, 12]]);
    const inputs = { ...options, footnoteHeightById: height };
    const key = paginationKey(inputs);
    height.set(21, 24);
    expect(paginationKey(inputs)).not.toBe(key);
  });

  test("falls back when inserting text adds lines", () => {
    withFakeTextMeasure(
      () => {
        const state = initial();
        const text = "new line ".repeat(20);
        const edited = state.apply(state.tr.insertText(text, 4));
        const current = paginate(edited);
        expect(
          reuseParagraphPages({
            previous: paginate(state),
            current,
            before: state.doc,
            after: edited.doc,
            dirtyRange: { from: 4, to: 4 + text.length },
            optionsKey: current.pagination.optionsKey,
          }),
        ).toBeUndefined();
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("shifts every continuation and later section like fresh pagination", () => {
    withFakeTextMeasure(
      () => {
        const state = initial();
        const previous = paginate(state);
        const original = structuredClone(previous.pagination.layout);
        expect(original.pages.length).toBeGreaterThan(3);
        state.doc.forEach((node, offset) => {
          for (const at of [
            1,
            Math.floor(node.nodeSize / 2),
            node.nodeSize - 2,
          ]) {
            const from = offset + at;
            const edited = state.apply(state.tr.insertText("i", from));
            const current = paginate(edited);
            const input = {
              previous,
              current,
              before: state.doc,
              after: edited.doc,
              dirtyRange: { from, to: from + 1 },
              optionsKey: current.pagination.optionsKey,
            };
            expect(reuseParagraphPages(input)).toEqual(
              current.pagination.layout,
            );
            expect(
              reuseParagraphPages({
                ...input,
                previous: current,
                current: previous,
                before: edited.doc,
                after: state.doc,
                dirtyRange: { from, to: from },
              }),
            ).toEqual(original);
            expect(
              reuseParagraphPages({
                ...input,
                optionsKey: "different margins",
              }),
            ).toBeUndefined();
          }
        });
        expect(previous.pagination.layout).toEqual(original);
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("equal total height cannot hide a shifted line boundary", () => {
    withFakeTextMeasure(
      () => {
        const state = initial();
        const edited = state.apply(state.tr.insertText("i", 4));
        const previous = paginate(state);
        const current = paginate(edited);
        const input = {
          previous,
          current,
          before: state.doc,
          after: edited.doc,
          dirtyRange: { from: 4, to: 5 },
          optionsKey: current.pagination.optionsKey,
        };
        expect(reuseParagraphPages(input)).toBeDefined();
        const measure = current.measures.at(0);
        if (measure?.kind !== "paragraph") return panic("Expected paragraph");
        const [first, second] = measure.lines;
        if (!first || !second) return panic("Expected multiple lines");
        first.lineHeight += 1;
        second.lineHeight -= 1;
        expect(reuseParagraphPages(input)).toBeUndefined();
      },
      { charWidth: fixedCharWidth(5) },
    );
  });
});
