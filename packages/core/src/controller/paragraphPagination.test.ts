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
  dependentPages,
  paginationKey,
  placementScope,
  reuseParagraphPages,
} from "./paragraphPagination";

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

function paginate(state: EditorState) {
  const flow = toFlowBlocks(state.doc);
  flow.splice(1, 0, { kind: "sectionBreak", id: "boundary", type: "nextPage" });
  const blocks = resolveEffectiveParagraphSpacingTree(flow);
  const measures = measureBlocks(blocks, 220, NO_FIELD_VALUES);
  const layout = layoutResolvedDocument(blocks, measures, options);
  const optionsKey = paginationKey(options);
  return {
    blocks,
    measures,
    blockWidths: blocks.map(() => 220),
    pagination: {
      layout,
      optionsKey,
      measures,
      dependentPages:
        dependentPages(blocks, layout) ?? panic("Expected plain body flow"),
    },
  };
}

describe("paragraph pagination", () => {
  test("isolates page dependencies from ordinary paragraphs", () => {
    const [paragraph] = toFlowBlocks(initial().doc);
    if (paragraph?.kind !== "paragraph") return panic("Expected paragraph");
    expect(placementScope(paragraph)).toBe("local");
    expect(placementScope({ kind: "columnBreak", id: "unhandled" })).toBe(
      "unsupported",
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
      expect(placementScope({ ...paragraph, id: "later", runs: [run] })).toBe(
        "page",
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
