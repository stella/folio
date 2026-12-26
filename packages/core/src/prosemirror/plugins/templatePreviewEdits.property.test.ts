import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState } from "prosemirror-state";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { CANONICAL_PROJECTION_META } from "../../internal/canonicalProjectionMeta";
import { schema } from "../schema";
import {
  createTemplatePreviewValuesPlugin,
  templatePreviewValuesKey,
} from "./templatePreviewValues";

const PREVIEW = {
  mode: "plain",
  values: { client: "Alpha", town: "Beta" },
  conditions: { shown: false },
} as const;

const PIECES = [
  "text",
  "{{client}}",
  "{{town}}",
  "{% if shown %}",
  "{% endif %}",
  " ",
] as const;
const textArb = fc
  .array(fc.constantFrom(...PIECES), { maxLength: 4 })
  .map((pieces) => pieces.join(""));

const documentOf = (texts: readonly string[]) =>
  schema.node(
    "doc",
    null,
    texts.map((text) =>
      schema.node("paragraph", null, text === "" ? [] : [schema.text(text)]),
    ),
  );

const shownIn = (state: EditorState) => {
  const plugin = templatePreviewValuesKey.getState(state);
  return {
    entries: plugin?.entries,
    hidden: plugin?.hidden,
    decorations: plugin?.decorationSet
      .find()
      .map(({ from, to }) => [from, to])
      .toSorted(([from = 0, to = 0], [other = 0, otherTo = 0]) =>
        from === other ? to - otherTo : from - other,
      ),
  };
};

test(
  "an edited document shows the preview a document opened with that text shows",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(textArb, { minLength: 1, maxLength: 4 }),
        fc.array(
          fc.record({
            block: fc.nat(4),
            at: fc.nat(30),
            removed: fc.nat(4),
            text: fc.constantFrom("", "x", "}}", ...PIECES),
          }),
          { minLength: 1, maxLength: 4 },
        ),
        fc.boolean(),
        (texts, edits, isCommitted) => {
          const plugins = [createTemplatePreviewValuesPlugin()];
          const show = (state: EditorState) =>
            state.apply(
              state.tr.setMeta(templatePreviewValuesKey, { preview: PREVIEW }),
            );
          let current = [...texts];
          let state = show(
            EditorState.create({ doc: documentOf(current), plugins }),
          );
          for (const { block, at, removed, text } of edits) {
            const index = block % current.length;
            const old = current[index] ?? "";
            const from = Math.min(at, old.length);
            const next = old.slice(0, from) + text + old.slice(from + removed);
            current = current.with(index, next);
            const { tr } = state;
            if (isCommitted) {
              // A commit puts the whole block anew.
              let start = 0;
              for (let before = 0; before < index; before += 1)
                start += state.doc.child(before).nodeSize;
              tr.replaceWith(
                start,
                start + state.doc.child(index).nodeSize,
                documentOf([next]).child(0),
              ).setMeta(CANONICAL_PROJECTION_META, {});
            } else {
              tr.replaceWith(
                0,
                tr.doc.content.size,
                documentOf(current).content,
              );
            }
            state = state.apply(tr);
            const opened = show(
              EditorState.create({ doc: documentOf(current), plugins }),
            );
            expect(shownIn(state)).toEqual(shownIn(opened));
          }
        },
      ),
      { id: "template-preview-after-edits", numRuns: 300 },
    );
  },
  propertyTestTimeout(20_000),
);

test("a marker replaced in one step by another spelling of it keeps its value", () => {
  const plugins = [createTemplatePreviewValuesPlugin()];
  const show = (state: EditorState) =>
    state.apply(
      state.tr.setMeta(templatePreviewValuesKey, { preview: PREVIEW }),
    );
  for (const [marker, spelling] of [
    ["{{client}}", "{{ client }}"],
    ["{{ client }}", "{{client}}"],
  ] as const) {
    const opened = show(
      EditorState.create({ doc: documentOf([`To ${marker}.`]), plugins }),
    );
    const from = 1 + "To ".length;
    const edited = opened.apply(
      opened.tr.replaceWith(from, from + marker.length, schema.text(spelling)),
    );
    expect(shownIn(edited)).toEqual(
      shownIn(
        show(
          EditorState.create({ doc: documentOf([`To ${spelling}.`]), plugins }),
        ),
      ),
    );
  }
});
