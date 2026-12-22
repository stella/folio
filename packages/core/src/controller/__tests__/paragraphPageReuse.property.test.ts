import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";

import { propertyConfig } from "../../../../../test/property-testing";
import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { proseDocToBlocks } from "../../prosemirror/conversion/fromProseDoc";
import { schema } from "../../prosemirror/schema";
import { createEmptyDocument } from "../../utils/createDocument";
import { createFreshRenderRig } from "./freshRenderHarness";

const records = {
  PAGE: () =>
    schema.node("field", {
      fieldType: "PAGE",
      instruction: " PAGE ",
      displayText: "1",
      fieldKind: "simple",
    }),
  float: () =>
    schema.node("image", {
      src: "data:image/png;base64,AAAA",
      width: 32,
      height: 32,
      wrapType: "square",
      displayMode: "float",
      position: {
        horizontal: { relativeTo: "margin", align: "left" },
        vertical: { relativeTo: "paragraph", posOffset: 0 },
      },
    }),
  footnote: () =>
    schema.text("21", [
      schema.mark("footnoteRef", {
        occurrenceId: "fixture-note",
        id: "21",
        noteType: "footnote",
      }),
    ]),
};
type Kind = keyof typeof records;
function fixture(kind: Kind, page: number) {
  const document = createEmptyDocument();
  if (kind === "footnote")
    document.package.footnotes = [
      {
        type: "footnote",
        id: 21,
        noteType: "normal",
        content: proseDocToBlocks(
          schema.node("doc", null, [
            schema.node("paragraph", null, schema.text("Note")),
          ]),
          [],
        ),
      },
    ];
  const initialDoc = schema.node(
    "doc",
    null,
    Array.from({ length: 18 }, (_, index) =>
      schema.node(
        "paragraph",
        { pageBreakBefore: index > 0 && index % 3 === 0 },
        [
          schema.text("Clause " + index),
          ...(index === page * 3 + 1 ? [records[kind]()] : []),
        ],
      ),
    ),
  );
  const create = (doc: typeof initialDoc) =>
    createFreshRenderRig({
      initialDoc: doc,
      leadingFrame: true,
      ext: null,
      extraDeps: () => ({ document }),
    });
  const rig = create(initialDoc);
  const read = () => rig.committedArtifacts() ?? panic("Missing layout");
  expect(read().layout.pages.length).toBe(6);
  const record = read().blocks.at(page * 3 + 1);
  if (record?.kind !== "paragraph") return panic("Expected paragraph");
  if (kind === "footnote") {
    expect(read().layout.pages.at(page)?.footnoteIds).toEqual([21]);
    expect(
      record.runs.some(
        (run) =>
          run.kind === "text" && run.footnoteRefId === 21 && run.text === "1",
      ),
    ).toBe(true);
  } else if (kind === "float") {
    expect(
      record.runs.some(
        (run) => run.kind === "image" && run.displayMode === "float",
      ),
    ).toBe(true);
  } else {
    expect(
      record.runs.some(
        (run) => run.kind === "field" && run.fieldType === "PAGE",
      ),
    ).toBe(true);
  }
  return (index: number, action: "type" | "remove" | "move" = "type") => {
    const prior = rig.pagination?.pages.at(0);
    rig.edit(({ doc, tr }) => {
      let at = 1;
      for (let i = 0; i < index; i++) at += doc.child(i).nodeSize;
      const end = at + doc.child(index).content.size;
      if (action === "remove")
        return tr.delete(end - (kind === "footnote" ? 2 : 1), end);
      return tr.insertText(
        action === "move" ? "wide ".repeat(1200) : "x",
        at + 2,
      );
    });
    rig.settle();
    const actual = read();
    if (action === "move") {
      const moved = actual.layout.pages.findIndex((p) =>
        p.fragments.some((f) => f.blockId === record.id),
      );
      expect(moved).toBeGreaterThan(page);
    }
    expect(rig.committed()).toEqual(rig.fresh());
    const fresh =
      create(rig.state.doc).committedArtifacts() ??
      panic("Missing cold layout");
    expect(actual.layout).toEqual(fresh.layout);
    expect(actual.measures).toEqual(fresh.measures);
    expect(actual.blocks).toEqual(fresh.blocks);
    return prior !== undefined && rig.pagination?.pages.at(0) === prior;
  };
}

test.each(["PAGE", "float", "footnote"] as const)(
  "%s dependencies bound placement reuse",
  (kind) => {
    withFakeTextMeasure(() => {
      const edit = fixture(kind, 3);
      expect(edit(4)).toBe(true);
      expect(edit(13)).toBe(true);
      expect(edit(9)).toBe(false);
      expect(edit(10)).toBe(false);
      expect(edit(10, "remove")).toBe(false);
      expect(fixture(kind, 3)(9, "move")).toBe(false);
    });
  },
);
test("a chain of edits always matches cold placement", () => {
  withFakeTextMeasure(() => {
    fc.assert(
      fc.property(
        fc.constantFrom("PAGE", "float", "footnote"),
        fc.integer({ min: 1, max: 5 }),
        fc.array(fc.integer({ min: 1, max: 5 }), {
          minLength: 2,
          maxLength: 6,
        }),
        (kind, page, chain) => {
          const edit = fixture(kind, page);
          for (const target of chain)
            expect(edit(target * 3 + 1)).toBe(target !== page);
        },
      ),
      propertyConfig({ numRuns: 40 }),
    );
  });
});
