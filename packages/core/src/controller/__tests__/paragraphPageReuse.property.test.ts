import { panic } from "better-result";
import { expect, setDefaultTimeout, spyOn, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import * as placement from "../../layout-engine/layoutResolvedDocument";
import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import * as measurement from "../../layout-engine/measure/measureBlocks";
import { proseDocToBlocks } from "../../prosemirror/conversion/fromProseDoc";
import { schema } from "../../prosemirror/schema";
import { createEmptyDocument } from "../../utils/createDocument";
import { createFreshRenderRig } from "./freshRenderHarness";

setDefaultTimeout(propertyTestTimeout(30000));

const records = {
  PAGE: (page: number) =>
    schema.node("field", {
      fieldType: "PAGE",
      instruction: " PAGE ",
      displayText: String(page + 1),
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
function fixture(
  kind: Kind,
  page: number,
  mode: "ordinary" | "fallback" | "continued" = "ordinary",
) {
  const document = createEmptyDocument();
  if (kind === "footnote")
    document.package.footnotes = [
      {
        type: "footnote",
        id: 21,
        noteType: "normal",
        content: proseDocToBlocks(
          schema.node("doc", null, [
            schema.node(
              "paragraph",
              null,
              schema.text(mode === "continued" ? "Note ".repeat(950) : "Note"),
            ),
          ]),
          [],
        ),
      },
    ];
  const initialDoc = schema.node(
    "doc",
    null,
    Array.from({ length: 18 }, (_, index) =>
      index === 2
        ? schema.node("table", null, [
            schema.node("tableRow", null, [
              schema.node("tableCell", null, [
                schema.node("paragraph", null, schema.text("Cell")),
              ]),
            ]),
          ])
        : schema.node(
            "paragraph",
            { pageBreakBefore: index > 0 && index % 3 === 0 },
            [
              schema.text("Clause " + index),
              ...(index === page * 3 + 1
                ? [records[kind](mode === "fallback" ? 0 : page)]
                : []),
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
  if (mode === "continued")
    expect(
      read().layout.pages.filter((p) => p.footnoteWindows?.length).length,
    ).toBeGreaterThanOrEqual(2);
  else expect(read().layout.pages.length).toBe(6);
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
  let previous = initialDoc;
  return (
    index: number,
    action:
      "type" | "delete" | "undo" | "remove" | "add" | "wrap" | "move" = "type",
    expectedMeasure?: "single" | "full",
  ) => {
    const prior = rig.state.doc;
    const before = read().measures[index];
    const calls = spyOn(placement, "layoutResolvedDocument");
    const body = spyOn(measurement, "measureBlocks");
    const single = spyOn(measurement, "measureSingleBlockWithoutFloatingZones");
    let count;
    try {
      rig.edit(({ doc, tr }) => {
        let at = 1;
        for (let i = 0; i < index; i++) at += doc.child(i).nodeSize;
        const end = at + doc.child(index).content.size;
        if (action === "undo")
          return tr.replaceWith(0, doc.content.size, previous.content);
        if (action === "delete") return tr.delete(at + 1, at + 2);
        if (action === "add") return tr.insert(end, records[kind](page));
        if (action === "remove")
          return tr.delete(end - (kind === "footnote" ? 2 : 1), end);
        return tr.insertText(
          action === "move"
            ? "wide ".repeat(1200)
            : "x".repeat(action === "wrap" ? 80 : 1),
          at + 2,
        );
      });
      rig.settle();
      count = calls.mock.calls.length;
      if (expectedMeasure) {
        const passes = body.mock.calls.filter(
          ([blocks]) => blocks.length === prior.childCount,
        );
        if (expectedMeasure === "single") {
          expect(passes).toHaveLength(0);
          expect(single.mock.calls.map(([args]) => args.blockIndex)).toEqual([
            index,
          ]);
        } else expect(passes.length).toBeGreaterThan(0);
      }
    } finally {
      single.mockRestore();
      body.mockRestore();
      calls.mockRestore();
    }
    previous = prior;
    const actual = read();
    if (expectedMeasure === "single" && action === "wrap") {
      const after = actual.measures[index];
      if (before?.kind !== "paragraph" || after?.kind !== "paragraph")
        return panic("Expected paragraph");
      expect(after.lines.length).toBeGreaterThan(before.lines.length);
    }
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
    return count;
  };
}

test("untouched controls shift as a group, but edits at either inner edge place afresh", () => {
  withFakeTextMeasure(() => {
    const para = (text: string) =>
      schema.node("paragraph", null, schema.text(text));
    const control = schema.node("blockSdt", { sdtType: "richText" }, [
      schema.node("blockSdt", { sdtType: "richText" }, [para("inside")]),
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [para("cell")]),
        ]),
      ]),
    ]);
    const doc = schema.node("doc", null, [
      para("before"),
      control,
      para("after"),
    ]);
    const start = doc.child(0).nodeSize;
    for (const pos of [
      3,
      start + 3,
      start + 6,
      start + 9,
      start + control.nodeSize + 2,
    ]) {
      const create = (initialDoc: typeof doc) =>
        createFreshRenderRig({ initialDoc, leadingFrame: true, ext: null });
      const rig = create(doc);
      const original = rig.pagination;
      const snapshot = structuredClone(original);
      const calls = spyOn(placement, "layoutResolvedDocument");
      try {
        rig.edit(({ tr }) => tr.insertText("x", pos));
        rig.settle();
        expect(calls.mock.calls.length === 0).toBe(
          pos < start || pos > start + control.nodeSize,
        );
      } finally {
        calls.mockRestore();
      }
      expect(original).toEqual(snapshot);
      expect(rig.committedArtifacts()).toEqual(
        create(rig.state.doc).committedArtifacts(),
      );
    }
  });
});

test.each(["PAGE", "float", "footnote"] as const)(
  "%s dependencies bound placement reuse",
  (kind) => {
    withFakeTextMeasure(() => {
      const edit = fixture(kind, 3);
      expect(edit(4, "type", "single")).toBe(0);
      expect(edit(4, "wrap", "single")).toBeGreaterThan(0);
      edit(4, "undo", "single");
      expect(edit(13)).toBe(0);
      edit(9, "type", kind === "float" ? "full" : "single");
      expect(edit(10)).toBeGreaterThan(0);
      expect(edit(10, "remove")).toBeGreaterThan(0);
      expect(fixture(kind, 3)(9, "move")).toBeGreaterThan(0);
    });
  },
);
test("unchanged field and continuation passes reuse each placement", () => {
  withFakeTextMeasure(() => {
    const field = fixture("PAGE", 3, "fallback");
    expect(field(4)).toBe(0);
    const note = fixture("footnote", 3, "continued");
    expect(note(4)).toBe(0);
  });
});
test("edits around fields, controls and a continued note agree with cold layout", async () => {
  await withFakeTextMeasure(async () => {
    const document = createEmptyDocument();
    const paragraph = (text: string) =>
      schema.node("paragraph", null, schema.text(text));
    document.package.footnotes = [
      {
        type: "footnote",
        id: 21,
        noteType: "normal",
        content: proseDocToBlocks(
          schema.node("doc", null, [paragraph("continued ".repeat(550))]),
          [],
        ),
      },
    ];
    const field = (fieldType: string, argument = "") =>
      schema.node("field", {
        fieldType,
        instruction: ` ${fieldType} ${argument} `,
        displayText: "999",
        fieldKind: "simple",
      });
    const record = (node: ReturnType<typeof field>) =>
      schema.node("paragraph", null, [
        schema.text("Before "),
        node,
        schema.text(" after"),
      ]);
    const blocks = [
      record(field("PAGEREF", "target")),
      record(field("NUMPAGES")),
      record(field("SEQ", "Figure")),
      schema.node("blockSdt", { sdtType: "richText" }, [
        paragraph("controlled"),
      ]),
      record(records.footnote()),
      schema.node("paragraph", { pageBreakBefore: true }, [
        schema.node("bookmarkBoundary", {
          type: "start",
          id: 7,
          name: "target",
        }),
        schema.text("target"),
        schema.node("bookmarkBoundary", { type: "end", id: 7 }),
      ]),
    ];
    const doc = schema.node("doc", null, [
      paragraph("plain"),
      ...blocks.flatMap((b) => [b, paragraph("plain")]),
    ]);
    const create = (initialDoc: typeof doc) =>
      createFreshRenderRig({
        initialDoc,
        leadingFrame: true,
        ext: null,
        extraDeps: () => ({ document }),
      });
    const initial = create(doc).committedArtifacts() ?? panic("No layout");
    expect(
      initial.layout.pages.filter((p) => p.footnoteWindows?.length).length,
    ).toBeGreaterThan(1);
    expect(
      initial.blocks.flatMap((b) =>
        b.kind === "paragraph"
          ? b.runs.flatMap((r) =>
              r.kind === "field" ? [r.instruction?.trim()] : [],
            )
          : [],
      ),
    ).toEqual(["PAGEREF target", "NUMPAGES", "SEQ Figure"]);
    await fc.assert(
      fc.property(
        fc.array(
          fc.tuple(
            fc.integer({ min: 0, max: 12 }),
            fc.constantFrom("x", "", "w ".repeat(130)),
          ),
          { minLength: 2, maxLength: 6 },
        ),
        (steps) => {
          const rig = create(doc);
          for (const [index, text] of steps) {
            rig.edit(({ doc: current, tr }) => {
              let start = 0;
              for (let i = 0; i < index; i++)
                start += current.child(i).nodeSize;
              const pos = start + (index === 7 || index === 11 ? 2 : 1);
              return text ? tr.insertText(text, pos) : tr.delete(pos, pos + 1);
            });
            rig.settle();
            expect(rig.committedArtifacts()).toEqual(
              create(rig.state.doc).committedArtifacts(),
            );
          }
        },
      ),
      propertyConfig({ numRuns: 16 }),
    );
  });
});
test("a chain of edits always matches cold placement", async () => {
  await withFakeTextMeasure(async () => {
    await fc.assert(
      fc.property(
        fc.constantFrom("PAGE", "float", "footnote"),
        fc.integer({ min: 1, max: 5 }),
        fc.array(fc.integer({ min: 1, max: 5 }), {
          minLength: 2,
          maxLength: 6,
        }),
        (kind, page, chain) => {
          const edit = fixture(kind, page);
          const anchor = page * 3 + 1;
          for (const target of chain) {
            edit(target * 3 + 1);
            edit(target * 3, "delete");
          }
          edit(anchor - 1, "wrap");
          edit(anchor - 1, "undo");
          edit(anchor + 1);
          edit(anchor, "remove");
          edit(anchor, "add");
          edit(anchor - 1, "move");
          edit(anchor + 1);
          edit(anchor + 1, "undo");
        },
      ),
      propertyConfig({ numRuns: 40 }),
    );
  });
});
