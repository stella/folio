/**
 * Fresh-render equivalence: after any sequence of edits, document loads,
 * paused and resumed frames, geometry and zoom changes and re-renders, no pass
 * lays out a state the editor no longer holds, and the settled layout paints
 * the same lines as a from-scratch layout of the same inputs.
 *
 * The mutant checks prove each oracle catches #1142 (a pass laying out the
 * state an edit scheduled after `loadDocument` replaced it) on generated
 * sequences, so neither oracle is vacuous.
 */

import { describe, expect, setDefaultTimeout, spyOn, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
  runDetails,
} from "../../../../../test/property-testing";
import * as topLevelConversion from "../../layout-bridge/convert/topLevelConversion";
import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import {
  getLineBreakProvider,
  setLineBreakProvider,
} from "../../layout-engine/measure/lineBreakProvider";
import * as listMarkerMod from "../../prosemirror/listMarker";
import { schema } from "../../prosemirror/schema";
import { createEmptyDocument } from "../../utils/createDocument";
import {
  baseFreshRenderEventKinds,
  createFreshRenderRig,
  FRESH_RENDER_MUTANT,
  freshRenderScenarioArbitrary,
  type FreshRenderVerdict,
  runFreshRenderScenario,
} from "./freshRenderHarness";

setDefaultTimeout(propertyTestTimeout(120_000));

const scenarios = freshRenderScenarioArbitrary(
  baseFreshRenderEventKinds<null>(),
);

const noStaleCommit = (verdict: FreshRenderVerdict): boolean =>
  verdict.staleCommits.length === 0;

const committedIsFresh = (verdict: FreshRenderVerdict): boolean =>
  JSON.stringify(verdict.committed) === JSON.stringify(verdict.fresh);

describe("fresh-render equivalence", () => {
  test.each(["grid", "breaks"] as const)(
    "a changed %s input remeasures untouched text",
    (input) => {
      withFakeTextMeasure(() => {
        const document = createEmptyDocument();
        const grid = { type: "lines" as const, linePitch: 360 };
        const properties = { docGrid: { ...grid } };
        document.package.document.sections = [{ content: [], properties }];
        const doc = schema.node("doc", null, [
          schema.node("paragraph", null, schema.text("Edited")),
          schema.node(
            "paragraph",
            null,
            schema.text("Independent clauses ".repeat(20)),
          ),
        ]);
        const create = (initialDoc: typeof doc) =>
          createFreshRenderRig({
            initialDoc,
            leadingFrame: true,
            ext: null,
            extraDeps: () => ({ document }),
          });
        const rig = create(doc);
        const original = rig.committedArtifacts()?.measures.at(1);
        const provider = getLineBreakProvider();
        try {
          if (input === "grid") {
            properties.docGrid = { ...grid, linePitch: 900 };
          } else {
            setLineBreakProvider({
              ...provider,
              findBreaks: (text) => provider.findGraphemeBreaks(text),
            });
          }
          rig.edit(({ tr }) => tr.insertText("x", 2));
          rig.settle();
          const fresh = create(rig.state.doc).committedArtifacts();
          expect(fresh?.measures.at(1)).not.toEqual(original);
          expect(rig.committedArtifacts()?.measures).toEqual(fresh?.measures);
          expect(rig.committedArtifacts()?.layout).toEqual(fresh?.layout);
        } finally {
          if (input === "breaks") setLineBreakProvider(provider);
        }
      });
    },
  );

  test("a load changing font alternates and one paragraph matches a cold measure", async () => {
    const fontFamily = schema.marks["fontFamily"]?.create({
      ascii: "Brand Face",
      hAnsi: "Brand Face",
    });
    if (!fontFamily) {
      throw new Error("Expected fontFamily mark in schema");
    }
    const paragraphs = [
      "First paragraph has enough words to wrap across several lines repeatedly",
      "Middle paragraph is edited after the replacement document loads",
      "Last paragraph also has enough words to wrap across several lines repeatedly",
    ];
    const makeDoc = () =>
      schema.node(
        "doc",
        null,
        paragraphs.map((text) =>
          schema.node("paragraph", null, [schema.text(text, [fontFamily])]),
        ),
      );
    const makeDocument = (altName: string) => {
      const document = createEmptyDocument();
      document.package.fontTable = { fonts: [{ name: "Brand Face", altName }] };
      return document;
    };

    await withFakeTextMeasure(
      async () => {
        await fc.assert(
          fc.property(fc.constantFrom("Cambria", "Calibri"), (newAlternate) => {
            const rig = createFreshRenderRig({
              initialDoc: makeDoc(),
              leadingFrame: false,
              ext: null,
            });
            const beforeAlternate = rig.committed();
            rig.setInputs({ document: makeDocument("Arial") });
            expect(rig.committed()).not.toEqual(beforeAlternate);
            rig.loadDocument(makeDoc(), {
              layout: "next-render",
              document: makeDocument(newAlternate),
            });
            rig.edit((state) =>
              state.tr.insertText(
                " revised",
                state.doc.child(0).nodeSize + 1 + 6,
              ),
            );
            rig.tick(100);
            expect(rig.staleCommits).toEqual([]);
            expect(rig.committed()).toEqual(rig.fresh());
          }),
          propertyConfig({ numRuns: 20, seed: 1148 }),
        );
      },
      {
        charWidth: (_char, font) => {
          if (font.includes("Cambria")) {
            return 18;
          }
          if (font.includes("Calibri")) {
            return 12;
          }
          return font.includes("Arial") ? 9 : 6;
        },
      },
    );
  });

  test("no pass lays out a replaced state, and the settled layout equals a fresh one", async () => {
    await withFakeTextMeasure(async () => {
      await fc.assert(
        fc.property(scenarios, (scenario) => {
          const verdict = runFreshRenderScenario({ scenario, ext: null });
          expect(verdict.staleCommits).toEqual([]);
          expect(verdict.committed).toEqual(verdict.fresh);
        }),
        propertyConfig({ numRuns: 300 }),
      );
    });
  });

  describe("oracle self-check against the #1142 mutant", () => {
    const mutantIsCaught = async (
      oracle: (verdict: FreshRenderVerdict) => boolean,
    ): Promise<boolean> => {
      let caught = false;
      await withFakeTextMeasure(async () => {
        const result = await runDetails(
          fc.property(scenarios, (scenario) =>
            oracle(
              runFreshRenderScenario({
                scenario,
                ext: null,
                mutant: FRESH_RENDER_MUTANT.scheduledState,
              }),
            ),
          ),
          propertyConfig({ numRuns: 400, seed: 1142 }),
        );
        caught = result.failed;
      });
      return caught;
    };

    test("the stale-commit oracle catches it", async () => {
      expect(await mutantIsCaught(noStaleCommit)).toBe(true);
    });

    test("the fresh-layout oracle catches it", async () => {
      expect(await mutantIsCaught(committedIsFresh)).toBe(true);
    });
  });

  describe("structural edits on rich documents (tables, numbered clauses, fields, footnotes, floats)", () => {
    const makeRichDoc = () => {
      const p = (text: string, attrs?: Record<string, unknown>) =>
        schema.node(
          "paragraph",
          attrs ?? null,
          text ? schema.text(text) : undefined,
        );
      const num = (text: string) =>
        p(text, {
          numPr: { kind: "reference", numId: 1, ilvl: 0 },
          listMarkerTemplate: "%1.",
          listLevelNumFmts: ["decimal"],
          listLevelStarts: [1],
        });
      const styleNum = (text: string) =>
        p(text, {
          numPrFromStyle: { kind: "reference", numId: 1, ilvl: 0 },
          listMarkerTemplate: "%1.",
          listLevelNumFmts: ["decimal"],
          listLevelStarts: [1],
        });
      const percentLabel = (text: string) =>
        p(text, {
          listMarker: "%1.",
          listMarkerTemplate: "%1.",
          listLevelNumFmts: ["decimal"],
        });
      const fieldNode = schema.nodes["field"]?.create({
        fieldType: "PAGE",
        instruction: " PAGE ",
        displayText: "1",
      });
      const refFieldNode = schema.nodes["field"]?.create({
        fieldType: "REF",
        instruction: " REF _RefClause1 \\r \\h ",
        displayText: "1.",
      });
      const fnMark = schema.marks["footnoteRef"]?.create({
        id: 1,
        occurrenceId: "fn-1",
      });
      const floatImg = schema.nodes["image"]?.create({
        src: "data:image/png;base64,iVBORw0KGgo=",
        width: 48,
        height: 48,
        wrapType: "square",
        displayMode: "float",
        cssFloat: "left",
      });
      const table = schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [p("Cell alpha")]),
          schema.node("tableCell", null, [percentLabel("Cell percent label")]),
        ]),
      ]);
      const pWithExtras = schema.node("paragraph", null, [
        schema.text("Clause with field "),
        ...(fieldNode ? [fieldNode] : []),
        ...(refFieldNode ? [refFieldNode] : []),
        ...(fnMark ? [schema.text("1", [fnMark])] : []),
        ...(floatImg ? [floatImg] : []),
        schema.text(" trailing text"),
      ]);
      return schema.node("doc", null, [
        p(
          "Opening paragraph with enough words to wrap across multiple lines easily",
        ),
        num("First numbered clause"),
        table,
        percentLabel("Percent label without numPr"),
        styleNum("Style numbered clause"),
        pWithExtras,
        p("Closing paragraph body"),
      ]);
    };

    const makeRichDocumentModel = () => {
      const document = createEmptyDocument();
      document.package.footnotes = [
        {
          type: "footnote",
          id: 1,
          content: [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "Note body" }] },
              ],
            },
          ],
        },
      ];
      return document;
    };

    type RichEditOp =
      | { kind: "lineChange"; delta: "add" | "remove" }
      | { kind: "cellEdit"; text: string }
      | { kind: "enterPara" }
      | { kind: "enterNumbered" }
      | { kind: "joinParas" }
      | { kind: "undo" }
      | { kind: "redo" };

    const richOpArb: fc.Arbitrary<RichEditOp> = fc.oneof(
      fc.constantFrom("add", "remove").map((delta) => ({
        kind: "lineChange" as const,
        delta,
      })),
      fc.constantFrom("X", " more words").map((text) => ({
        kind: "cellEdit" as const,
        text,
      })),
      fc.constant({ kind: "enterPara" as const }),
      fc.constant({ kind: "enterNumbered" as const }),
      fc.constant({ kind: "joinParas" as const }),
      fc.constant({ kind: "undo" as const }),
      fc.constant({ kind: "redo" as const }),
    );

    const runRichOps = (ops: readonly RichEditOp[]) => {
      const document = makeRichDocumentModel();
      const rig = createFreshRenderRig({
        initialDoc: makeRichDoc(),
        leadingFrame: true,
        ext: null,
        extraDeps: () => ({ document }),
      });
      const undoStack: (typeof rig.state.doc)[] = [];
      const redoStack: (typeof rig.state.doc)[] = [];
      for (const op of ops) {
        if (op.kind === "undo") {
          const prev = undoStack.pop();
          if (prev) {
            redoStack.push(rig.state.doc);
            rig.edit((state) =>
              state.tr.replaceWith(0, state.doc.content.size, prev.content),
            );
            rig.settle();
          }
          continue;
        }
        if (op.kind === "redo") {
          const next = redoStack.pop();
          if (next) {
            undoStack.push(rig.state.doc);
            rig.edit((state) =>
              state.tr.replaceWith(0, state.doc.content.size, next.content),
            );
            rig.settle();
          }
          continue;
        }
        undoStack.push(rig.state.doc);
        redoStack.length = 0;
        rig.edit((state) => {
          const { doc, tr } = state;
          if (op.kind === "lineChange") {
            const first = doc.child(0);
            if (op.delta === "add") {
              return tr.insertText(
                " wrapped words ".repeat(6),
                1 + first.content.size,
              );
            }
            if (first.content.size > 12) {
              return tr.delete(
                1 + first.content.size - 10,
                1 + first.content.size,
              );
            }
            return tr.insertText("a", 2);
          }
          if (op.kind === "cellEdit") {
            let cellParaPos: number | undefined;
            doc.descendants((node, pos) => {
              if (cellParaPos === undefined && node.type.name === "tableCell") {
                cellParaPos = pos + 2;
                return false;
              }
              return cellParaPos === undefined;
            });
            return cellParaPos !== undefined
              ? tr.insertText(op.text, cellParaPos)
              : tr;
          }
          if (op.kind === "enterPara") {
            const first = doc.child(0);
            const splitPos = 1 + Math.min(8, first.content.size);
            return tr.split(splitPos);
          }
          if (op.kind === "enterNumbered") {
            let numPos: number | undefined;
            doc.forEach((node, offset) => {
              if (
                numPos === undefined &&
                node.type.name === "paragraph" &&
                node.attrs["numPr"] != null
              ) {
                numPos = offset + 1 + Math.min(5, node.content.size);
              }
            });
            return numPos !== undefined ? tr.split(numPos) : tr;
          }
          // joinParas: join first two adjacent paragraphs if present
          let joinAt: number | undefined;
          let prevEnd = 0;
          let prevWasPara = false;
          doc.forEach((node, offset) => {
            if (
              joinAt === undefined &&
              prevWasPara &&
              node.type.name === "paragraph"
            ) {
              joinAt = prevEnd;
            }
            prevWasPara = node.type.name === "paragraph";
            prevEnd = offset + node.nodeSize;
          });
          return joinAt !== undefined &&
            tr.doc.resolve(joinAt).parentOffset === 0
            ? tr.join(joinAt)
            : tr;
        });
        rig.settle();
      }
      return { committed: rig.committed(), fresh: rig.fresh() };
    };

    test("Enter, join, cell edits and line changes match a fresh layout", async () => {
      await withFakeTextMeasure(async () => {
        await fc.assert(
          fc.property(
            fc.array(richOpArb, { minLength: 1, maxLength: 6 }),
            (ops) => {
              const { committed, fresh } = runRichOps(ops);
              expect(committed).toEqual(fresh);
            },
          ),
          propertyConfig({ numRuns: 40, seed: 2026 }),
        );
      });
    });

    test("mutant check: skipping list-counter checkpoint comparison fails the fresh-render oracle", async () => {
      const spy = spyOn(topLevelConversion, "sameCheckpoint").mockReturnValue(
        true,
      );
      try {
        let caught = false;
        await withFakeTextMeasure(async () => {
          const result = await runDetails(
            fc.property(
              fc.constant<readonly RichEditOp[]>([{ kind: "enterNumbered" }]),
              (ops) => {
                const { committed, fresh } = runRichOps(ops);
                return JSON.stringify(committed) === JSON.stringify(fresh);
              },
            ),
            propertyConfig({ numRuns: 1, seed: 2026 }),
          );
          caught = result.failed;
        });
        expect(caught).toBe(true);
      } finally {
        spy.mockRestore();
      }
    });

    test("mutant check: removing fix 2 (% label without numPr treated as list-independent) fails the fresh-render oracle", async () => {
      const spy = spyOn(
        listMarkerMod,
        "listMarkerMayTouchCounters",
      ).mockImplementation(
        (attrs) =>
          attrs.numPr != null ||
          attrs.numPrFromStyle != null ||
          attrs._propertyChanges != null,
      );
      try {
        let caught = false;
        await withFakeTextMeasure(async () => {
          const result = await runDetails(
            fc.property(
              fc.constant<readonly RichEditOp[]>([{ kind: "enterNumbered" }]),
              (ops) => {
                const { committed, fresh } = runRichOps(ops);
                return JSON.stringify(committed) === JSON.stringify(fresh);
              },
            ),
            propertyConfig({ numRuns: 1, seed: 2026 }),
          );
          caught = result.failed;
        });
        expect(caught).toBe(true);
      } finally {
        spy.mockRestore();
      }
    });
  });
});
