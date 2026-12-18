import { describe, expect, test } from "bun:test";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import { createNumberingMap } from "../../docx/numberingParser";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import { createListLabelCounter } from "../../prosemirror/listLabels";
import {
  advanceListMarker,
  advanceVisibleListMarker,
  cloneListCounterState,
  createListCounterState,
} from "../../prosemirror/listMarker";
import {
  paragraphNumberingAttr,
  paragraphNumberingFromAttrValue,
} from "../../prosemirror/numberingAttr";
import type { ParagraphAttrs } from "../../prosemirror/schema/nodes";
import type { Document, Paragraph } from "../../types/document";
import { toFlowBlocks } from "./toFlowBlocks";

function listParagraph(options: {
  numId: number;
  ilvl?: number;
  text: string;
  abstractNumId?: number;
  startOverride?: number;
  marker?: string;
  pPrMark?: Paragraph["pPrMark"];
}): Paragraph {
  const ilvl = options.ilvl ?? 0;
  return {
    type: "paragraph",
    formatting: {
      numPr: paragraphNumberingAttr(
        paragraphNumberingReference({ numId: options.numId, ilvl }),
      ),
    },
    content: [{ type: "run", content: [{ type: "text", text: options.text }] }],
    listRendering: {
      marker: options.marker ?? "(%1)",
      level: ilvl,
      numId: options.numId,
      isBullet: false,
      numFmt: "decimal",
      levelNumFmts: ["decimal"],
      ...(options.abstractNumId !== undefined
        ? { abstractNumId: options.abstractNumId }
        : {}),
      ...(options.startOverride !== undefined
        ? { startOverride: options.startOverride }
        : {}),
    },
    ...(options.pPrMark ? { pPrMark: options.pPrMark } : {}),
  };
}

const INS_MARK = {
  kind: "ins",
  info: { id: 1, author: "A", date: "2026-01-01T00:00:00Z" },
} as const;
const DEL_MARK = {
  kind: "del",
  info: { id: 2, author: "A", date: "2026-01-01T00:00:00Z" },
} as const;

function documentWith(content: Paragraph[]): Document {
  return { package: { document: { content } } };
}

function markersOf(blocks: ReturnType<typeof toFlowBlocks>): string[] {
  const out: string[] = [];
  for (const block of blocks) {
    if (block.kind === "paragraph" && block.attrs?.listMarker) {
      out.push(block.attrs.listMarker);
    }
  }
  return out;
}

describe("toFlowBlocks counter sharing by abstractNumId", () => {
  test("empty historical formatting never borrows current list membership", () => {
    for (const previousFormatting of [
      undefined,
      {},
      { numPrFromStyle: null },
    ]) {
      const streams = {
        final: createListCounterState(),
        original: createListCounterState(),
      };
      const changed = {
        numPr: paragraphNumberingAttr(
          paragraphNumberingReference({ numId: 7, ilvl: 0 }),
        ),
        listMarkerTemplate: "%1.",
        listNumFmt: "decimal",
        _propertyChanges: [
          {
            type: "paragraphPropertyChange",
            info: INS_MARK.info,
            ...(previousFormatting === undefined ? {} : { previousFormatting }),
          },
        ],
      } satisfies ParagraphAttrs;
      const projected = advanceVisibleListMarker(changed, streams);
      expect(projected.advances.map(({ marker }) => marker)).toEqual([
        "1.",
        null,
      ]);
      const deleted = advanceVisibleListMarker(
        { ...changed, _propertyChanges: null, pPrMark: DEL_MARK },
        streams,
      );
      expect(deleted.marker).toBe("1.");
      expect(streams.final.counters.get(7)?.at(0)).toBe(1);
      expect(streams.original.counters.get(7)?.at(0)).toBe(1);
    }
  });

  test("rejects levels outside the OOXML 0..8 boundary before growing counter state", () => {
    for (const ilvl of [-1, 9, 1_000_000, Number.POSITIVE_INFINITY]) {
      const state = createListCounterState();

      expect(
        advanceListMarker(
          {
            numPr: paragraphNumberingAttr(
              paragraphNumberingReference({ numId: 1, ilvl }),
            ),
            listMarker: "%1.",
          },
          state,
        ),
      ).toBeNull();
      expect(state.counters.size).toBe(0);
      expect(state.abstractCounters.size).toBe(0);
      expect(state.seenLevels.size).toBe(0);
    }
  });

  test("the instances of one abstractNum count as one list", () => {
    const doc = documentWith([
      listParagraph({ numId: 1, abstractNumId: 4, text: "a" }),
      listParagraph({ numId: 2, abstractNumId: 4, text: "b" }),
      listParagraph({ numId: 1, abstractNumId: 4, text: "c" }),
    ]);

    // An instance without a start override goes on where the list stands.
    expect(markersOf(toFlowBlocks(toProseDoc(doc), {}))).toEqual([
      "(1)",
      "(2)",
      "(3)",
    ]);
  });

  test("numId zero templates reuse the most recently advanced interleaved list", () => {
    const state = createListCounterState();

    expect(
      advanceListMarker(
        {
          numPr: paragraphNumberingAttr(
            paragraphNumberingReference({ numId: 1, ilvl: 0 }),
          ),
          listNumFmt: "decimal",
        },
        state,
      ),
    ).toBe("1.");
    expect(
      advanceListMarker(
        {
          numPr: paragraphNumberingAttr(
            paragraphNumberingReference({ numId: 2, ilvl: 0 }),
          ),
          listNumFmt: "decimal",
        },
        state,
      ),
    ).toBe("1.");
    expect(
      advanceListMarker(
        {
          numPr: paragraphNumberingAttr(
            paragraphNumberingReference({ numId: 1, ilvl: 0 }),
          ),
          listNumFmt: "decimal",
        },
        state,
      ),
    ).toBe("2.");
    const cloned = cloneListCounterState(state);
    expect(
      advanceListMarker(
        {
          numPr: paragraphNumberingAttr({ kind: "none" }),
          listMarker: "(%1)",
          listIsBullet: false,
        },
        cloned,
      ),
    ).toBe("(2)");
  });

  test("a startOverride restarts the list once, on the first paragraph of its instance", () => {
    const doc = documentWith([
      listParagraph({ numId: 1, abstractNumId: 4, text: "a" }),
      listParagraph({ numId: 1, abstractNumId: 4, text: "b" }),
      listParagraph({
        numId: 2,
        abstractNumId: 4,
        startOverride: 1,
        text: "c",
      }),
      listParagraph({ numId: 1, abstractNumId: 4, text: "d" }),
      listParagraph({
        numId: 2,
        abstractNumId: 4,
        startOverride: 1,
        text: "e",
      }),
    ]);

    // The paragraphs after the restart count on from it, whichever instance
    // they name: the earlier one again, or the restarted one a second time.
    expect(markersOf(toFlowBlocks(toProseDoc(doc), {}))).toEqual([
      "(1)",
      "(2)",
      "(1)",
      "(2)",
      "(3)",
    ]);
  });

  test("tracked insertions and deletions number on independent streams", () => {
    // An inserted list (a, b) followed by a deleted list (c, d, e) sharing one
    // numId must restart for the deletion: Word numbers inserted vs deleted runs
    // as if they never coexist. Regression for the a,b,c,d,e bug.
    const doc = documentWith([
      listParagraph({ numId: 6, text: "a", pPrMark: INS_MARK }),
      listParagraph({ numId: 6, text: "b", pPrMark: INS_MARK }),
      listParagraph({ numId: 6, text: "c", pPrMark: DEL_MARK }),
      listParagraph({ numId: 6, text: "d", pPrMark: DEL_MARK }),
      listParagraph({ numId: 6, text: "e", pPrMark: DEL_MARK }),
    ]);

    expect(markersOf(toFlowBlocks(toProseDoc(doc), {}))).toEqual([
      "(1)",
      "(2)",
      "(1)",
      "(2)",
      "(3)",
    ]);
  });

  test("normal items advance both streams so a deleted sibling continues from survivors", () => {
    // final doc: a=1, c=2 ; original doc: a=1, (deleted)=2, c=3.
    // The surviving normal items show final numbering; the deletion keeps its
    // original number (2), which requires the preceding normal item to have
    // advanced the original stream too.
    const doc = documentWith([
      listParagraph({ numId: 6, text: "a" }),
      listParagraph({ numId: 6, text: "b", pPrMark: DEL_MARK }),
      listParagraph({ numId: 6, text: "c" }),
    ]);

    expect(markersOf(toFlowBlocks(toProseDoc(doc), {}))).toEqual([
      "(1)",
      "(2)",
      "(2)",
    ]);
  });

  test("numIds without an abstractNumId stay independent", () => {
    const doc = documentWith([
      listParagraph({ numId: 1, text: "a" }),
      listParagraph({ numId: 2, text: "b" }),
    ]);

    expect(markersOf(toFlowBlocks(toProseDoc(doc), {}))).toEqual([
      "(1)",
      "(1)",
    ]);
  });

  test("style-only numbering supplies counter membership, level, and id", () => {
    const attrs = {
      numPrFromStyle: paragraphNumberingAttr(
        paragraphNumberingReference({ numId: 7, ilvl: 1 }),
      ),
      listMarkerTemplate: "(%1.%2)",
      listNumFmt: "decimal",
      listAbstractNumId: 4,
      listLevelNumFmts: ["decimal", "decimal"],
    } satisfies ParagraphAttrs;
    const state = createListCounterState();

    expect(advanceListMarker(attrs, state)).toBe("(1.1)");
    expect(state.counters.has(7)).toBe(true);

    const streams = {
      final: createListCounterState(),
      original: createListCounterState(),
    };
    const visible = advanceVisibleListMarker(attrs, streams);
    expect(visible.marker).toBe("(1.1)");
    expect(visible.advances.map(({ stream }) => stream)).toEqual([
      "final",
      "original",
    ]);
  });

  test("a pending property change can retain a style-derived original marker", () => {
    const streams = {
      final: createListCounterState(),
      original: createListCounterState(),
    };
    const projected = advanceVisibleListMarker(
      {
        _propertyChanges: [
          {
            type: "paragraphPropertyChange",
            info: INS_MARK.info,
            resolvesWith: 2,
            previousFormatting: {
              numPrFromStyle: paragraphNumberingFromAttrValue(
                paragraphNumberingReference({ numId: 7, ilvl: 0 }),
              ),
              listMarkerTemplate: "(%1)",
              listNumFmt: "decimal",
            },
          },
        ],
      },
      streams,
    );

    expect(projected).toMatchObject({
      marker: "(1)",
      stream: "original",
      counterAttrs: {
        numPrFromStyle: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
      },
    });
    expect(streams.final.counters.size).toBe(0);
    expect(streams.original.counters.get(7)?.at(0)).toBe(1);
  });

  test("reader labels count paragraphs whose numbering comes from their style", () => {
    const nextLabel = createListLabelCounter(
      createNumberingMap({
        abstractNums: [
          {
            abstractNumId: 1,
            levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "(%1)" }],
          },
        ],
        nums: [{ numId: 7, abstractNumId: 1 }],
      }),
    );
    const attrs = {
      numPrFromStyle: paragraphNumberingAttr(
        paragraphNumberingReference({ numId: 7, ilvl: 0 }),
      ),
      listMarkerTemplate: "(%1)",
      listNumFmt: "decimal",
    } satisfies ParagraphAttrs;

    expect(nextLabel(attrs).label).toBe("(1)");
    expect(nextLabel(attrs).label).toBe("(2)");
  });

  test("a tracked style change uses the current style while retaining the previous stream", () => {
    const streams = {
      final: createListCounterState(),
      original: createListCounterState(),
    };
    const nextLabel = createListLabelCounter(
      createNumberingMap({
        abstractNums: [
          {
            abstractNumId: 1,
            levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "%1." }],
          },
          {
            abstractNumId: 2,
            levels: [{ ilvl: 0, numFmt: "bullet", lvlText: "•" }],
          },
        ],
        nums: [
          { numId: 1, abstractNumId: 1 },
          { numId: 2, abstractNumId: 2 },
        ],
      }),
      streams,
    );
    const attrs = {
      numPr: paragraphNumberingAttr({ kind: "levelOnly", ilvl: 0 }),
      numPrFromStyle: paragraphNumberingAttr(
        paragraphNumberingReference({ numId: 2, ilvl: 0 }),
      ),
      _propertyChanges: [
        {
          type: "paragraphPropertyChange",
          info: INS_MARK.info,
          previousFormatting: {
            numPr: paragraphNumberingAttr({ kind: "levelOnly", ilvl: 0 }),
            numPrFromStyle: paragraphNumberingAttr(
              paragraphNumberingReference({ numId: 1, ilvl: 0 }),
            ),
          },
        },
      ],
    } satisfies ParagraphAttrs;

    expect(nextLabel(attrs)).toMatchObject({
      kind: "marker",
      label: "•",
      numbering: paragraphNumberingReference({ numId: 2, ilvl: 0 }),
    });
    expect(streams.final.counters.has(1)).toBe(false);
    expect(streams.original.counters.has(1)).toBe(true);
    expect(streams.original.counters.has(2)).toBe(false);
  });

  test("hidden parent levels advance before a visible child", () => {
    const nextLabel = createListLabelCounter(
      createNumberingMap({
        abstractNums: [
          {
            abstractNumId: 1,
            levels: [
              {
                ilvl: 0,
                numFmt: "decimal",
                lvlText: "%1",
                rPr: { hidden: true },
              },
              { ilvl: 1, numFmt: "decimal", lvlText: "(%1.%2)" },
            ],
          },
        ],
        nums: [{ numId: 7, abstractNumId: 1 }],
      }),
    );

    expect(
      nextLabel({
        numPr: paragraphNumberingAttr(
          paragraphNumberingReference({ numId: 7, ilvl: 0 }),
        ),
      }).label,
    ).toBeUndefined();
    expect(
      nextLabel({
        numPr: paragraphNumberingAttr(
          paragraphNumberingReference({ numId: 7, ilvl: 0 }),
        ),
      }).label,
    ).toBeUndefined();
    expect(
      nextLabel({
        numPr: paragraphNumberingAttr(
          paragraphNumberingReference({ numId: 7, ilvl: 1 }),
        ),
      }).label,
    ).toBe("(2.1)");
  });

  test("style-sourced instances continue the shared abstract level", () => {
    const state = createListCounterState();

    expect(
      advanceListMarker(
        {
          numPr: paragraphNumberingAttr(
            paragraphNumberingReference({ numId: 1, ilvl: 0 }),
          ),
          listMarker: "(%1)",
          listAbstractNumId: 4,
          listLevelNumFmts: ["decimal"],
        },
        state,
      ),
    ).toBe("(1)");
    expect(
      advanceListMarker(
        {
          numPr: paragraphNumberingAttr(
            paragraphNumberingReference({ numId: 1, ilvl: 1 }),
          ),
          listMarker: "(%1.%2)",
          listAbstractNumId: 4,
          listLevelNumFmts: ["decimal", "decimal"],
        },
        state,
      ),
    ).toBe("(1.1)");

    expect(
      advanceListMarker(
        {
          numPrFromStyle: paragraphNumberingAttr(
            paragraphNumberingReference({ numId: 2, ilvl: 1 }),
          ),
          listMarker: "(%1.%2)",
          listAbstractNumId: 4,
          listLevelNumFmts: ["decimal", "decimal"],
        },
        state,
      ),
    ).toBe("(1.2)");

    const firstCounters = state.counters.get(1);
    expect(firstCounters).toBe(state.counters.get(2));
    expect(firstCounters).toBe(state.abstractCounters.get(4));

    const cloned = cloneListCounterState(state);
    expect(cloned.counters.get(1)).toBe(cloned.counters.get(2));
    expect(cloned.counters.get(1)).toBe(cloned.abstractCounters.get(4));
    expect(cloned.counters.get(1)).not.toBe(firstCounters);
  });
});
