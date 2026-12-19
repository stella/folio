import { panic } from "better-result";
import { beforeAll, describe, expect, test } from "bun:test";

import { layoutDocument } from "../../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type { ParagraphBlock, Run } from "../../layout-engine/types";
import { BIDI_DIRECTION, getShaper, type Shaper } from "../../shaping/shaper";
import type { DisplayGlyphRun, DisplayList } from "../types";
import { UNSUPPORTED_CONSTRUCT } from "../unsupportedConstructs";
import { buildDisplayList } from "./buildDisplayList";
import { LINE_ORDER, resolveLineOrder, visualOffsets } from "./visualOrder";

const CHAR_WIDTH_PX = 5;
const PAGE_SIZE = { w: 400, h: 400 };
const MARGINS = { top: 50, right: 50, bottom: 50, left: 50 };
const CONTENT_WIDTH_PX = PAGE_SIZE.w - MARGINS.left - MARGINS.right;
const RIGHT_EDGE_PX = PAGE_SIZE.w - MARGINS.right;

const HEBREW = "\u05D0\u05D1\u05D2";

let shaper: Shaper;
beforeAll(async () => {
  shaper = await getShaper();
});

const buildParagraph = (
  runs: readonly Run[],
  attrs: ParagraphBlock["attrs"] = {},
): DisplayList => {
  const built: DisplayList[] = [];
  withFakeTextMeasure(
    () => {
      const block: ParagraphBlock = {
        kind: "paragraph",
        id: "p",
        runs: [...runs],
        attrs,
      };
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([block]),
        CONTENT_WIDTH_PX,
        NO_FIELD_VALUES,
      );
      const [measure] = measures;
      built.push(
        buildDisplayList({
          layout: layoutDocument(
            resolveEffectiveParagraphSpacingTree([block]),
            measures,
            {
              pageSize: PAGE_SIZE,
              margins: MARGINS,
            },
          ),
          blockLookup: new Map(
            measure === undefined ? [] : [["p", { block, measure }]],
          ),
        }),
      );
    },
    { charWidth: fixedCharWidth(CHAR_WIDTH_PX) },
  );
  return built[0] ?? panic("the list was never built");
};

const glyphRunsOf = (list: DisplayList): readonly DisplayGlyphRun[] =>
  list.pages.flatMap(({ primitives }) =>
    primitives.filter((primitive) => primitive.kind === "glyphRun"),
  );

/** The page's characters left to right, each at the edge the contract states. */
const visualTextOf = (list: DisplayList): string => {
  const placed: { character: string; xPx: number }[] = [];
  for (const run of glyphRunsOf(list)) {
    const total = run.advancesPx.reduce((sum, advance) => sum + advance, 0);
    let before = 0;
    for (const [index, character] of [...run.text].entries()) {
      const advance = run.advancesPx[index] ?? 0;
      placed.push({
        character,
        xPx:
          run.direction === "rtl"
            ? run.xPx + total - before - advance
            : run.xPx + before,
      });
      before += advance;
    }
  }
  return placed
    .sort((left, right) => left.xPx - right.xPx)
    .map(({ character }) => character)
    .join("");
};

const reversed = (text: string): string => [...text].reverse().join("");

describe("the visual order of a line", () => {
  // Generated rather than listed: whatever the levels are, placing items by
  // them has to agree with the order the algorithm itself reports.
  test("placing by level agrees with the bidirectional algorithm", () => {
    const alphabet = [
      "a",
      "b",
      "\u05D0",
      "\u0628",
      "1",
      "2",
      " ",
      "(",
      ")",
      ".",
    ];
    const controls = ["\u2067", "\u2066", "\u202E", "\u202B"];
    let seed = 20_261_217;
    const next = (bound: number): number => {
      seed = (Math.imul(seed, 1_103_515_245) + 12_345) & 0x7f_ff_ff_ff;
      return (seed >>> 8) % bound;
    };
    for (let round = 0; round < 400; round += 1) {
      const characters = Array.from({ length: 1 + next(14) }, () =>
        next(8) === 0
          ? (controls[next(controls.length)] ?? "")
          : (alphabet[next(alphabet.length)] ?? ""),
      );
      const { levels, visualOrder } = shaper.resolveBidi({
        text: characters.join(""),
        direction:
          next(2) === 0
            ? BIDI_DIRECTION.leftToRight
            : BIDI_DIRECTION.rightToLeft,
      });
      const offsets = visualOffsets(
        levels.map((level) => ({ level, widthPx: 1 })),
      );
      const order = offsets
        .map((offset, index) => ({ offset, index }))
        .sort((left, right) => left.offset - right.offset)
        .map(({ index }) => index);
      expect(order).toEqual([...visualOrder]);
    }
  });

  test("every character of a run is in exactly one piece", () => {
    const text = `a ${HEBREW} 12 \u{1E900}b (${HEBREW})`;
    const order = resolveLineOrder({
      runs: [{ kind: "text", text }],
      textOf: (run) => (run.kind === "text" ? run.text : ""),
      paragraphIsRtl: true,
      shaper,
    });
    if (order.type !== LINE_ORDER.visual) {
      return panic("the line has right-to-left text");
    }
    const pieces = order.levels.piecesOf(0, 0, text.length);
    expect(
      pieces.map(({ start, end }) => text.slice(start, end)).join(""),
    ).toBe(text);
    for (const [index, piece] of pieces.entries()) {
      expect(piece.start).toBe(
        index === 0 ? 0 : (pieces[index - 1]?.end ?? -1),
      );
      expect(piece.level).not.toBe(pieces[index - 1]?.level);
    }
  });

  test("a line without right-to-left text keeps its reading order", () => {
    expect(
      resolveLineOrder({
        runs: [{ kind: "text", text: "abc" }],
        textOf: (run) => (run.kind === "text" ? run.text : ""),
        paragraphIsRtl: false,
        shaper: null,
      }),
    ).toEqual({ type: LINE_ORDER.logical });
  });

  test("a line whose order nothing can resolve says so", () => {
    expect(
      resolveLineOrder({
        runs: [{ kind: "text", text: HEBREW }],
        textOf: (run) => (run.kind === "text" ? run.text : ""),
        paragraphIsRtl: false,
        shaper: null,
      }),
    ).toEqual({ type: LINE_ORDER.unresolved });
  });
});

describe("a right-to-left line in the display list", () => {
  test("Latin and digits keep their own direction inside it", () => {
    const list = buildParagraph([{ kind: "text", text: `${HEBREW} abc 12` }], {
      bidi: true,
    });
    expect(visualTextOf(list)).toBe(`abc 12 ${reversed(HEBREW)}`);
    expect(
      glyphRunsOf(list).map(({ text, direction }) => ({ text, direction })),
    ).toEqual([
      { text: `${HEBREW} `, direction: "rtl" },
      { text: "abc 12", direction: "ltr" },
    ]);
    expect(list.unsupported).not.toContainEqual(
      expect.objectContaining({
        construct: UNSUPPORTED_CONSTRUCT.bidiReordering,
      }),
    );
  });

  test("runs are placed from the right edge, in reading order", () => {
    const list = buildParagraph(
      [
        { kind: "text", text: HEBREW },
        { kind: "text", text: ` ${HEBREW}`, bold: true },
      ],
      { bidi: true },
    );
    const [first, second] = glyphRunsOf(list);
    expect(first?.xPx).toBe(RIGHT_EDGE_PX - 3 * CHAR_WIDTH_PX);
    expect(second?.xPx).toBe(RIGHT_EDGE_PX - 7 * CHAR_WIDTH_PX);
  });

  test("a right-to-left phrase inside a left-to-right line is turned in place", () => {
    const list = buildParagraph([{ kind: "text", text: `a ${HEBREW} b` }]);
    expect(visualTextOf(list)).toBe(`a ${reversed(HEBREW)} b`);
    expect(glyphRunsOf(list)[0]?.xPx).toBe(MARGINS.left);
  });

  test("an overriding wrapper reads Latin backwards", () => {
    const list = buildParagraph([
      {
        kind: "text",
        text: "abc",
        bidiWrapper: { control: "override", direction: "rtl" },
      },
    ]);
    expect(visualTextOf(list)).toBe("cba");
  });

  test("an override without a direction takes the paragraph's", () => {
    const run: Run = {
      kind: "text",
      text: "abc",
      bidiWrapper: { control: "override" },
    };
    expect(visualTextOf(buildParagraph([run], { bidi: true }))).toBe("cba");
    expect(visualTextOf(buildParagraph([run]))).toBe("abc");
  });

  test("a run's own direction comes before its wrapper's", () => {
    const list = buildParagraph([
      {
        kind: "text",
        text: "abc",
        rtl: true,
        bidiWrapper: { control: "override", direction: "ltr" },
      },
    ]);
    expect(visualTextOf(list)).toBe("cba");
  });

  test("a control character in the text orders it", () => {
    const list = buildParagraph([{ kind: "text", text: "\u202Eabc\u202C" }]);
    expect(visualTextOf(list).replaceAll(/[\u202C\u202E]/gu, "")).toBe("cba");
  });

  test("the pieces of a run cover its model range once", () => {
    const text = `a ${HEBREW} b`;
    const ranges = glyphRunsOf(
      buildParagraph([
        { kind: "text", text, pmStart: 10, pmEnd: 10 + text.length },
      ]),
    ).map(({ pmRange }) => [pmRange?.start, pmRange?.end]);
    expect(ranges).toEqual([
      [10, 12],
      [12, 15],
      [15, 17],
    ]);
  });

  test("a justified line fills the width from edge to edge", () => {
    const words = Array.from({ length: 30 }, () => HEBREW).join(" ");
    const runs = glyphRunsOf(
      buildParagraph([{ kind: "text", text: words }], {
        bidi: true,
        alignment: "justify",
      }),
    );
    const firstLine = runs.filter(
      ({ baselineYPx }) => baselineYPx === runs[0]?.baselineYPx,
    );
    const extents = firstLine.flatMap(({ text, advancesPx, xPx }) => {
      const advances = [...text].map((character, index) => ({
        character,
        advance: advancesPx[index] ?? 0,
      }));
      while (advances.at(-1)?.character === " ") {
        advances.pop();
      }
      const total = advancesPx.reduce((sum, advance) => sum + advance, 0);
      const visible = advances.reduce((sum, { advance }) => sum + advance, 0);
      return [{ left: xPx + total - visible, right: xPx + total }];
    });
    expect(Math.max(...extents.map(({ right }) => right))).toBeCloseTo(
      RIGHT_EDGE_PX,
      3,
    );
    expect(Math.min(...extents.map(({ left }) => left))).toBeCloseTo(
      MARGINS.left,
      3,
    );
  });

  test("a list marker stands to the right of its text", () => {
    const list = buildParagraph([{ kind: "text", text: HEBREW }], {
      bidi: true,
      listMarker: "1.",
    });
    const runs = glyphRunsOf(list);
    const marker = runs.filter(({ text }) => /[1.]/u.test(text));
    const body = runs.find(({ text }) => text === HEBREW);
    expect(marker.length).toBeGreaterThan(0);
    for (const { xPx } of marker) {
      expect(xPx).toBeGreaterThanOrEqual(
        (body?.xPx ?? Number.POSITIVE_INFINITY) + 3 * CHAR_WIDTH_PX,
      );
    }
    expect(list.unsupported).not.toContainEqual(
      expect.objectContaining({
        construct: UNSUPPORTED_CONSTRUCT.bidiReordering,
      }),
    );
  });
});
