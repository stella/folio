import { describe, expect, test } from "bun:test";

import {
  applyFootnoteContinuation,
  footnoteBreakOffsets,
  footnoteContinuationSettled,
  footnoteHeadHeights,
  footnoteReservationHeights,
  planFootnoteContinuation,
  settleFootnoteContinuation,
} from "./footnoteContinuation";
import { layoutDocument } from "./index";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import type {
  FlowBlock,
  Fragment,
  LayoutOptions,
  Measure,
  Page,
  ParagraphBlock,
  ParagraphMeasure,
} from "./types";

const LINE = 20;
const SIZE = { w: 800, h: 1000 };
const MARGINS = { top: 100, bottom: 100, left: 100, right: 100 };
const CONTENT = 800;
const SEPARATOR = 12;

const noteOf = (lines: number) => ({
  height: lines * LINE,
  measures: [
    {
      kind: "paragraph",
      totalHeight: lines * LINE,
      lines: Array.from({ length: lines }, () => ({ lineHeight: LINE })),
    } as unknown as Measure,
  ],
});

const pageOf = (number: number, bodyHeight: number, footnoteIds?: number[]) =>
  ({
    number,
    size: SIZE,
    margins: MARGINS,
    fragments:
      bodyHeight > 0
        ? [
            {
              kind: "paragraph",
              y: MARGINS.top,
              height: bodyHeight,
            } as Fragment,
          ]
        : [],
    ...(footnoteIds ? { footnoteIds } : {}),
  }) as Page;

describe("a footnote too tall for the room on its page", () => {
  test("every line shows once, in order, across the pages", () => {
    const contentById = new Map([[1, noteOf(150)]]);
    const pages = [
      pageOf(1, 200, [1]),
      pageOf(2, 100),
      pageOf(3, 40),
      pageOf(4, 40),
      pageOf(5, 40),
    ];
    const plan = planFootnoteContinuation({ pages, contentById });
    const applied = applyFootnoteContinuation(pages, plan);
    const windows = applied.flatMap((page) => page.footnoteWindows ?? []);
    expect(windows.at(0)?.from).toBe(0);
    expect(windows.at(-1)?.to).toBe(150 * LINE);
    for (const [index, shown] of windows.entries()) {
      if (index > 0) expect(shown.from).toBe(windows[index - 1]?.to ?? -1);
      expect(shown.from % LINE).toBe(0);
      expect(shown.to % LINE).toBe(0);
    }
  });

  test("the first page's window fills what the body leaves", () => {
    const contentById = new Map([[1, noteOf(150)]]);
    const plan = planFootnoteContinuation({
      pages: [pageOf(1, 200, [1]), pageOf(2, 100)],
      contentById,
    });
    const first = plan.pages.get(1)?.windows[0];
    const room = CONTENT - 200 - SEPARATOR;
    expect(first?.to).toBe(Math.floor(room / LINE) * LINE);
  });

  test("the next page reserves room for the rest, up to its share", () => {
    const contentById = new Map([[1, noteOf(150)]]);
    const plan = planFootnoteContinuation({
      pages: [pageOf(1, 200, [1]), pageOf(2, 100)],
      contentById,
    });
    expect(plan.carriedHeights.get(2)).toBe(CONTENT * 0.75);
    expect(plan.carriedHeights.get(3)).toBe(CONTENT * 0.75);
    expect(plan.pages.get(1)?.height).toBeLessThanOrEqual(CONTENT - 200);
  });

  test("a note longer than the document's pages asks for pages for its rest", () => {
    const contentById = new Map([[1, noteOf(150)]]);
    const pages = [pageOf(1, 600, [1])];
    const plan = planFootnoteContinuation({ pages, contentById });
    expect(plan.extraPages).toBeGreaterThan(0);
    expect(plan.trailingPages).toBe(plan.extraPages);

    const laidOut = [
      ...pages,
      ...Array.from({ length: plan.extraPages }, (_, index) =>
        pageOf(index + 2, 0),
      ),
    ];
    const next = planFootnoteContinuation({
      pages: laidOut,
      contentById,
      trailingPages: plan.trailingPages,
    });
    expect(next.extraPages).toBe(0);
    expect(next.trailingPages).toBe(plan.trailingPages);
    const applied = applyFootnoteContinuation(laidOut, next);
    expect(applied.length).toBe(laidOut.length);
    expect(applied.at(-1)?.fragments).toEqual([]);
    expect(applied.at(-1)?.footnoteWindows?.at(-1)?.to).toBe(150 * LINE);
  });

  test("a trailing page no note needs any more goes away", () => {
    const plan = planFootnoteContinuation({
      pages: [pageOf(1, 100, [1]), pageOf(2, 0), pageOf(3, 0)],
      contentById: new Map([[1, noteOf(3)]]),
      trailingPages: 2,
    });
    expect(plan.trailingPages).toBe(0);
  });

  test("a line that lacks room here waits for the next page", () => {
    const contentById = new Map([[1, noteOf(30)]]);
    const plan = planFootnoteContinuation({
      pages: [pageOf(1, CONTENT - SEPARATOR - 5, [1]), pageOf(2, 100)],
      contentById,
    });
    expect(plan.pages.get(1)).toEqual({
      ids: [],
      windows: [],
      height: 0,
      separator: undefined,
    });
    expect(plan.pages.get(2)?.ids).toEqual([1]);
    expect(plan.pages.get(2)?.windows).toEqual([]);
  });

  test("a line taller than any page still shows", () => {
    const contentById = new Map([
      [
        1,
        {
          height: 2000,
          measures: [
            {
              kind: "paragraph",
              totalHeight: 2000,
              lines: [{ lineHeight: 2000 }],
            } as unknown as Measure,
          ],
        },
      ],
    ]);
    const plan = planFootnoteContinuation({
      pages: [pageOf(1, 100, [1])],
      contentById,
    });
    // It shows whole on its reference's page, past the room there is.
    expect(plan.pages.size).toBe(0);
    expect(plan.extraPages).toBe(0);
  });

  test("a page with no content area ends the plan", () => {
    const noRoom = {
      ...pageOf(1, 0, [1]),
      margins: { ...MARGINS, top: 500, bottom: 500 },
    };
    const plan = planFootnoteContinuation({
      pages: [noRoom],
      contentById: new Map([[1, noteOf(3)]]),
    });
    expect(plan.carriedHeights.size).toBe(0);
    expect(plan.extraPages).toBeGreaterThan(0);
  });

  test("each page reserves from its own size", () => {
    const smaller = { ...pageOf(2, 100), size: { w: 800, h: 600 } };
    const plan = planFootnoteContinuation({
      pages: [pageOf(1, 200, [1]), smaller, pageOf(3, 100)],
      contentById: new Map([[1, noteOf(150)]]),
    });
    expect(plan.carriedHeights.get(2)).toBe(400 * 0.75);
    expect(plan.carriedHeights.get(3)).toBe(CONTENT * 0.75);
  });

  test("a later note waits behind the one still running", () => {
    const contentById = new Map([
      [1, noteOf(150)],
      [2, noteOf(2)],
    ]);
    const plan = planFootnoteContinuation({
      pages: [
        pageOf(1, 200, [1, 2]),
        pageOf(2, 100),
        pageOf(3, 100),
        pageOf(4, 100),
        pageOf(5, 100),
        pageOf(6, 100),
      ],
      contentById,
    });
    expect(plan.pages.get(1)?.ids).toEqual([1]);
    const placed = [...plan.pages.values()];
    expect(placed.at(-1)?.ids).toContain(2);
    expect(placed.flatMap(({ ids }) => ids).at(-1)).toBe(2);
  });
});

describe("a footnote that fits", () => {
  test("changes nothing", () => {
    const contentById = new Map([[1, noteOf(3)]]);
    const pages = [pageOf(1, 200, [1]), pageOf(2, 100)];
    const plan = planFootnoteContinuation({ pages, contentById });
    expect(plan.pages.size).toBe(0);
    expect(plan.carriedHeights.size).toBe(0);
    expect(
      footnoteContinuationSettled(
        { carriedHeights: undefined, trailingPages: 0 },
        plan,
      ),
    ).toBe(true);
    expect(applyFootnoteContinuation(pages, plan)).toEqual(pages);
  });

  test("reserves its own height", () => {
    expect(footnoteReservationHeights(new Map([[1, 60]]), CONTENT)).toEqual(
      new Map([[1, 60]]),
    );
    expect(footnoteReservationHeights(new Map([[1, 900]]), CONTENT)).toEqual(
      new Map([[1, CONTENT * 0.75]]),
    );
  });
});

describe("where a note can be cut", () => {
  test("below a line or at the note's end", () => {
    expect(footnoteBreakOffsets(noteOf(3))).toEqual([20, 40, 60]);
  });

  test("below the lines the painters draw, with paragraph spacing after them", () => {
    const measures = [
      {
        kind: "paragraph",
        totalHeight: 50,
        lines: [{ lineHeight: 20 }, { lineHeight: 20 }],
      } as unknown as Measure,
    ];
    expect(footnoteBreakOffsets({ height: 50, measures })).toEqual([20, 50]);
  });

  test("below a table's rows", () => {
    const measures = [
      {
        kind: "table",
        totalHeight: 60,
        rows: [{ height: 30 }, { height: 10 }, { height: 20 }],
      } as unknown as Measure,
    ];
    expect(footnoteBreakOffsets({ height: 60, measures })).toEqual([
      30, 40, 60,
    ]);
  });

  test("past a picture or a text box, counting their heights", () => {
    const measures = [
      { kind: "image", height: 40 } as unknown as Measure,
      { kind: "textBox", height: 30 } as unknown as Measure,
      ...noteOf(2).measures,
    ];
    expect(footnoteBreakOffsets({ height: 110, measures })).toEqual([
      40, 70, 90, 110,
    ]);
  });
});

describe("the layout's own pages for a note's rest", () => {
  const blocks: FlowBlock[] = [
    {
      kind: "paragraph",
      id: "body",
      runs: [{ kind: "text", text: "body", footnoteRefId: 1 }],
      attrs: {},
    },
  ];
  const measures: Measure[] = [
    {
      kind: "paragraph",
      totalHeight: LINE,
      lines: [
        {
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 4,
          width: 100,
          ascent: 16,
          descent: 4,
          lineHeight: LINE,
        },
      ],
    },
  ];
  const options = { pageSize: SIZE, margins: MARGINS };

  test("number on from the last body page", () => {
    const { pages } = layoutDocument(
      resolveEffectiveParagraphSpacingTree(blocks),
      measures,
      {
        ...options,
        footnoteContinuation: { trailingPages: 2 },
      },
    );
    expect(pages.map((page) => page.number)).toEqual([1, 2, 3]);
    expect(pages.map((page) => page.logicalNumber)).toEqual([1, 2, 3]);
    expect(pages.map((page) => page.sectionPageNumber)).toEqual([1, 2, 3]);
  });

  test("a reference reserves at most a share of its page", () => {
    const { pages } = layoutDocument(
      resolveEffectiveParagraphSpacingTree(blocks),
      measures,
      {
        ...options,
        footnoteHeightById: new Map([[1, 5000]]),
        footnoteContinuation: { trailingPages: 0 },
      },
    );
    expect(pages.length).toBe(1);
    expect(pages[0]?.footnoteReservedHeight).toBe(CONTENT * 0.75 + SEPARATOR);
  });
});

describe("a reference line whose note does not fit whole", () => {
  type Note = { blocks: FlowBlock[]; measures: Measure[]; height: number };

  /** One paragraph of `lines` lines, under widow/orphan control by default. */
  const noteParagraph = (
    id: number,
    lines: number,
    widowControl = true,
  ): Note => ({
    blocks: [
      {
        kind: "paragraph",
        id: `note-${id}`,
        runs: [{ kind: "text", text: "note" }],
        attrs: widowControl ? {} : { widowControl: false },
      },
    ],
    measures: [
      {
        kind: "paragraph",
        totalHeight: lines * LINE,
        lines: Array.from({ length: lines }, () => ({
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 4,
          width: 100,
          ascent: 16,
          descent: 4,
          lineHeight: LINE,
        })),
      },
    ],
    height: lines * LINE,
  });

  /** A one-line body paragraph, referring to `noteId` when given. */
  const bodyLine = (index: number, noteId?: number) => {
    const block: ParagraphBlock = {
      kind: "paragraph",
      id: `body-${index}`,
      runs: [
        {
          kind: "text",
          text: "body",
          ...(noteId === undefined ? {} : { footnoteRefId: noteId }),
        },
      ],
      attrs: {},
    };
    const measure: ParagraphMeasure = {
      kind: "paragraph",
      totalHeight: LINE,
      lines: [
        {
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 4,
          width: 100,
          ascent: 16,
          descent: 4,
          lineHeight: LINE,
        },
      ],
    };
    return { block, measure };
  };

  /** `count` body lines, with the notes referred to at the given indices. */
  const bodyOf = (count: number, refs: ReadonlyMap<number, number>) => {
    const lines = Array.from({ length: count }, (_, index) =>
      bodyLine(index, refs.get(index)),
    );
    return {
      blocks: lines.map(({ block }) => block),
      measures: lines.map(({ measure }) => measure),
    };
  };

  /** Lays the body out the way the editor and the headless layout do. */
  const layOut = (
    body: { blocks: FlowBlock[]; measures: Measure[] },
    notes: ReadonlyMap<number, Note>,
  ) => {
    const heights = new Map(
      [...notes].map(([id, note]) => [id, note.height] as const),
    );
    const options: LayoutOptions = {
      pageSize: SIZE,
      margins: MARGINS,
      footnoteHeightById: heights,
      footnoteHeadHeightById: footnoteHeadHeights(notes, heights),
      footnoteContinuation: { trailingPages: 0 },
    };
    return settleFootnoteContinuation({
      layout: layoutDocument(
        resolveEffectiveParagraphSpacingTree(body.blocks),
        body.measures,
        options,
      ),
      contentById: notes,
      used: { carriedHeights: undefined, trailingPages: 0 },
      relayout: (carriedHeights, trailingPages) =>
        layoutDocument(
          resolveEffectiveParagraphSpacingTree(body.blocks),
          body.measures,
          {
            ...options,
            ...(carriedHeights === undefined
              ? {}
              : { footnoteCarriedHeights: carriedHeights }),
            footnoteContinuation: { trailingPages },
          },
        ),
    }).layout.pages;
  };

  const pageOfBlock = (pages: readonly Page[], blockId: string) =>
    pages.find((page) =>
      page.fragments.some((fragment) => fragment.blockId === blockId),
    )?.number;

  test("keeps its page and continues the note at the top of the next page's note area", () => {
    // Twenty lines down the page, a note two thirds of a page long.
    const noteLines = Math.round((CONTENT * 2) / 3 / LINE);
    const notes = new Map([[1, noteParagraph(1, noteLines)]]);
    const pages = layOut(bodyOf(60, new Map([[20, 1]])), notes);

    expect(pageOfBlock(pages, "body-20")).toBe(1);
    const room = CONTENT - 21 * LINE - SEPARATOR;
    const firstWindow = Math.floor(room / LINE) * LINE;
    expect(pages[0]?.footnoteIds).toEqual([1]);
    expect(pages[0]?.footnoteWindows).toEqual([
      { noteId: 1, from: 0, to: firstWindow },
    ]);
    expect(pages[1]?.footnoteIds?.at(0)).toBe(1);
    expect(pages[1]?.footnoteWindows?.at(0)).toEqual({
      noteId: 1,
      from: firstWindow,
      to: noteLines * LINE,
    });
    // The body under the reference goes on on the next page, above the rest.
    expect(pageOfBlock(pages, "body-21")).toBe(2);
    const second = pages[1];
    const bodyBottom = Math.max(
      ...(second?.fragments ?? []).map(
        (fragment) => fragment.y + ("height" in fragment ? fragment.height : 0),
      ),
    );
    expect(bodyBottom).toBeLessThanOrEqual(
      SIZE.h - MARGINS.bottom - (second?.footnoteReservedHeight ?? 0) + 0.01,
    );
    // Moving the whole note would have left most of page 1 empty and added
    // a page.
    expect(pages.length).toBe(
      Math.ceil((60 * LINE + SEPARATOR * 2 + noteLines * LINE) / CONTENT),
    );
  });

  test("moves with its note when not even the note's first lines fit", () => {
    const notes = new Map([[1, noteParagraph(1, 4)]]);
    // The reference line is the page's last: no room for a note line below it.
    const lastLine = CONTENT / LINE - 1;
    const pages = layOut(bodyOf(50, new Map([[lastLine, 1]])), notes);

    expect(pageOfBlock(pages, `body-${lastLine}`)).toBe(2);
    expect(pages[0]?.footnoteIds ?? []).toEqual([]);
    expect(pages[1]?.footnoteIds).toEqual([1]);
    expect(pages[1]?.footnoteWindows).toBeUndefined();
  });

  test("keeps two of the note's lines with it under widow/orphan control", () => {
    // Room below the reference line for the separator and one note line.
    const refLine = (CONTENT - SEPARATOR - LINE) / LINE - 1;
    const body = bodyOf(80, new Map([[Math.floor(refLine), 1]]));
    const controlled = layOut(body, new Map([[1, noteParagraph(1, 20)]]));
    expect(pageOfBlock(controlled, `body-${Math.floor(refLine)}`)).toBe(2);

    const uncontrolled = layOut(
      body,
      new Map([[1, noteParagraph(1, 20, false)]]),
    );
    expect(pageOfBlock(uncontrolled, `body-${Math.floor(refLine)}`)).toBe(1);
    expect(uncontrolled[0]?.footnoteWindows).toEqual([
      { noteId: 1, from: 0, to: LINE },
    ]);
  });

  test("keeps the notes in reference order across the break", () => {
    const notes = new Map([
      [1, noteParagraph(1, 3)],
      [2, noteParagraph(2, 30)],
      [3, noteParagraph(3, 2)],
    ]);
    const pages = layOut(
      bodyOf(
        70,
        new Map([
          [2, 1],
          [15, 2],
          [30, 3],
        ]),
      ),
      notes,
    );

    expect(pageOfBlock(pages, "body-15")).toBe(1);
    expect(pages[0]?.footnoteIds).toEqual([1, 2]);
    expect(pages[1]?.footnoteIds).toEqual([2, 3]);
    const shown = pages.flatMap((page) =>
      (page.footnoteIds ?? []).map((noteId) => {
        const window = page.footnoteWindows?.find(
          (candidate) => candidate.noteId === noteId,
        );
        return {
          noteId,
          from: window?.from ?? 0,
          to: window?.to ?? notes.get(noteId)?.height ?? 0,
        };
      }),
    );
    // Every note shows once from its first line to its last, in order.
    expect(shown.map(({ noteId }) => noteId)).toEqual([1, 2, 2, 3]);
    expect(shown[1]?.to).toBe(shown[2]?.from);
    expect(shown[2]?.to).toBe(30 * LINE);
  });
});

describe("where a note under widow/orphan control can be cut", () => {
  test("leaves two lines on each side of the cut", () => {
    const blocks: FlowBlock[] = [
      { kind: "paragraph", id: "note", runs: [], attrs: {} },
    ];
    expect(footnoteBreakOffsets({ ...noteOf(5), blocks })).toEqual([
      40, 60, 100,
    ]);
    expect(footnoteBreakOffsets({ ...noteOf(3), blocks })).toEqual([60]);
  });

  test("a note's head is its lines up to the first cut", () => {
    const blocks: FlowBlock[] = [
      { kind: "paragraph", id: "note", runs: [], attrs: {} },
    ];
    const notes = new Map<
      number,
      { height: number; measures: Measure[]; blocks?: FlowBlock[] }
    >([
      [1, { ...noteOf(5), blocks }],
      [2, noteOf(5)],
    ]);
    const heads = footnoteHeadHeights(
      notes,
      new Map([
        [1, 100],
        [2, 100],
      ]),
    );
    expect(heads).toEqual(
      new Map([
        [1, 40],
        [2, 20],
      ]),
    );
  });
});

describe("a page whose note area opens with the rest of a note", () => {
  const CONTINUATION = { height: 32, ruleTop: 4 };

  test("opens it with the continuation separator band", () => {
    const pages = [pageOf(1, 600, [1]), pageOf(2, 100)];
    const plan = planFootnoteContinuation({
      pages,
      contentById: new Map([[1, noteOf(40)]]),
      continuationSeparator: CONTINUATION,
    });
    // The first page fits 9 lines below its body; the other 31 move on.
    expect(plan.pages.get(1)?.windows).toEqual([
      { noteId: 1, from: 0, to: 180 },
    ]);
    expect(plan.pages.get(1)?.separator).toBeUndefined();
    expect(plan.pages.get(2)?.separator).toEqual(CONTINUATION);
    expect(plan.pages.get(2)?.height).toBe(CONTINUATION.height + 31 * LINE);

    const [first, second] = applyFootnoteContinuation(pages, plan);
    expect(first?.footnoteSeparator).toBeUndefined();
    expect(second?.footnoteSeparator).toEqual(CONTINUATION);
  });

  test("reserves the continuation band with the rest on the next page", () => {
    const reserved = (continuationSeparator?: typeof CONTINUATION) =>
      planFootnoteContinuation({
        pages: [pageOf(1, 600, [1]), pageOf(2, 100)],
        contentById: new Map([[1, noteOf(20)]]),
        ...(continuationSeparator === undefined
          ? {}
          : { continuationSeparator }),
      }).carriedHeights.get(2);
    expect(reserved()).toBe(SEPARATOR + 11 * LINE);
    expect(reserved(CONTINUATION)).toBe(CONTINUATION.height + 11 * LINE);
  });

  test("fits less of the rest under a taller continuation band", () => {
    const secondWindow = (height: number) =>
      planFootnoteContinuation({
        pages: [pageOf(1, 600, [1]), pageOf(2, 500), pageOf(3, 100)],
        contentById: new Map([[1, noteOf(60)]]),
        continuationSeparator: { height, ruleTop: 0 },
      }).pages.get(2)?.windows[0];
    const short = secondWindow(SEPARATOR);
    const tall = secondWindow(SEPARATOR + 5 * LINE);
    expect(short?.from).toBe(180);
    expect(tall?.from).toBe(180);
    expect((short?.to ?? 0) - (tall?.to ?? 0)).toBe(5 * LINE);
  });

  test("a page whose own note opens its area keeps the separator band", () => {
    // The first note waits whole for the second page, so it opens there from
    // its start.
    const plan = planFootnoteContinuation({
      pages: [pageOf(1, CONTENT - SEPARATOR - 5, [1]), pageOf(2, 100)],
      contentById: new Map([[1, noteOf(30)]]),
      continuationSeparator: CONTINUATION,
    });
    expect(plan.pages.get(2)?.ids).toEqual([1]);
    expect(plan.pages.get(2)?.separator).toBeUndefined();
  });
});
