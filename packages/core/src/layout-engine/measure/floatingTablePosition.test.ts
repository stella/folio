import { describe, expect, test } from "bun:test";

import {
  resolveFloatingTablePageX,
  resolveFloatingTableWrapMargins,
  resolveFloatingTableX,
} from "./floatingTablePosition";

const CONTENT = 624;
const TABLE = 333;
const OVERWIDE_TABLE = 700;

describe("resolveFloatingTableX", () => {
  test('tblpXSpec supersedes tblpX (§17.4.57: "that value is ignored")', () => {
    expect(
      resolveFloatingTableX(
        { tblpX: 40, tblpXSpec: "center" },
        undefined,
        TABLE,
        CONTENT,
      ),
    ).toBe((CONTENT - TABLE) / 2);
  });

  test("tblpX applies when no tblpXSpec is authored", () => {
    expect(
      resolveFloatingTableX({ tblpX: 40 }, undefined, TABLE, CONTENT),
    ).toBe(40);
  });

  test.each([
    ["left", 0],
    ["inside", 0],
    ["center", (CONTENT - TABLE) / 2],
    ["right", CONTENT - TABLE],
    ["outside", CONTENT - TABLE],
  ] as const)("tblpXSpec=%s", (spec, expected) => {
    expect(
      resolveFloatingTableX({ tblpXSpec: spec }, undefined, TABLE, CONTENT),
    ).toBe(expected);
  });

  test("falls back to w:jc justification, then to the left margin", () => {
    expect(resolveFloatingTableX({}, "center", TABLE, CONTENT)).toBe(
      (CONTENT - TABLE) / 2,
    );
    expect(resolveFloatingTableX({}, "right", TABLE, CONTENT)).toBe(
      CONTENT - TABLE,
    );
    expect(resolveFloatingTableX({}, undefined, TABLE, CONTENT)).toBe(0);
  });

  test.each([
    ["center", (CONTENT - OVERWIDE_TABLE) / 2],
    ["right", CONTENT - OVERWIDE_TABLE],
    ["outside", CONTENT - OVERWIDE_TABLE],
  ] as const)(
    "preserves the signed offset for an over-wide tblpXSpec=%s table",
    (spec, expected) => {
      expect(
        resolveFloatingTableX(
          { tblpXSpec: spec },
          undefined,
          OVERWIDE_TABLE,
          CONTENT,
        ),
      ).toBe(expected);
    },
  );

  test("preserves signed over-wide offsets from w:jc fallback", () => {
    expect(resolveFloatingTableX({}, "center", OVERWIDE_TABLE, CONTENT)).toBe(
      (CONTENT - OVERWIDE_TABLE) / 2,
    );
    expect(resolveFloatingTableX({}, "right", OVERWIDE_TABLE, CONTENT)).toBe(
      CONTENT - OVERWIDE_TABLE,
    );
  });
});

describe("resolveFloatingTablePageX", () => {
  test.each([
    ["inside", 1, 40],
    ["inside", 2, 420],
    ["outside", 1, 440],
    ["outside", 2, 20],
  ] as const)(
    "resolves %s alignment on physical page %i",
    (spec, pageNumber, expected) => {
      expect(
        resolveFloatingTablePageX({
          anchor: { tblpXSpec: spec },
          table: { rows: [] },
          tableWidth: 200,
          marginWidth: 600,
          pageWidth: 660,
          marginLeft: pageNumber === 1 ? 40 : 20,
          textFrameWidth: 600,
          textFrameLeft: 40,
          pageNumber,
        }),
      ).toBe(expected);
    },
  );

  test.each([
    ["center", 300],
    ["right", 600],
    ["outside", 600],
  ] as const)(
    "resolves page-anchored tblpXSpec=%s against the page width",
    (spec, expected) => {
      expect(
        resolveFloatingTablePageX({
          anchor: { horzAnchor: "page", tblpXSpec: spec },
          table: { rows: [] },
          tableWidth: 200,
          marginWidth: 600,
          pageWidth: 800,
          marginLeft: 40,
          textFrameWidth: 600,
          textFrameLeft: 40,
        }),
      ).toBe(expected);
    },
  );

  test("clamps the final rectangle to the physical page", () => {
    expect(
      resolveFloatingTablePageX({
        anchor: { horzAnchor: "page", tblpX: 760 },
        table: { rows: [] },
        tableWidth: 200,
        marginWidth: 600,
        pageWidth: 800,
        marginLeft: 40,
        textFrameWidth: 600,
        textFrameLeft: 40,
      }),
    ).toBe(600);
  });

  test("resolves a text-anchored offset from the active column frame", () => {
    expect(
      resolveFloatingTablePageX({
        anchor: { horzAnchor: "text", tblpX: 10 },
        table: { rows: [] },
        tableWidth: 200,
        marginWidth: 800,
        pageWidth: 1_000,
        marginLeft: 100,
        textFrameWidth: 350,
        textFrameLeft: 550,
      }),
    ).toBe(560);
    expect(
      resolveFloatingTablePageX({
        anchor: { horzAnchor: "text", tblpXSpec: "center" },
        table: { rows: [] },
        tableWidth: 200,
        marginWidth: 800,
        pageWidth: 1_000,
        marginLeft: 100,
        textFrameWidth: 350,
        textFrameLeft: 550,
      }),
    ).toBe(625);
  });

  test("anchors implicit legacy margin placement to the leading cell text", () => {
    const table = {
      indentCompatibility: { type: "legacy" as const },
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              blocks: [],
              padding: { left: 9, right: 3, top: 0, bottom: 0 },
            },
          ],
        },
      ],
    };
    const geometry = {
      tableWidth: 200,
      marginWidth: 600,
      pageWidth: 800,
      marginLeft: 40,
      textFrameWidth: 280,
      textFrameLeft: 360,
    };
    const anchor = { horzAnchor: "margin" } as const;
    expect(resolveFloatingTablePageX({ anchor, table, ...geometry })).toBe(31);
    expect(
      resolveFloatingTablePageX({
        anchor,
        table: { rows: table.rows },
        ...geometry,
      }),
    ).toBe(40);
    expect(
      resolveFloatingTablePageX({
        anchor: { ...anchor, tblpX: 0 },
        table,
        ...geometry,
      }),
    ).toBe(40);
    expect(
      resolveFloatingTablePageX({ anchor, table, ...geometry, marginLeft: 4 }),
    ).toBe(0);
  });
});

describe("resolveFloatingTableWrapMargins", () => {
  test("places text on the left of a right-aligned table wider than half the frame", () => {
    const options = {
      exclusionLeft: 248,
      exclusionRight: 633,
      frameWidth: 624,
    };
    expect(resolveFloatingTableWrapMargins(options)).toEqual({
      leftMargin: 0,
      rightMargin: 376,
    });
  });

  test("places text on the right of a left-aligned table wider than half the frame", () => {
    const options = {
      exclusionLeft: -9,
      exclusionRight: 376,
      frameWidth: 624,
    };
    expect(resolveFloatingTableWrapMargins(options)).toEqual({
      leftMargin: 376,
      rightMargin: 0,
    });
  });

  test("breaks symmetric ties to keep text on the right", () => {
    const options = {
      exclusionLeft: 188,
      exclusionRight: 412,
      frameWidth: 600,
    };
    expect(resolveFloatingTableWrapMargins(options)).toEqual({
      leftMargin: 412,
      rightMargin: 0,
    });
  });

  test("returns zero margins when the exclusion lies wholly outside the frame", () => {
    expect(
      resolveFloatingTableWrapMargins({
        exclusionLeft: -100,
        exclusionRight: 0,
        frameWidth: 600,
      }),
    ).toEqual({ leftMargin: 0, rightMargin: 0 });
    expect(
      resolveFloatingTableWrapMargins({
        exclusionLeft: 600,
        exclusionRight: 700,
        frameWidth: 600,
      }),
    ).toEqual({ leftMargin: 0, rightMargin: 0 });
  });

  test("clamps full-frame coverage to the frame width", () => {
    expect(
      resolveFloatingTableWrapMargins({
        exclusionLeft: -12,
        exclusionRight: 636,
        frameWidth: 624,
      }),
    ).toEqual({ leftMargin: 624, rightMargin: 0 });
  });
});
