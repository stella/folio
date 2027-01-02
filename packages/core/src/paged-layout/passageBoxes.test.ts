import { describe, expect, test } from "bun:test";
import { Schema } from "prosemirror-model";

import { passageBoxes, readPassage } from "./passageBoxes";

const rect = (x: number, y: number, width: number, pageIndex = 0) => ({
  pageIndex,
  x,
  y,
  width,
  height: 14,
});

const plain = { floats: [], fragments: [] };

describe("the boxes of a passage", () => {
  const pieces = [
    rect(20, 0, 15),
    rect(35, 1, 40),
    rect(75, 0, 30),
    { ...rect(105, 12, 0), height: 0 },
    rect(35, 15, 90),
    rect(35, 30, 25),
  ];

  test("a few words have one box per line, without seams", () => {
    expect(passageBoxes(pieces, "text", plain)).toEqual([
      { ...rect(20, 0, 85), height: 15 },
      rect(35, 15, 90),
      rect(35, 30, 25),
    ]);
  });

  test("a whole paragraph has one even box", () => {
    expect(passageBoxes(pieces, "paragraph", plain)).toEqual([
      { pageIndex: 0, x: 20, y: 0, width: 105, height: 44 },
    ]);
  });

  test("a paragraph over two pages or columns has a box on each", () => {
    expect(
      passageBoxes(
        [
          rect(10, 700, 80),
          rect(10, 715, 80),
          rect(110, 50, 80),
          rect(10, 50, 60, 1),
        ],
        "paragraph",
        plain,
      ),
    ).toEqual([
      { pageIndex: 0, x: 10, y: 700, width: 80, height: 29 },
      rect(110, 50, 80),
      rect(10, 50, 60, 1),
    ]);
  });

  test("words apart on one line stay apart", () => {
    const apart = [rect(10, 0, 20), rect(60, 0, 20)];
    expect(passageBoxes(apart, "text", plain)).toEqual(apart);
  });

  test("a piece between two others joins them, in any order", () => {
    const [left, middle, right] = [
      rect(10, 0, 20),
      rect(30, 0, 20),
      rect(50, 0, 20),
    ];
    for (const line of [
      [left, middle, right],
      [left, right, middle],
      [middle, left, right],
      [middle, right, left],
      [right, left, middle],
      [right, middle, left],
    ]) {
      expect(passageBoxes([...line, rect(10, 15, 30)], "text", plain)).toEqual([
        rect(10, 0, 60),
        rect(10, 15, 30),
      ]);
    }
  });

  test("a column of one line ends where the next starts at its height", () => {
    const fragments = [rect(10, 50, 80), { ...rect(110, 50, 80), height: 29 }];
    expect(
      passageBoxes(
        [rect(10, 50, 80), rect(110, 50, 80), rect(110, 65, 30)],
        "paragraph",
        { floats: [], fragments },
      ),
    ).toEqual([
      rect(10, 50, 80),
      { pageIndex: 0, x: 110, y: 50, width: 80, height: 29 },
    ]);
  });

  test("a gap within a line does not end the box", () => {
    expect(
      passageBoxes([rect(10, 0, 20), rect(60, 0, 20)], "paragraph", {
        floats: [],
        fragments: [rect(0, 0, 100)],
      }),
    ).toEqual([rect(10, 0, 70)]);
  });

  describe("beside a picture", () => {
    const fragments = [{ ...rect(0, 0, 200), height: 60 }];
    const picture = (x: number) => ({ ...rect(x, 0, 50), height: 28 });

    test("the picture on one side stays free", () => {
      const lines = [rect(0, 0, 140), rect(0, 15, 140), rect(0, 30, 200)];
      const around = { floats: [picture(150)], fragments };
      expect(passageBoxes(lines, "paragraph", around)).toEqual(lines);
    });

    test("the picture between two halves of the lines stays free", () => {
      const lines = [
        rect(0, 0, 70),
        rect(130, 0, 70),
        rect(0, 15, 70),
        rect(130, 15, 70),
        rect(0, 30, 200),
      ];
      const around = { floats: [picture(75)], fragments };
      expect(passageBoxes(lines, "paragraph", around)).toEqual(lines);
    });

    test("only the page with the picture has a box per line", () => {
      const lines = [rect(0, 0, 140), rect(0, 30, 200)];
      const next = [rect(0, 0, 200, 1), rect(0, 15, 90, 1)];
      expect(
        passageBoxes([...lines, ...next], "paragraph", {
          floats: [picture(150)],
          fragments,
        }),
      ).toEqual([...lines, { ...rect(0, 0, 200, 1), height: 29 }]);
    });

    test("a picture clear of the text or under it changes nothing", () => {
      const lines = [rect(0, 0, 140), rect(0, 15, 90)];
      const even = [{ ...rect(0, 0, 140), height: 29 }];
      for (const float of [picture(150), picture(60)]) {
        const around = { floats: [float], fragments };
        expect(passageBoxes(lines, "paragraph", around)).toEqual(even);
      }
    });
  });
});

describe("how much of a paragraph a passage is", () => {
  const schema = new Schema({
    nodes: {
      doc: { content: "paragraph+" },
      paragraph: { content: "(text | tab)*" },
      tab: { inline: true },
      text: {},
    },
    marks: { deletion: {} },
  });
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.node("tab"),
      schema.text("(3)"),
      schema.node("tab"),
      schema.text("The price is due. "),
    ]),
    schema.node("paragraph", null, [schema.text("Next.")]),
  ]);

  test("all it shows is the paragraph, from its first character", () => {
    const end = doc.child(0).nodeSize - 1;
    expect(readPassage(doc, { from: 1, to: end })).toEqual({
      from: 2,
      to: end - 1,
      extent: "paragraph",
    });
  });

  test("a part of it is text", () => {
    expect(readPassage(doc, { from: 6, to: 15 })).toEqual({
      from: 6,
      to: 15,
      extent: "text",
    });
  });

  test("a passage over two paragraphs is text", () => {
    const range = { from: 2, to: doc.content.size - 1 };
    expect(readPassage(doc, range)).toEqual({ ...range, extent: "text" });
  });

  test("a range past the end of the document stays as it is", () => {
    const end = doc.content.size;
    for (const range of [
      { from: end + 10, to: end + 20 },
      { from: 6, to: end + 1 },
    ]) {
      expect(readPassage(doc, range)).toEqual({ ...range, extent: "text" });
    }
  });

  test("tracked deletions are no part of what a paragraph shows", () => {
    const deleted = (text: string) =>
      schema.text(text, [schema.mark("deletion")]);
    const edited = schema.node("doc", null, [
      schema.node("paragraph", null, [
        deleted("Old "),
        schema.text("price is"),
        deleted(" not"),
        schema.text(" due."),
        deleted(" Soon."),
      ]),
    ]);
    const whole = { from: 5, to: 22 };
    expect(readPassage(edited, whole)).toEqual({
      ...whole,
      extent: "paragraph",
    });
    expect(readPassage(edited, { from: 1, to: 28 })).toEqual({
      ...whole,
      extent: "paragraph",
    });
    expect(readPassage(edited, { from: 5, to: 10 }).extent).toBe("text");
  });

  test("text of a turned table cell is drawn in its own pieces", () => {
    const tables = new Schema({
      nodes: {
        doc: { content: "tableCell+" },
        tableCell: {
          content: "paragraph+",
          attrs: {
            colspan: { default: 1 },
            rowspan: { default: 1 },
            textDirection: { default: null },
          },
        },
        paragraph: { content: "text*" },
        text: {},
      },
    });
    const extentIn = (textDirection: string | null) => {
      const words = tables.node("paragraph", null, [tables.text("Two words")]);
      const cell = tables.node("tableCell", { textDirection }, [words]);
      const table = tables.node("doc", null, [cell]);
      return readPassage(table, { from: 2, to: 11 }).extent;
    };
    expect(extentIn("btLr")).toBe("turned");
    expect(extentIn("tbRl")).toBe("turned");
    expect(extentIn("lrTb")).toBe("paragraph");
    expect(extentIn(null)).toBe("paragraph");

    // Strips side by side, each a line of the turned text.
    const strips = [
      { ...rect(0, 0, 14), height: 150 },
      { ...rect(15, 60, 14), height: 140 },
    ];
    expect(passageBoxes(strips, "turned", plain)).toEqual(strips);
  });
});
