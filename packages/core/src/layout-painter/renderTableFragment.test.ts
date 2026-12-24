import { describe, expect, test } from "bun:test";

import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { DEFAULT_TEXTBOX_MARGINS } from "../layout-engine/types";
import type {
  ImageRun,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableCell,
  TableFragment,
  TableMeasure,
} from "../layout-engine/types";
import { LAYOUT_IMAGE_CLASSES } from "../render-dom/imageClassNames";
import { testPageFields } from "./__tests__/testPageFields";
import type { PageGeometry } from "./anchoredImagePosition";
import { PARAGRAPH_CLASS_NAMES } from "./renderParagraph";
import { renderTableFragment, TABLE_CLASS_NAMES } from "./renderTable";
import type { RenderContext } from "./renderUtils";

function createFakeStyle(): Record<string, string> {
  const store: Record<string, string> = {};
  return new Proxy(store, {
    get(target, prop: string) {
      if (prop === "setProperty") {
        return (key: string, value: string) => {
          target[key] = value;
        };
      }
      if (prop === "getPropertyValue") {
        return (key: string) => target[key] ?? "";
      }
      return target[prop];
    },
    set(target, prop: string, value: string) {
      target[prop] = value;
      return true;
    },
  }) as unknown as Record<string, string>;
}

class FakeElement {
  className = "";
  dataset: Record<string, string> = {};
  style: Record<string, string> = createFakeStyle();
  children: FakeElement[] = [];
  private ownText = "";
  readonly tagName: string;

  constructor(tagName: string) {
    this.tagName = tagName;
  }

  get textContent(): string {
    return (
      this.ownText + this.children.map((child) => child.textContent).join("")
    );
  }

  set textContent(value: string) {
    this.ownText = value;
    this.children = [];
  }

  append(...children: FakeElement[]): void {
    this.children.push(...children);
  }

  appendChild(child: FakeElement): FakeElement {
    this.children.push(child);
    return child;
  }

  getContext(): null {
    return null;
  }

  querySelectorAll(): FakeElement[] {
    return [];
  }
}

const fakeDocument = {
  createElement(tagName: string): FakeElement {
    return new FakeElement(tagName);
  },
  createTextNode(text: string): FakeElement {
    const node = new FakeElement("#text");
    node.textContent = text;
    return node;
  },
} as unknown as Document;

const renderContext: RenderContext = {
  ...testPageFields(),
  section: "body",
};

const pageGeometry: PageGeometry = {
  pageWidth: 816,
  pageHeight: 1056,
  marginLeft: 96,
  marginTop: 96,
  marginRight: 96,
  marginBottom: 96,
  contentWidth: 624,
  contentHeight: 864,
};

function findRows(element: FakeElement): FakeElement[] {
  const matches: FakeElement[] = [];
  if (element.className.split(" ").includes(TABLE_CLASS_NAMES.row)) {
    matches.push(element);
  }
  for (const child of element.children) {
    matches.push(...findRows(child));
  }
  return matches;
}

function findByClass(element: FakeElement, className: string): FakeElement[] {
  const matches: FakeElement[] = [];
  if (element.className.split(" ").includes(className)) {
    matches.push(element);
  }
  for (const child of element.children) {
    matches.push(...findByClass(child, className));
  }
  return matches;
}

function buildHeaderContinuation(): {
  fragment: TableFragment;
  block: TableBlock;
  measure: TableMeasure;
} {
  const block: TableBlock = {
    kind: "table",
    id: "tbl",
    rows: [
      {
        id: "header",
        isHeader: true,
        cells: [
          {
            id: "header-cell",
            blocks: [
              {
                kind: "paragraph",
                id: "header-p",
                runs: [{ kind: "text", text: "Header" }],
              },
            ],
          },
        ],
      },
      {
        id: "body",
        cells: [
          {
            id: "body-cell",
            blocks: [
              {
                kind: "paragraph",
                id: "body-p",
                runs: [{ kind: "text", text: "Body" }],
              },
            ],
          },
        ],
      },
    ],
    columnWidths: [100],
  };
  const measure: TableMeasure = {
    kind: "table",
    rows: [
      {
        cells: [
          {
            blocks: [
              {
                kind: "paragraph",
                lines: [],
                totalHeight: 20,
              },
            ],
            width: 100,
            height: 20,
          },
        ],
        height: 20,
      },
      {
        cells: [
          {
            blocks: [
              {
                kind: "paragraph",
                lines: [],
                totalHeight: 100,
              },
            ],
            width: 100,
            height: 100,
          },
        ],
        height: 100,
      },
    ],
    columnWidths: [100],
    totalWidth: 100,
    totalHeight: 120,
  };
  const fragment: TableFragment = {
    kind: "table",
    blockId: "tbl",
    x: 0,
    y: 0,
    width: 100,
    height: 80,
    fromRow: 1,
    toRow: 2,
    continuesFromPrev: true,
    headerRowCount: 1,
    topClip: 40,
    bottomClip: 100,
  };
  return { fragment, block, measure };
}

describe("renderTableFragment authored backgrounds", () => {
  test("exposes a cell fill for dark-mode adaptation", () => {
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              background: "#F8F2EB",
              blocks: [{ kind: "paragraph", id: "paragraph", runs: [] }],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [{ kind: "paragraph", lines: [], totalHeight: 20 }],
              width: 100,
              height: 20,
            },
          ],
          height: 20,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 20,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 100,
      height: 20,
      fromRow: 0,
      toRow: 1,
    };

    const table = renderTableFragment(fragment, block, measure, renderContext, {
      document: fakeDocument,
    }) as unknown as FakeElement;
    const cell = findByClass(table, TABLE_CLASS_NAMES.cell).at(0);

    expect(cell?.style["backgroundColor"]).toBe("#F8F2EB");
    expect(cell?.style["--doc-authored-background-color"]).toBe("#F8F2EB");
    expect(cell?.style["--doc-run-color"]).toBe("#000000");
  });
});

describe("renderTableFragment clipped header continuations", () => {
  test("keeps repeated headers pinned while clipping the body row", () => {
    const { fragment, block, measure } = buildHeaderContinuation();

    const tableEl = renderTableFragment(
      fragment,
      block,
      measure,
      renderContext,
      {
        document: fakeDocument,
      },
    ) as unknown as FakeElement;

    const rows = findRows(tableEl);
    const headerRow = rows.find(
      (row) => row.dataset["repeatedHeader"] === "true",
    );
    const bodyRow = rows.find((row) => row.dataset["rowIndex"] === "1");
    const clipElement = tableEl.children.find(
      (child) =>
        child.style["top"] === "20px" &&
        child.style["height"] === "60px" &&
        child.style["overflow"] === "hidden",
    );

    expect(headerRow?.style["top"]).toBe("0px");
    expect(bodyRow?.style["top"]).toBe("-40px");
    expect(clipElement).toBeDefined();
  });
});

describe("renderTableFragment continuation row boundaries", () => {
  test("rounds independently painted borders without changing continuation row geometry", () => {
    const contentRowHeights = [10.2, 7.7, 5.4];
    const rowHeights = [20, ...contentRowHeights];
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      columnWidths: [100],
      rows: rowHeights.map((_, index) => ({
        id: `row-${index}`,
        height: [20, 10, 7, 5][index],
        heightRule: "atLeast",
        cells: [
          {
            id: `cell-${index}`,
            blocks: [],
            borders: { bottom: { width: 0.5, style: "solid" } },
          },
        ],
      })),
    };
    const measure: TableMeasure = {
      kind: "table",
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 43.3,
      rows: rowHeights.map((height) => ({
        height,
        cells: [{ blocks: [], width: 100, height: 0 }],
      })),
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0.25,
      width: 100,
      height: 23.3,
      fromRow: 1,
      toRow: 4,
      continuesFromPrev: true,
    };

    const table = renderTableFragment(fragment, block, measure, renderContext, {
      document: fakeDocument,
    }) as unknown as FakeElement;
    const rows = findRows(table);

    expect(rows.map((row) => row.style["top"])).toEqual([
      "0px",
      "10.2px",
      "17.9px",
    ]);
    expect(rows.map((row) => row.style["height"])).toEqual([
      "10.2px",
      "7.7px",
      "5.4px",
    ]);
    const bottomBorders = findByClass(table, "layout-table-cell-bottom-border");
    expect(bottomBorders.map((border) => border.style["height"])).toEqual([
      "10.75px",
      "8.55px",
    ]);
    const finalTop = Number.parseFloat(rows.at(-1)?.style["top"] ?? "0");
    const finalHeight = Number.parseFloat(rows.at(-1)?.style["height"] ?? "0");
    expect(finalTop + finalHeight).toBeCloseTo(fragment.height, 10);
  });
});

describe("renderTableFragment split-row cell content", () => {
  test("lets inline picture extent reach the cell edge before cell clipping", () => {
    const picture: ImageRun = {
      kind: "image",
      src: "data:image/png;base64,",
      width: 300,
      height: 30,
      pmStart: 1,
      pmEnd: 2,
    };
    const paragraph: ParagraphBlock = {
      kind: "paragraph",
      id: "picture-paragraph",
      runs: [picture],
    };
    const paragraphMeasure: ParagraphMeasure = {
      kind: "paragraph",
      lines: [
        {
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 1,
          width: 300,
          ascent: 30,
          descent: 0,
          lineHeight: 30,
        },
      ],
      totalHeight: 30,
    };
    const block: TableBlock = {
      kind: "table",
      id: "picture-table",
      columnWidths: [200],
      rows: [
        {
          id: "picture-row",
          cells: [
            {
              id: "picture-cell",
              padding: { top: 0, right: 36, bottom: 0, left: 36 },
              blocks: [paragraph],
            },
          ],
        },
      ],
    };
    const measure: TableMeasure = {
      kind: "table",
      columnWidths: [200],
      totalWidth: 200,
      totalHeight: 30,
      rows: [
        {
          height: 30,
          cells: [{ blocks: [paragraphMeasure], width: 200, height: 30 }],
        },
      ],
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "picture-table",
      x: 0,
      y: 0,
      width: 200,
      height: 30,
      fromRow: 0,
      toRow: 1,
    };

    let table = fakeDocument.createElement("div") as unknown as FakeElement;
    withFakeTextMeasure(() => {
      table = renderTableFragment(fragment, block, measure, renderContext, {
        document: fakeDocument,
      }) as unknown as FakeElement;
    });
    const cell = findByClass(table, TABLE_CLASS_NAMES.cell)[0];
    const image = findByClass(table, PARAGRAPH_CLASS_NAMES.image)[0];

    const content = findByClass(table, TABLE_CLASS_NAMES.cellContent)[0];

    expect(cell?.style["width"]).toBe("200px");
    // The content, 36px in from the cell's left edge, clips at both edges of
    // the 200px cell.
    expect(content?.style["left"]).toBe("36px");
    expect(content?.style["clipPath"]).toBe(
      "inset(0px calc(100% - 164px) calc(100% - 30px) -36px)",
    );
    expect(image?.style["width"]).toBe("300px");
    expect(image?.style["maxWidth"]).toBeFalsy();

    block.rows[0]!.cells[0]!.textDirection = "btLr";
    let rotatedTable = fakeDocument.createElement(
      "div",
    ) as unknown as FakeElement;
    withFakeTextMeasure(() => {
      rotatedTable = renderTableFragment(
        fragment,
        block,
        measure,
        renderContext,
        { document: fakeDocument },
      ) as unknown as FakeElement;
    });
    const rotatedImage = findByClass(
      rotatedTable,
      PARAGRAPH_CLASS_NAMES.image,
    )[0];

    expect(rotatedImage?.style["maxWidth"]).toBe("100%");
  });

  test("projects the split row bottom border onto the fragment edge", () => {
    const block: TableBlock = {
      kind: "table",
      id: "synthetic-table",
      rows: [
        {
          id: "synthetic-row",
          cells: [
            {
              id: "synthetic-cell",
              blocks: [],
              borders: {
                bottom: { width: 2, style: "solid", color: "#123456" },
              },
            },
          ],
        },
      ],
      columnWidths: [80],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [{ cells: [{ blocks: [], width: 80, height: 100 }], height: 100 }],
      columnWidths: [80],
      totalWidth: 80,
      totalHeight: 100,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "synthetic-table",
      x: 0,
      y: 0,
      width: 80,
      height: 30,
      fromRow: 0,
      toRow: 1,
      bottomClip: 30,
      continuesOnNext: true,
    };

    const table = renderTableFragment(fragment, block, measure, renderContext, {
      document: fakeDocument,
    }) as unknown as FakeElement;
    const border = findByClass(table, "layout-table-cell-bottom-border").at(0);

    expect(border?.style).toMatchObject({
      left: "0px",
      width: "80px",
      height: "30px",
    });
    expect(border?.style["borderBottom"]).toContain("solid");
  });

  test("clips ordinary cell content to each intersecting row slice", () => {
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "content",
                  runs: [{ kind: "text", text: "Tall cell content" }],
                },
                {
                  kind: "paragraph",
                  id: "floating-anchor",
                  runs: [
                    {
                      kind: "image",
                      src: "floating.png",
                      width: 20,
                      height: 20,
                      displayMode: "float",
                      wrapType: "inFront",
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [
                { kind: "paragraph", lines: [], totalHeight: 100 },
                { kind: "paragraph", lines: [], totalHeight: 0 },
              ],
              width: 100,
              height: 100,
            },
          ],
          height: 100,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 100,
    };
    const fragments: TableFragment[] = [
      {
        kind: "table",
        blockId: "tbl",
        x: 0,
        y: 0,
        width: 100,
        height: 30,
        fromRow: 0,
        toRow: 1,
        bottomClip: 30,
        continuesOnNext: true,
      },
      {
        kind: "table",
        blockId: "tbl",
        x: 0,
        y: 0,
        width: 100,
        height: 40,
        fromRow: 0,
        toRow: 1,
        topClip: 30,
        bottomClip: 70,
        continuesFromPrev: true,
        continuesOnNext: true,
      },
      {
        kind: "table",
        blockId: "tbl",
        x: 0,
        y: 0,
        width: 100,
        height: 30,
        fromRow: 0,
        toRow: 1,
        topClip: 70,
        continuesFromPrev: true,
      },
    ];

    let clipPaths: (string | undefined)[] = [];
    withFakeTextMeasure(() => {
      clipPaths = fragments.map((fragment) => {
        const tableEl = renderTableFragment(
          fragment,
          block,
          measure,
          renderContext,
          {
            document: fakeDocument,
          },
        ) as unknown as FakeElement;
        const content = findByClass(tableEl, TABLE_CLASS_NAMES.cellContent).at(
          0,
        );
        const floatingLayer = findByClass(
          tableEl,
          "layout-cell-floating-images-layer",
        ).at(0);

        expect(tableEl.style["overflow"]).toBe("visible");
        expect(content?.style["overflow"]).toBeUndefined();
        expect(floatingLayer?.style["clipPath"]).toBeUndefined();

        return content?.style["clipPath"];
      });
    });

    // Each slice's band of the 100px cell, from the content's top-left corner.
    expect(clipPaths).toEqual([
      "inset(0px calc(100% - 100px) calc(100% - 30px) 0px)",
      "inset(30px calc(100% - 100px) calc(100% - 70px) 0px)",
      "inset(70px calc(100% - 100px) calc(100% - 100px) 0px)",
    ]);
  });

  test("cuts each row of a split band in that row's own coordinates", () => {
    const paragraph = (id: string) => ({
      kind: "paragraph" as const,
      id,
      runs: [
        { kind: "text" as const, text: "Cell content" },
        {
          kind: "image" as const,
          src: "floating.png",
          width: 20,
          height: 20,
          displayMode: "float" as const,
          wrapType: "inFront" as const,
        },
      ],
    });
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row-1",
          cells: [
            {
              id: "cell-1",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [paragraph("paragraph-1")],
            },
          ],
        },
        {
          id: "row-2",
          cells: [
            {
              id: "cell-2",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [paragraph("paragraph-2")],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measuredRow = {
      cells: [
        {
          blocks: [{ kind: "paragraph" as const, lines: [], totalHeight: 100 }],
          width: 100,
          height: 100,
        },
      ],
      height: 100,
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [measuredRow, measuredRow],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 200,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 100,
      height: 130,
      fromRow: 0,
      toRow: 2,
      // The band of both rows, cut 30px into the second one.
      bottomClip: 130,
      continuesOnNext: true,
    };

    withFakeTextMeasure(() => {
      const tableEl = renderTableFragment(
        fragment,
        block,
        measure,
        renderContext,
        {
          document: fakeDocument,
        },
      ) as unknown as FakeElement;
      const contents = findByClass(tableEl, TABLE_CLASS_NAMES.cellContent);

      expect(contents.at(0)?.style["clipPath"]).toBe(
        "inset(0px calc(100% - 100px) calc(100% - 100px) 0px)",
      );
      expect(contents.at(1)?.style["clipPath"]).toBe(
        "inset(0px calc(100% - 100px) calc(100% - 30px) 0px)",
      );
    });
  });

  test("keeps a clipped merged cell's content at its vertical alignment", () => {
    const cell = (
      id: string,
      extra: Partial<TableBlock["rows"][number]["cells"][number]> = {},
    ) => ({
      id,
      padding: { top: 0, right: 0, bottom: 0, left: 0 },
      blocks: [
        {
          kind: "paragraph" as const,
          id: `${id}-paragraph`,
          runs: [{ kind: "text" as const, text: id }],
        },
      ],
      ...extra,
    });
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row-1",
          cells: [
            cell("merged", { rowSpan: 2, verticalAlign: "bottom" }),
            cell("side-1"),
          ],
        },
        { id: "row-2", cells: [cell("side-2")] },
      ],
      columnWidths: [50, 50],
    };
    const measuredCell = (height: number) => ({
      blocks: [{ kind: "paragraph" as const, lines: [], totalHeight: height }],
      width: 50,
      height,
    });
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        { cells: [measuredCell(40), measuredCell(100)], height: 100 },
        { cells: [measuredCell(100)], height: 100 },
      ],
      columnWidths: [50, 50],
      totalWidth: 100,
      totalHeight: 200,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 100,
      height: 100,
      fromRow: 0,
      toRow: 2,
      // The 200px band cut at 100px: the bottom-aligned 40px sits at 160px.
      bottomClip: 100,
      continuesOnNext: true,
    };

    withFakeTextMeasure(() => {
      const tableEl = renderTableFragment(
        fragment,
        block,
        measure,
        renderContext,
        { document: fakeDocument },
      ) as unknown as FakeElement;
      const contents = findByClass(tableEl, TABLE_CLASS_NAMES.cellContent);

      expect(contents.map((content) => content.style["top"])).toEqual([
        "160px",
        "0px",
        "0px",
      ]);
      // The offset is a position, not padding inside a fixed-height box.
      expect(contents.map((content) => content.style["paddingTop"])).toEqual([
        undefined,
        undefined,
        undefined,
      ]);
    });
  });
});

describe("renderTableFragment cell paragraph spacing", () => {
  test("keeps trailing spacing in the cell flow instead of the paragraph box", () => {
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              blocks: [
                {
                  kind: "paragraph",
                  id: "para",
                  attrs: { spacing: { before: 6, after: 12 } },
                  runs: [{ kind: "text", text: "Cell text" }],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [
                {
                  kind: "paragraph",
                  lines: [
                    {
                      fromRun: 0,
                      fromChar: 0,
                      toRun: 0,
                      toChar: 9,
                      width: 50,
                      ascent: 9,
                      descent: 3,
                      lineHeight: 12,
                    },
                  ],
                  totalHeight: 30,
                },
              ],
              width: 100,
              height: 30,
            },
          ],
          height: 30,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 30,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 100,
      height: 30,
      fromRow: 0,
      toRow: 1,
    };

    const tableEl = renderTableFragment(
      fragment,
      block,
      measure,
      renderContext,
      {
        document: fakeDocument,
      },
    ) as unknown as FakeElement;

    const paragraph = findByClass(tableEl, "layout-paragraph").at(0);
    const cellContent = findByClass(tableEl, "layout-table-cell-content").at(0);

    expect(paragraph?.style["height"]).toBe("18px");
    expect(paragraph?.style["paddingTop"]).toBe("6px");
    expect(paragraph?.style["boxSizing"]).toBe("border-box");
    expect(cellContent?.style["height"]).toBe("30px");
  });
});

describe("renderTableFragment bottom-to-top cell text", () => {
  test("rotates and centers content within the cell height", () => {
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              textDirection: "btLr",
              padding: { top: 2, right: 3, bottom: 4, left: 5 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "para",
                  runs: [{ kind: "text", text: "Rotated cell" }],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [{ kind: "paragraph", lines: [], totalHeight: 20 }],
              width: 100,
              height: 80,
            },
          ],
          height: 80,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 80,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 100,
      height: 80,
      fromRow: 0,
      toRow: 1,
    };

    withFakeTextMeasure(() => {
      const tableEl = renderTableFragment(
        fragment,
        block,
        measure,
        renderContext,
        {
          document: fakeDocument,
        },
      ) as unknown as FakeElement;
      const content = findByClass(tableEl, TABLE_CLASS_NAMES.cellContent).at(0);

      expect(content?.style["position"]).toBe("absolute");
      // The centre of the borderless 100 x 80 cell.
      expect(content?.style["left"]).toBe("50px");
      expect(content?.style["top"]).toBe("40px");
      expect(content?.style["width"]).toBe("74px");
      expect(content?.style["transform"]).toBe(
        "translate(-50%, -50%) rotate(-90deg)",
      );
    });
  });

  test("re-measures a rotated cell with its page's field text", () => {
    const paragraph: ParagraphBlock = {
      kind: "paragraph",
      id: "para",
      runs: [
        { kind: "text", text: "Page " },
        {
          kind: "field",
          fieldType: "PAGE",
          fallback: "9",
          pmStart: 6,
          pmEnd: 7,
        },
      ],
    };
    // Layout evaluated the body field for page 2, where its row landed.
    const paragraphMeasure: ParagraphMeasure = {
      kind: "paragraph",
      lines: [
        {
          fromRun: 0,
          fromChar: 0,
          toRun: 1,
          toChar: 1,
          width: 30,
          ascent: 8,
          descent: 2,
          lineHeight: 12,
          fieldText: new Map([[1, { type: "fixed", text: "2" }]]),
        },
      ],
      totalHeight: 12,
    };
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              textDirection: "btLr",
              blocks: [paragraph],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [{ blocks: [paragraphMeasure], width: 100, height: 80 }],
          height: 80,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 80,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 100,
      height: 80,
      fromRow: 0,
      toRow: 1,
    };

    withFakeTextMeasure(() => {
      const tableEl = renderTableFragment(
        fragment,
        block,
        measure,
        {
          ...renderContext,
          ...testPageFields({ pageNumber: 2, totalPages: 2 }),
        },
        { document: fakeDocument },
      ) as unknown as FakeElement;
      const content = findByClass(tableEl, TABLE_CLASS_NAMES.cellContent).at(0);

      expect(content?.textContent).toBe("Page 2");
    });
  });
});

describe("renderTableFragment interior border ownership", () => {
  test("paints a zero-width styled edge as one visible hairline", () => {
    const hairline = { width: 0, style: "solid", color: "#000000" };
    const paragraph = {
      kind: "paragraph" as const,
      id: "p",
      runs: [{ kind: "text" as const, text: "content" }],
    };
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row",
          cells: [
            { id: "cell", borders: { top: hairline }, blocks: [paragraph] },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [{ kind: "paragraph", lines: [], totalHeight: 20 }],
              width: 100,
              height: 20,
            },
          ],
          height: 20,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 20,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 100,
      height: 20,
      fromRow: 0,
      toRow: 1,
    };

    const tableEl = renderTableFragment(
      fragment,
      block,
      measure,
      renderContext,
      {
        document: fakeDocument,
      },
    ) as unknown as FakeElement;
    const cell = findRows(tableEl).at(0)?.children.at(0);

    expect(cell?.style["borderTop"]).toBe("1px solid #000000");
  });

  test("retains top and left edges when adjacent cells leave them unclaimed", () => {
    const border = { width: 1, style: "solid", color: "#000000" };
    const paragraph = (id: string) => ({
      kind: "paragraph" as const,
      id,
      runs: [{ kind: "text" as const, text: id }],
    });
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "top",
          cells: [
            {
              id: "top-left",
              borders: { right: border, bottom: border },
              blocks: [paragraph("top-left-p")],
            },
            { id: "top-right", blocks: [paragraph("top-right-p")] },
          ],
        },
        {
          id: "bottom",
          cells: [
            {
              id: "bottom-left",
              borders: { top: border },
              blocks: [paragraph("bottom-left-p")],
            },
            {
              id: "bottom-right",
              borders: { top: border, left: border },
              blocks: [paragraph("bottom-right-p")],
            },
          ],
        },
      ],
      columnWidths: [100, 100],
    };
    const measuredCell = () => ({
      blocks: [{ kind: "paragraph" as const, lines: [], totalHeight: 20 }],
      width: 100,
      height: 20,
    });
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        { cells: [measuredCell(), measuredCell()], height: 20 },
        { cells: [measuredCell(), measuredCell()], height: 20 },
      ],
      columnWidths: [100, 100],
      totalWidth: 200,
      totalHeight: 40,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 200,
      height: 40,
      fromRow: 0,
      toRow: 2,
    };

    const tableEl = renderTableFragment(
      fragment,
      block,
      measure,
      renderContext,
      {
        document: fakeDocument,
      },
    ) as unknown as FakeElement;
    const rows = findRows(tableEl);
    const cellAt = (rowIndex: string, columnIndex: string) =>
      rows
        .find((row) => row.dataset["rowIndex"] === rowIndex)
        ?.children.find(
          (candidate) => candidate.dataset["columnIndex"] === columnIndex,
        );

    expect(cellAt("1", "0")?.style["borderTop"]).toBeUndefined();
    expect(cellAt("1", "1")?.style["borderTop"]).toBe("1px solid #000000");
    expect(cellAt("0", "1")?.style["borderLeft"]).toBeUndefined();
    expect(cellAt("1", "1")?.style["borderLeft"]).toBe("1px solid #000000");
  });
});

describe("renderTableFragment floating cell content", () => {
  test("paints anchored images and text boxes outside the cell clip", () => {
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              padding: { top: 2, right: 3, bottom: 2, left: 4 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "anchor",
                  runs: [
                    {
                      kind: "image",
                      src: "floating.png",
                      width: 80,
                      height: 60,
                      displayMode: "float",
                      wrapType: "inFront",
                      position: {
                        horizontal: { relativeTo: "column", posOffset: 95_250 },
                        vertical: {
                          relativeTo: "paragraph",
                          posOffset: 47_625,
                        },
                      },
                    },
                  ],
                },
                {
                  kind: "textBox",
                  id: "inline-box",
                  width: 70,
                  height: 30,
                  content: [],
                  displayMode: "inline",
                },
                {
                  kind: "textBox",
                  id: "box",
                  width: 90,
                  height: 50,
                  content: [],
                  displayMode: "float",
                  wrapType: "inFront",
                  position: {
                    horizontal: { relativeTo: "column", posOffset: 190_500 },
                    vertical: { relativeTo: "paragraph", posOffset: 95_250 },
                  },
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [
                {
                  kind: "paragraph",
                  lines: [
                    {
                      fromRun: 0,
                      fromChar: 0,
                      toRun: 0,
                      toChar: 1,
                      width: 0,
                      ascent: 16,
                      descent: 4,
                      lineHeight: 20,
                    },
                  ],
                  totalHeight: 20,
                },
                {
                  kind: "textBox",
                  width: 70,
                  height: 30,
                  cornerRadius: 0,
                  contentInsets: DEFAULT_TEXTBOX_MARGINS,
                  innerMeasures: [],
                },
                {
                  kind: "textBox",
                  width: 90,
                  height: 50,
                  cornerRadius: 0,
                  contentInsets: DEFAULT_TEXTBOX_MARGINS,
                  innerMeasures: [],
                },
              ],
              width: 100,
              height: 24,
            },
          ],
          height: 24,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 24,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 100,
      height: 24,
      fromRow: 0,
      toRow: 1,
    };

    withFakeTextMeasure(() => {
      const tableEl = renderTableFragment(
        fragment,
        block,
        measure,
        renderContext,
        {
          document: fakeDocument,
        },
      ) as unknown as FakeElement;
      const cell = findByClass(tableEl, TABLE_CLASS_NAMES.cell).at(0);
      const content = findByClass(tableEl, TABLE_CLASS_NAMES.cellContent).at(0);
      const imageLayer = findByClass(
        tableEl,
        "layout-cell-floating-images-layer",
      ).at(0);
      const textBoxLayer = findByClass(
        tableEl,
        "layout-cell-floating-text-boxes-layer",
      ).at(0);
      const textBox = findByClass(tableEl, "layout-textbox").at(1);

      // The cell box clips nothing; its content element alone clips.
      expect(tableEl.style["overflow"]).toBe("visible");
      expect(cell?.style["overflow"]).toBeUndefined();
      expect(content?.style["clipPath"]).toStartWith("inset(");
      expect(imageLayer?.style["left"]).toBe("4px");
      expect(imageLayer?.style["top"]).toBe("2px");
      expect(imageLayer?.style["overflow"]).toBe("visible");
      expect(textBoxLayer?.style["left"]).toBe("4px");
      expect(textBoxLayer?.style["top"]).toBe("2px");
      expect(textBox?.style["left"]).toBe("20px");
      expect(Number.parseFloat(textBox?.style["top"] ?? "0")).toBeGreaterThan(
        50,
      );
    });
  });
});

describe("renderTableFragment cell floating images", () => {
  const renderFloatingImage = (
    image: ImageRun,
    {
      borders,
      ...options
    }: { pageGeometry?: PageGeometry; borders?: TableCell["borders"] } = {},
  ): FakeElement => {
    const block: TableBlock = {
      kind: "table",
      id: "table",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              padding: { top: 10, right: 10, bottom: 10, left: 10 },
              ...(borders ? { borders } : {}),
              blocks: [{ kind: "paragraph", id: "anchor", runs: [image] }],
            },
          ],
        },
      ],
      columnWidths: [220],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [{ kind: "paragraph", lines: [], totalHeight: 40 }],
              width: 220,
              height: 80,
            },
          ],
          height: 80,
        },
      ],
      columnWidths: [220],
      totalWidth: 220,
      totalHeight: 80,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "table",
      x: 196,
      y: 196,
      width: 220,
      height: 80,
      fromRow: 0,
      toRow: 1,
    };

    let rendered = new FakeElement("div");
    withFakeTextMeasure(() => {
      rendered = renderTableFragment(fragment, block, measure, renderContext, {
        document: fakeDocument,
        ...options,
      }) as unknown as FakeElement;
    });
    return rendered;
  };

  test("resolves cell-escaping offsets against page geometry", () => {
    const table = renderFloatingImage(
      {
        kind: "image",
        src: "floating.png",
        width: 80,
        height: 30,
        displayMode: "float",
        wrapType: "inFront",
        layoutInCell: false,
        position: {
          horizontal: { relativeTo: "margin", posOffset: -457_200 },
          vertical: { relativeTo: "paragraph", posOffset: 0 },
        },
      },
      { pageGeometry },
    );

    const image = findByClass(table, LAYOUT_IMAGE_CLASSES.cellFloatingImage).at(
      0,
    );
    // The cell content starts 110px into the content area. The authored
    // margin-relative offset is -48px, so the cell-local result is -158px.
    expect(image?.style["left"]).toBe("-158px");
    expect(image?.style["top"]).toBe("0px");
  });

  /** The elements from `root` down to `target`, both included. */
  const pathTo = (
    root: FakeElement,
    target: FakeElement,
  ): FakeElement[] | undefined => {
    if (root === target) return [root];
    for (const child of root.children) {
      const path = pathTo(child, target);
      if (path) return [root, ...path];
    }
    return undefined;
  };

  /** Where the painter put `target` across the page: each stated `left` below the table, plus every ancestor's CSS left border. */
  const paintedPageX = (
    table: FakeElement,
    target: FakeElement,
    fragmentX: number,
  ): number => {
    const path = pathTo(table, target);
    if (!path) throw new Error("Expected the target inside the table");
    let x = fragmentX;
    for (const [index, element] of path.entries()) {
      if (index === 0) continue;
      x += Number.parseFloat(element.style["left"] || "0");
      const border = path[index - 1]?.style["borderLeft"];
      x += border && border !== "none" ? Number.parseFloat(border) : 0;
    }
    return x;
  };

  test.each([
    ["a borderless cell", undefined],
    [
      "a cell with a left border",
      { left: { width: 4, color: "#000000", style: "solid" as const } },
    ],
  ])(
    "paints a page-anchored float in %s at its page position",
    (_, borders) => {
      const table = renderFloatingImage(
        {
          kind: "image",
          src: "floating.png",
          width: 80,
          height: 30,
          displayMode: "float",
          wrapType: "inFront",
          layoutInCell: false,
          position: {
            horizontal: { relativeTo: "margin", posOffset: -457_200 },
            vertical: { relativeTo: "paragraph", posOffset: 0 },
          },
        },
        { pageGeometry, ...(borders ? { borders } : {}) },
      );

      const image = findByClass(
        table,
        LAYOUT_IMAGE_CLASSES.cellFloatingImage,
      ).at(0);
      if (!image) throw new Error("Expected a painted floating image");
      // -457,200 EMU is 48px left of the margin, wherever the cell sits.
      expect(paintedPageX(table, image, 196)).toBeCloseTo(
        pageGeometry.marginLeft - 48,
        6,
      );
    },
  );

  test("resolves default table-cell anchor offsets from the cell origin", () => {
    const table = renderFloatingImage(
      {
        kind: "image",
        src: "floating.png",
        width: 80,
        height: 30,
        displayMode: "float",
        wrapType: "inFront",
        position: {
          horizontal: { relativeTo: "margin", posOffset: -457_200 },
          vertical: { relativeTo: "paragraph", posOffset: 0 },
        },
      },
      { pageGeometry },
    );

    const image = findByClass(table, LAYOUT_IMAGE_CLASSES.cellFloatingImage).at(
      0,
    );
    expect(image?.style["left"]).toBe("-48px");
    expect(image?.style["top"]).toBe("0px");
  });

  test("applies crop and opacity attributes in the cell floating layer", () => {
    const table = renderFloatingImage({
      kind: "image",
      src: "cropped.png",
      width: 120,
      height: 40,
      displayMode: "float",
      wrapType: "inFront",
      cropLeft: 0.2,
      cropRight: 0.1,
      opacity: 0.6,
    });

    const container = findByClass(
      table,
      LAYOUT_IMAGE_CLASSES.cellFloatingImage,
    ).at(0);
    const image = container?.children.at(0);
    expect(container?.style["width"]).toBe("120px");
    expect(container?.style["height"]).toBe("40px");
    expect(container?.style["overflow"]).toBe("hidden");
    expect(Number.parseFloat(image?.style["width"] ?? "")).toBeCloseTo(
      (1 / 0.7) * 100,
      6,
    );
    expect(image?.style["opacity"]).toBe("0.6");
    expect(image?.style["objectFit"]).toBe("fill");
  });

  test("does not clip an uncropped image that only has opacity", () => {
    const table = renderFloatingImage({
      kind: "image",
      src: "transparent.png",
      width: 120,
      height: 40,
      displayMode: "float",
      wrapType: "inFront",
      opacity: 0.6,
      transform: "rotate(10deg)",
    });

    const container = findByClass(
      table,
      LAYOUT_IMAGE_CLASSES.cellFloatingImage,
    ).at(0);
    const image = container?.children.at(0);
    expect(container?.style["overflow"]).toBeUndefined();
    expect(container?.style["width"]).toBeUndefined();
    expect(image?.style["opacity"]).toBe("0.6");
  });
});

describe("renderTableFragment paragraph border groups", () => {
  const BORDERS = {
    top: { style: "solid", width: 1, color: "#000000" },
    bottom: { style: "solid", width: 1, color: "#000000" },
    between: { style: "dotted", width: 1, color: "#000000" },
  } as const;

  const borderedCellTable = (): {
    fragment: TableFragment;
    block: TableBlock;
    measure: TableMeasure;
  } => {
    const paragraph = (id: string, text: string) => ({
      kind: "paragraph" as const,
      id,
      runs: [{ kind: "text" as const, text }],
      attrs: { borders: { ...BORDERS } },
    });
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              blocks: [paragraph("p1", "One"), paragraph("p2", "Two")],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const cellMeasure = {
      blocks: [
        { kind: "paragraph" as const, lines: [], totalHeight: 20 },
        { kind: "paragraph" as const, lines: [], totalHeight: 20 },
      ],
      width: 100,
      height: 40,
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [{ cells: [cellMeasure], height: 40 }],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 40,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 100,
      height: 40,
      fromRow: 0,
      toRow: 1,
    };
    return { fragment, block, measure };
  };

  test("two identically bordered cell paragraphs draw one frame, not two", () => {
    withFakeTextMeasure(() => {
      const { fragment, block, measure } = borderedCellTable();
      const table = renderTableFragment(
        fragment,
        block,
        measure,
        renderContext,
        {
          document: fakeDocument,
          pageGeometry,
        },
      ) as unknown as FakeElement;

      const boxes = findByClass(table, "layout-paragraph-border");
      expect(boxes).toHaveLength(2);
      // First of the group: the frame's top rule, no closing rule.
      expect(boxes[0]?.style["borderTop"]).toContain("solid");
      expect(boxes[0]?.style["borderBottom"]).toBeUndefined();
      // Last of the group: the interior `w:between` rule on top, the frame's
      // bottom rule below. Painting `top` here would double the interior line.
      expect(boxes[1]?.style["borderTop"]).toContain("dotted");
      expect(boxes[1]?.style["borderBottom"]).toContain("solid");
    });
  });
});

describe("renderTableFragment vertical cell text", () => {
  const rotatedCellTable = (
    textDirection: NonNullable<TableCell["textDirection"]>,
  ): { fragment: TableFragment; block: TableBlock; measure: TableMeasure } => {
    const block: TableBlock = {
      kind: "table",
      id: "tbl",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              textDirection,
              blocks: [
                {
                  kind: "paragraph",
                  id: "p",
                  runs: [{ kind: "text", text: "Header" }],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [40],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [{ kind: "paragraph", lines: [], totalHeight: 20 }],
              width: 40,
              height: 120,
            },
          ],
          height: 120,
        },
      ],
      columnWidths: [40],
      totalWidth: 40,
      totalHeight: 120,
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl",
      x: 0,
      y: 0,
      width: 40,
      height: 120,
      fromRow: 0,
      toRow: 1,
    };
    return { fragment, block, measure };
  };

  const contentTransform = (
    textDirection: NonNullable<TableCell["textDirection"]>,
  ) => {
    let transform: string | undefined;
    withFakeTextMeasure(() => {
      const { fragment, block, measure } = rotatedCellTable(textDirection);
      const table = renderTableFragment(
        fragment,
        block,
        measure,
        renderContext,
        {
          document: fakeDocument,
          pageGeometry,
        },
      ) as unknown as FakeElement;
      transform = findByClass(table, TABLE_CLASS_NAMES.cellContent).at(0)
        ?.style["transform"];
    });
    return transform;
  };

  // Each flow is checked in both its spellings: ECMA-376 Part 4 §14.11.7 pairs
  // `tbRl` with `rl`, `btLr` with `lr` and `lrTb` with `tb`, so the two have to
  // turn together. `tb` used to turn clockwise and `rl` and `lr` not to turn at
  // all, which is the letters in the token rather than the flow it names.
  test("a top-to-bottom cell turns clockwise", () => {
    expect(contentTransform("tbRl")).toContain("rotate(90deg)");
    expect(contentTransform("rl")).toContain("rotate(90deg)");
    expect(contentTransform("tbRlV")).toContain("rotate(90deg)");
    expect(contentTransform("rlV")).toContain("rotate(90deg)");
    expect(contentTransform("tbLrV")).toContain("rotate(90deg)");
    expect(contentTransform("lrV")).toContain("rotate(90deg)");
  });

  test("a bottom-to-top cell turns counter-clockwise", () => {
    expect(contentTransform("btLr")).toContain("rotate(-90deg)");
    expect(contentTransform("lr")).toContain("rotate(-90deg)");
  });

  test("a horizontal cell is not turned", () => {
    expect(contentTransform("lrTb")).toBeUndefined();
    expect(contentTransform("tb")).toBeUndefined();
    expect(contentTransform("lrTbV")).toBeUndefined();
    expect(contentTransform("tbV")).toBeUndefined();
  });
});

describe("clipped split table fragment overflow", () => {
  const floatingImageRun = {
    kind: "image" as const,
    src: "data:image/png;base64,iVBORw0KGgo=",
    width: 40,
    height: 40,
    wrapType: "square" as const,
    position: {
      horizontal: { relativeTo: "column" as const, posOffset: 0 },
      vertical: { relativeTo: "paragraph" as const, posOffset: 0 },
    },
  };

  const makeSplitTableWithFloatingImage = (floatingRowIndex: 0 | 1) => {
    const plainCell = (id: string): TableCell => ({
      id,
      blocks: [
        {
          kind: "paragraph",
          id: `${id}-p`,
          runs: [{ kind: "text", text: "body" }],
        },
      ],
    });
    const floatingCell = (id: string): TableCell => ({
      id,
      blocks: [
        {
          kind: "paragraph",
          id: `${id}-p`,
          runs: [floatingImageRun],
        },
      ],
    });
    const block: TableBlock = {
      kind: "table",
      id: "tbl-split-float",
      columnWidths: [100],
      rows: [
        {
          id: "r0",
          cells: [
            floatingRowIndex === 0 ? floatingCell("c0") : plainCell("c0"),
          ],
        },
        {
          id: "r1",
          cells: [
            floatingRowIndex === 1 ? floatingCell("c1") : plainCell("c1"),
          ],
        },
      ],
    };
    const measure: TableMeasure = {
      kind: "table",
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 200,
      rows: [
        {
          height: 120,
          cells: [
            {
              width: 100,
              height: 120,
              blocks: [{ kind: "paragraph", lines: [], totalHeight: 120 }],
            },
          ],
        },
        {
          height: 80,
          cells: [
            {
              width: 100,
              height: 80,
              blocks: [{ kind: "paragraph", lines: [], totalHeight: 80 }],
            },
          ],
        },
      ],
    };
    const fragment: TableFragment = {
      kind: "table",
      blockId: "tbl-split-float",
      x: 0,
      y: 0,
      width: 100,
      height: 60,
      fromRow: 0,
      toRow: 1,
      bottomClip: 60,
    };
    return { block, measure, fragment };
  };

  test("clips a split fragment when floating content is only in a row on another page", () => {
    let overflow: string | undefined;
    withFakeTextMeasure(() => {
      const { block, measure, fragment } = makeSplitTableWithFloatingImage(1);
      const table = renderTableFragment(
        fragment,
        block,
        measure,
        renderContext,
        { document: fakeDocument, pageGeometry },
      ) as unknown as FakeElement;
      overflow = table.style["overflow"];
    });
    expect(overflow).toBe("hidden");
  });

  test("keeps overflow visible when the split row itself contains a floating image", () => {
    let overflow: string | undefined;
    withFakeTextMeasure(() => {
      const { block, measure, fragment } = makeSplitTableWithFloatingImage(0);
      const table = renderTableFragment(
        fragment,
        block,
        measure,
        renderContext,
        { document: fakeDocument, pageGeometry },
      ) as unknown as FakeElement;
      overflow = table.style["overflow"];
    });
    expect(overflow).toBe("visible");
  });
});
