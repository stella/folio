import { describe, expect, test } from "bun:test";
import { Window } from "happy-dom";
import {
  DOMParser,
  DOMSerializer,
  type Node as PMNode,
} from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";
import type { Transaction } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";

import { itemAt } from "../../../../../../test/itemAt";
import { standaloneTableRowsFromProseMirror } from "../../conversion/fromProseDoc";
import { schema, singletonManager } from "../../schema";
import { goToNextCell, goToPrevCell } from "./TableExtension";

const parseWithWindow = (window: Window, host: globalThis.Element): PMNode => {
  const originalHTMLElement = globalThis.HTMLElement;
  Object.defineProperty(globalThis, "HTMLElement", {
    configurable: true,
    value: window.HTMLElement,
  });
  try {
    return DOMParser.fromSchema(schema).parse(host);
  } finally {
    if (originalHTMLElement) {
      Object.defineProperty(globalThis, "HTMLElement", {
        configurable: true,
        value: originalHTMLElement,
      });
    } else {
      Reflect.deleteProperty(globalThis, "HTMLElement");
    }
  }
};

const createTableStateWithNullBorders = () => {
  const doc = schema.node("doc", null, [
    schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { borders: null }, [
          schema.node("paragraph", null, [schema.text("A")]),
        ]),
        schema.node("tableCell", { borders: null }, [
          schema.node("paragraph", null, [schema.text("B")]),
        ]),
      ]),
    ]),
  ]);

  const cursorPos = { value: null as number | null };
  doc.descendants((node, pos) => {
    if (cursorPos.value !== null || node.text !== "A") {
      return;
    }
    cursorPos.value = pos;
    return false;
  });

  if (cursorPos.value === null) {
    throw new Error("Expected table cell text position");
  }

  return EditorState.create({
    doc,
    schema,
    selection: TextSelection.create(doc, cursorPos.value),
  });
};

const runTableCommand = (
  state: EditorState,
  commandName: string,
  ...values: unknown[]
) => {
  const commandFactory = singletonManager.getCommand(commandName);
  if (!commandFactory) {
    throw new Error(`Missing command: ${commandName}`);
  }

  let nextState = state;
  const handled = commandFactory(...values)(state, (tr: Transaction) => {
    nextState = state.apply(tr);
  });

  expect(handled).toBe(true);
  return nextState;
};

const tableCommandHandled = (
  state: EditorState,
  commandName: string,
): boolean => {
  const commandFactory = singletonManager.getCommand(commandName);
  if (!commandFactory) {
    throw new Error(`Missing command: ${commandName}`);
  }
  return commandFactory()(state);
};

const createOmittedGridSlotTableState = (selectedText = "Authored A") => {
  const doc = schema.node("doc", null, [
    schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 1, _omittedGridSlot: "before" }, [
          schema.node("paragraph"),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Authored A")]),
        ]),
        schema.node("tableCell", { colspan: 1, _omittedGridSlot: "after" }, [
          schema.node("paragraph"),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 1, _omittedGridSlot: "before" }, [
          schema.node("paragraph"),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Authored B")]),
        ]),
        schema.node("tableCell", { colspan: 1, _omittedGridSlot: "after" }, [
          schema.node("paragraph"),
        ]),
      ]),
    ]),
  ]);
  const textPosition = { value: null as number | null };
  doc.descendants((node, pos) => {
    if (textPosition.value === null && node.text === selectedText) {
      textPosition.value = pos;
    }
  });
  if (textPosition.value === null) {
    throw new Error("Expected authored table cell text");
  }
  return EditorState.create({
    doc,
    schema,
    selection: TextSelection.create(doc, textPosition.value),
  });
};

describe("table cell block content", () => {
  test.each(["tableCell", "tableHeader"] as const)(
    "accepts a blockSdt in a %s",
    (cellType) => {
      const control = schema.node("blockSdt", { tag: "cell-control" }, [
        schema.node("paragraph", null, [schema.text("controlled")]),
      ]);

      expect(schema.node(cellType, null, [control]).firstChild?.type.name).toBe(
        "blockSdt",
      );
    },
  );
});

describe("omitted table grid slots", () => {
  test.each([
    "addRowAbove",
    "addRowBelow",
    "deleteRow",
    "addColumnLeft",
    "addColumnRight",
    "deleteColumn",
  ])("offers %s on a table with omitted slots", (command) => {
    expect(
      tableCommandHandled(createOmittedGridSlotTableState(), command),
    ).toBe(true);
  });

  test.each(["addRowAbove", "addRowBelow"])(
    "%s gives the new row real cells where the row beside it omits",
    (command) => {
      const state = runTableCommand(createOmittedGridSlotTableState(), command);
      const table = state.doc.child(0);
      const newRow = table.child(command === "addRowAbove" ? 0 : 1);
      newRow.forEach((cell) => {
        expect(cell.attrs["_omittedGridSlot"]).toBeNull();
        expect(cell.attrs["colspan"]).toBe(1);
      });
    },
  );

  test.each([
    { command: goToNextCell(), from: "Authored A", to: "Authored B" },
    { command: goToPrevCell(), from: "Authored B", to: "Authored A" },
  ])(
    "skips omitted slots when navigating from $from to $to",
    ({ command, from, to }) => {
      const state = createOmittedGridSlotTableState(from);
      let nextState = state;

      expect(
        command(state, (tr) => {
          nextState = state.apply(tr);
        }),
      ).toBe(true);

      const { $from } = nextState.selection;
      const selectedCell = Array.from(
        { length: $from.depth },
        (_, index) => $from.depth - index,
      )
        .map((depth) => $from.node(depth))
        .find((node) => node.type.name === "tableCell");
      expect(selectedCell?.textContent).toBe(to);
      expect(selectedCell?.attrs["_omittedGridSlot"]).toBeNull();
    },
  );
});

describe("splitting a cell with a DOCX identifier", () => {
  test("keeps the identifier only on the surviving source cell", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node(
            "tableCell",
            { colspan: 2, _docxCellId: "authored-cell" },
            [schema.node("paragraph", null, [schema.text("Authored")])],
          ),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, 4),
    });

    const split = runTableCommand(state, "splitCell");
    const row = split.doc.child(0).child(0);

    expect(row.childCount).toBe(2);
    expect(row.child(0).attrs["_docxCellId"]).toBe("authored-cell");
    expect(row.child(1).attrs["_docxCellId"]).toBeNull();
  });
});

describe("omitted table grid slots in nested tables", () => {
  test("does not let a nested placeholder disable outer-table commands", () => {
    const nestedTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { _omittedGridSlot: "before" }, [
          schema.node("paragraph"),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Nested")]),
        ]),
      ]),
    ]);
    const outerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Outer")]),
          nestedTable,
        ]),
      ]),
    ]);
    const doc = schema.node("doc", null, [outerTable]);
    let outerTextPos: number | null = null;
    doc.descendants((node, pos) => {
      if (outerTextPos === null && node.text === "Outer") {
        outerTextPos = pos;
      }
    });
    if (outerTextPos === null) {
      throw new Error("Expected outer table text");
    }

    const state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, outerTextPos),
    });
    expect(tableCommandHandled(state, "addRowBelow")).toBe(true);
  });
});

describe("omitted table grid slot DOM round trips", () => {
  test.each(["tableCell", "tableHeader"] as const)(
    "preserves a %s placeholder through a clipboard-style DOM round trip",
    (cellType) => {
      const window = new Window();
      const document = window.document as unknown as globalThis.Document;
      const cell = schema.node(cellType, { _omittedGridSlot: "after" }, [
        schema.node("paragraph"),
      ]);
      const source = schema.node("doc", null, [
        schema.node("table", null, [schema.node("tableRow", null, [cell])]),
      ]);
      const host = document.createElement("div");
      host.append(
        DOMSerializer.fromSchema(schema).serializeFragment(source.content, {
          document,
        }),
      );

      const renderedCell = host.querySelector("td, th");
      expect(renderedCell?.getAttribute("data-omitted-grid-slot")).toBe(
        "after",
      );

      const reparsed = parseWithWindow(window, host);
      expect(
        reparsed.child(0).child(0).child(0).attrs["_omittedGridSlot"],
      ).toBe("after");
    },
  );

  test.each(["td", "th"] as const)(
    "does not restore a %s placeholder marker on authored content",
    (cellTag) => {
      const window = new Window();
      const document = window.document;
      const host = document.createElement("div");
      host.innerHTML = `<table><tbody><tr><${cellTag} data-omitted-grid-slot="before"><p>Authored</p></${cellTag}></tr></tbody></table>`;

      const reparsed = parseWithWindow(window, host);
      expect(
        reparsed.child(0).child(0).child(0).attrs["_omittedGridSlot"],
      ).toBeNull();
    },
  );
});

const firstTableCell = (doc: PMNode) => {
  const cell = { value: null as PMNode | null };
  doc.descendants((node) => {
    if (cell.value !== null || node.type.name !== "tableCell") {
      return;
    }
    cell.value = node;
    return false;
  });

  if (cell.value === null) {
    throw new Error("Expected table cell");
  }

  return cell.value;
};

describe("table border commands", () => {
  test("setTableBorderColor creates borders on a cell with null borders", () => {
    const state = runTableCommand(
      createTableStateWithNullBorders(),
      "setTableBorderColor",
      "#336699",
    );

    expect(firstTableCell(state.doc).attrs["borders"]).toMatchObject({
      bottom: { color: { rgb: "336699" }, size: 4, style: "single" },
      left: { color: { rgb: "336699" }, size: 4, style: "single" },
      right: { color: { rgb: "336699" }, size: 4, style: "single" },
      top: { color: { rgb: "336699" }, size: 4, style: "single" },
    });
  });

  test("setTableBorderWidth creates borders on a cell with null borders", () => {
    const state = runTableCommand(
      createTableStateWithNullBorders(),
      "setTableBorderWidth",
      12,
    );

    expect(firstTableCell(state.doc).attrs["borders"]).toMatchObject({
      bottom: { color: { rgb: "000000" }, size: 12, style: "single" },
      left: { color: { rgb: "000000" }, size: 12, style: "single" },
      right: { color: { rgb: "000000" }, size: 12, style: "single" },
      top: { color: { rgb: "000000" }, size: 12, style: "single" },
    });
  });

  test("setCellBorder creates a single border on a cell with null borders", () => {
    const state = runTableCommand(
      createTableStateWithNullBorders(),
      "setCellBorder",
      "left",
      { color: { rgb: "AA0000" }, size: 8, style: "single" },
      false,
    );

    expect(firstTableCell(state.doc).attrs["borders"]).toMatchObject({
      left: { color: { rgb: "AA0000" }, size: 8, style: "single" },
    });
  });

  test("setAllTableBorders creates borders on a cell with null borders", () => {
    const state = runTableCommand(
      createTableStateWithNullBorders(),
      "setAllTableBorders",
      {
        color: { rgb: "00AA00" },
        size: 6,
        style: "single",
      },
    );

    expect(firstTableCell(state.doc).attrs["borders"]).toMatchObject({
      bottom: { color: { rgb: "00AA00" }, size: 6, style: "single" },
      left: { color: { rgb: "00AA00" }, size: 6, style: "single" },
      right: { color: { rgb: "00AA00" }, size: 6, style: "single" },
      top: { color: { rgb: "00AA00" }, size: 6, style: "single" },
    });
  });
});

const createRowTable = (rowCount: number): EditorState => {
  const rows = Array.from({ length: rowCount }, (_, i) =>
    schema.node("tableRow", null, [
      schema.node("tableCell", { borders: null }, [
        schema.node("paragraph", null, [schema.text(`R${i}`)]),
      ]),
    ]),
  );
  const doc = schema.node("doc", null, [schema.node("table", null, rows)]);
  return EditorState.create({
    doc,
    schema,
    selection: TextSelection.create(doc, 1),
  });
};

const cellPositions = (doc: PMNode): number[] => {
  const positions: number[] = [];
  doc.descendants((node, pos) => {
    if (node.type.name === "tableCell") {
      positions.push(pos);
    }
  });
  return positions;
};

const countNodes = (doc: PMNode, typeName: string): number => {
  let count = 0;
  doc.descendants((node) => {
    if (node.type.name === typeName) {
      count += 1;
    }
  });
  return count;
};

const selectCells = (
  state: EditorState,
  anchorCellPos: number,
  headCellPos: number,
): EditorState =>
  state.apply(
    state.tr.setSelection(
      CellSelection.create(state.doc, anchorCellPos, headCellPos),
    ),
  );

// eigenpal/docx-editor#783 — deleting a table row must remove every row a
// CellSelection spans (not just the anchor row), and drop the whole table when
// the selection covers all rows. (Folio has no tracked table-row deletion, so
// only the plain path is ported.)
describe("deleteRow with a multi-row CellSelection (#783)", () => {
  test("deletes every row the selection spans", () => {
    let state = createRowTable(3);
    const cells = cellPositions(state.doc);
    state = selectCells(state, cells[0]!, cells[1]!); // rows 0 and 1
    state = runTableCommand(state, "deleteRow");

    expect(countNodes(state.doc, "tableRow")).toBe(1);
    expect(countNodes(state.doc, "table")).toBe(1);
  });

  test("drops the whole table when the selection covers all rows", () => {
    let state = createRowTable(2);
    const cells = cellPositions(state.doc);
    state = selectCells(state, cells[0]!, cells[1]!); // all rows
    state = runTableCommand(state, "deleteRow");

    expect(countNodes(state.doc, "table")).toBe(0);
  });

  test("replaces a sole table with an empty paragraph instead of emptying the doc", () => {
    // The doc holds only the table; deleting every row must keep a valid block
    // (an empty doc violates the `block+` schema) rather than a bare delete.
    let state = createRowTable(2);
    const cells = cellPositions(state.doc);
    state = selectCells(state, cells[0]!, cells[1]!);
    state = runTableCommand(state, "deleteRow");

    expect(countNodes(state.doc, "table")).toBe(0);
    expect(countNodes(state.doc, "paragraph")).toBe(1);
    expect(state.doc.childCount).toBe(1);
    expect(() => state.doc.check()).not.toThrow();
  });

  test("adjusts a spanning cell's rowspan when one of its rows is deleted", () => {
    // row0: [A (rowspan 2), B]   row1: [C]   row2: [D, E]
    // A spans rows 0-1; deleting row 1 must reduce A's rowspan to 1, not orphan it.
    const cell = (text: string, attrs: Record<string, unknown> = {}) =>
      schema.node("tableCell", { borders: null, ...attrs }, [
        schema.node("paragraph", null, [schema.text(text)]),
      ]);
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [cell("A", { rowspan: 2 }), cell("B")]),
        schema.node("tableRow", null, [cell("C")]),
        schema.node("tableRow", null, [cell("D"), cell("E")]),
      ]),
    ]);
    // Caret inside C (row 1).
    let cPos = 0;
    doc.descendants((node, pos) => {
      if (cPos === 0 && node.isText && node.text === "C") {
        cPos = pos;
      }
    });
    let state = EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, cPos),
    });
    state = runTableCommand(state, "deleteRow");

    expect(countNodes(state.doc, "tableRow")).toBe(2);
    let spanningCell: PMNode | null = null;
    state.doc.descendants((node) => {
      if (node.type.name === "tableCell" && node.textContent === "A") {
        spanningCell = node;
      }
    });
    expect(spanningCell).not.toBeNull();
    expect((spanningCell as unknown as PMNode).attrs["rowspan"]).toBe(1);
  });
});

describe("table border presets", () => {
  const firstTable = (doc: PMNode) => {
    const table = { value: null as PMNode | null };
    doc.descendants((node) => {
      if (table.value !== null || node.type.name !== "table") {
        return;
      }
      table.value = node;
      return false;
    });

    if (table.value === null) {
      throw new Error("Expected table");
    }

    return table.value;
  };

  const allCells = (doc: PMNode) => {
    const cells: PMNode[] = [];
    doc.descendants((node) => {
      if (node.type.name === "tableCell") {
        cells.push(node);
      }
      return true;
    });
    return cells;
  };

  const wordDefaultBorder = {
    style: "single",
    size: 4,
    space: 0,
    color: { auto: true },
  };

  test("'all' sets w:tblBorders on the table and bakes every cell", () => {
    const state = runTableCommand(
      createTableStateWithNullBorders(),
      "setTableBorderPreset",
      "all",
    );

    expect(firstTable(state.doc).attrs["borders"]).toEqual({
      top: wordDefaultBorder,
      bottom: wordDefaultBorder,
      left: wordDefaultBorder,
      right: wordDefaultBorder,
      insideH: wordDefaultBorder,
      insideV: wordDefaultBorder,
    });

    const cells = allCells(state.doc);
    expect(cells.length).toBe(2);
    for (const cell of cells) {
      expect(cell.attrs["borders"]).toEqual({
        top: wordDefaultBorder,
        bottom: wordDefaultBorder,
        left: wordDefaultBorder,
        right: wordDefaultBorder,
      });
    }
  });

  test("'none' replaces existing borders with explicit none on all sides", () => {
    const withBorders = runTableCommand(
      createTableStateWithNullBorders(),
      "setTableBorderPreset",
      "all",
    );
    const state = runTableCommand(withBorders, "setTableBorderPreset", "none");

    const none = { style: "none" };
    expect(firstTable(state.doc).attrs["borders"]).toEqual({
      top: none,
      bottom: none,
      left: none,
      right: none,
      insideH: none,
      insideV: none,
    });
    for (const cell of allCells(state.doc)) {
      expect(cell.attrs["borders"]).toEqual({
        top: none,
        bottom: none,
        left: none,
        right: none,
      });
    }
  });
});

const createGridTable = (
  rowCount: number,
  colCount: number,
  caretCol: number,
): EditorState => {
  const rows = Array.from({ length: rowCount }, (_row, r) =>
    schema.node(
      "tableRow",
      null,
      Array.from({ length: colCount }, (_col, c) =>
        schema.node("tableCell", { borders: null }, [
          schema.node("paragraph", null, [schema.text(`R${r}C${c}`)]),
        ]),
      ),
    ),
  );
  const doc = schema.node("doc", null, [schema.node("table", null, rows)]);

  const caretText = `R0C${caretCol}`;
  let caretPos: number | null = null;
  doc.descendants((node, pos) => {
    if (caretPos === null && node.isText && node.text === caretText) {
      caretPos = pos;
    }
  });
  if (caretPos === null) {
    throw new Error(`Expected caret text ${caretText}`);
  }

  return EditorState.create({
    doc,
    schema,
    selection: TextSelection.create(doc, caretPos),
  });
};

const rowCellCounts = (doc: PMNode): number[] => {
  const counts: number[] = [];
  doc.descendants((node) => {
    if (node.type.name !== "tableRow") {
      return true;
    }
    let cells = 0;
    node.forEach((child) => {
      if (
        child.type.name === "tableCell" ||
        child.type.name === "tableHeader"
      ) {
        cells += 1;
      }
    });
    counts.push(cells);
    return false;
  });
  return counts;
};

// A collapsed-caret column insert must add exactly one column to every row. The
// command builds insert positions against the original table while the
// transaction grows, so positions must be mapped through `tr.mapping` (or the
// inserts batched right-to-left); otherwise later rows' cells land in earlier
// rows and the table gains several columns instead of one.
describe("addColumn position mapping (collapsed caret)", () => {
  test("addColumnRight inserts exactly one column, uniformly across every row", () => {
    let state = createGridTable(3, 3, 0);
    expect(rowCellCounts(state.doc)).toEqual([3, 3, 3]);

    state = runTableCommand(state, "addColumnRight");

    expect(rowCellCounts(state.doc)).toEqual([4, 4, 4]);
  });

  test("addColumnRight from the last column appends one trailing column to every row", () => {
    let state = createGridTable(3, 3, 2);

    state = runTableCommand(state, "addColumnRight");

    expect(rowCellCounts(state.doc)).toEqual([4, 4, 4]);
  });

  test("addColumnLeft inserts exactly one column, uniformly across every row", () => {
    let state = createGridTable(3, 3, 1);

    state = runTableCommand(state, "addColumnLeft");

    expect(rowCellCounts(state.doc)).toEqual([4, 4, 4]);
  });
});

// Pasted table cells carry their background color as `data-bgcolor` (our own
// round-trip marker, written by tableCellSpec.toDOM) so it survives a
// paste that goes through the browser's clipboard HTML rather than our own
// serializer. Unlike `element.style.backgroundColor`, which the CSSOM
// already normalizes to a real color, `dataset` is read back as opaque
// text — a crafted clipboard payload can put anything there, including a
// CSS `url(...)` fragment. `parseCellAttrsFromDOM` must reject a value
// that isn't a real hex color rather than trusting it into
// `background-color: #${backgroundColor}` at render time.
describe("table cell paste — dataset.bgcolor validation", () => {
  const fakeCellElement = (bgcolor: string) =>
    ({
      style: {
        borderTopStyle: "",
        borderTopColor: "",
        borderTopWidth: "",
        borderBottomStyle: "",
        borderBottomColor: "",
        borderBottomWidth: "",
        borderLeftStyle: "",
        borderLeftColor: "",
        borderLeftWidth: "",
        borderRightStyle: "",
        borderRightColor: "",
        borderRightWidth: "",
        paddingTop: "",
        paddingRight: "",
        paddingBottom: "",
        paddingLeft: "",
        verticalAlign: "",
        backgroundColor: "",
      },
      dataset: { bgcolor },
      getAttribute: () => null,
    }) as unknown as HTMLElement;

  const getCellAttrs = (bgcolor: string): Record<string, unknown> => {
    const rule = schema.nodes["tableCell"]?.spec.parseDOM?.[0];
    // `rule.tag` is the ParseRule union's discriminant (TagParseRule.tag is a
    // required string; StyleParseRule.tag is always undefined) — narrowing
    // on it is what lets TS accept an HTMLElement argument to `getAttrs`.
    if (!rule?.tag || !rule.getAttrs) {
      throw new Error("Expected tableCell parseDOM tag rule with getAttrs");
    }
    const attrs = rule.getAttrs(fakeCellElement(bgcolor));
    if (!attrs) {
      throw new Error("Expected getAttrs to return an attrs object");
    }
    return attrs as Record<string, unknown>;
  };

  test("rejects a dataset.bgcolor carrying a CSS url() payload", () => {
    const attrs = getCellAttrs("FFFFFF 0,red 1px),url(//x)");
    expect(attrs["backgroundColor"]).toBeUndefined();
  });

  test("accepts a valid 6-digit hex dataset.bgcolor", () => {
    const attrs = getCellAttrs("336699");
    expect(attrs["backgroundColor"]).toBe("336699");
  });
});

describe("inserting a row through a vertical merge", () => {
  const cell = (text: string, attrs: Record<string, unknown> = {}) =>
    schema.node("tableCell", attrs, [
      schema.node("paragraph", null, [schema.text(text)]),
    ]);

  /**
   * Two columns, three rows; column 0 is one cell merged across all three, so
   * rows 1 and 2 carry a single cell each — the `w:vMerge="continue"` shape.
   */
  const mergedColumnState = (caretText: string) => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          cell("merged", { rowspan: 3 }),
          cell("r0"),
        ]),
        schema.node("tableRow", null, [cell("r1")]),
        schema.node("tableRow", null, [cell("r2")]),
      ]),
    ]);

    const caret = { value: null as number | null };
    doc.descendants((node, pos) => {
      if (caret.value !== null || node.text !== caretText) {
        return;
      }
      caret.value = pos;
      return false;
    });
    if (caret.value === null) {
      throw new Error(`Expected a cell containing ${caretText}`);
    }

    return EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, caret.value),
    });
  };

  const tableOf = (doc: PMNode) => {
    const table = { value: null as PMNode | null };
    doc.descendants((node) => {
      if (table.value !== null || node.type.name !== "table") {
        return;
      }
      table.value = node;
      return false;
    });
    if (table.value === null) {
      throw new Error("Expected a table");
    }
    return table.value;
  };

  test("a merge spanning the boundary grows instead of gaining a stray cell", () => {
    const state = runTableCommand(mergedColumnState("r1"), "addRowBelow");
    const table = tableOf(state.doc);

    expect(table.childCount).toBe(4);
    expect(table.child(0).child(0).attrs["rowspan"]).toBe(4);
    // The boundary opens only column 1, so the inserted row carries one cell.
    expect(table.child(2).childCount).toBe(1);
  });

  test("a boundary outside the merge still gets a full row", () => {
    const state = runTableCommand(mergedColumnState("r2"), "addRowBelow");
    const table = tableOf(state.doc);

    expect(table.childCount).toBe(4);
    expect(table.child(0).child(0).attrs["rowspan"]).toBe(3);
    expect(table.child(3).childCount).toBe(2);
  });

  test("inserting above the first row does not extend the merge", () => {
    const state = runTableCommand(mergedColumnState("r0"), "addRowAbove");
    const table = tableOf(state.doc);

    expect(table.childCount).toBe(4);
    expect(table.child(0).childCount).toBe(2);
    expect(table.child(1).child(0).attrs["rowspan"]).toBe(3);
  });
});

/**
 * Applying a style is the one editor action that decides a `w:tblLook`, so it
 * is where the write policy lives: state each region as a flag, and leave
 * `w:val` as the author wrote it.
 */
describe("applyTableStyle records the look it paints", () => {
  const tableWithLook = (look: unknown): EditorState => {
    const doc = schema.node("doc", null, [
      schema.node("table", { look }, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("A")]),
          ]),
        ]),
      ]),
    ]);
    const cursor = { value: null as number | null };
    doc.descendants((node, pos) => {
      if (cursor.value !== null || node.text !== "A") {
        return;
      }
      cursor.value = pos;
      return false;
    });
    if (cursor.value === null) {
      throw new Error("Expected table cell text position");
    }
    return EditorState.create({
      doc,
      schema,
      selection: TextSelection.create(doc, cursor.value),
    });
  };

  const lookAfterApply = (look: unknown, style: unknown): unknown =>
    runTableCommand(tableWithLook(look), "applyTableStyle", style).doc.child(0)
      .attrs["look"];

  test("states every region, including the ones the style turns off", () => {
    expect(
      lookAfterApply(undefined, {
        styleId: "Banded",
        look: { firstRow: true, lastCol: true },
      }),
    ).toEqual({
      firstRow: true,
      lastRow: false,
      firstColumn: false,
      lastColumn: true,
      noHBand: false,
      noVBand: false,
    });
  });

  test("leaves w:val as the author wrote it", () => {
    // The style names no look, so the command's own fallback applies: first
    // row on, horizontal banding on, no vertical bands.
    expect(
      lookAfterApply({ val: "04A0", firstRow: true }, { styleId: "Banded" }),
    ).toEqual({
      val: "04A0",
      firstRow: true,
      lastRow: false,
      firstColumn: false,
      lastColumn: false,
      noHBand: false,
      noVBand: true,
    });
  });
});

describe.each(["addRowAbove", "addRowBelow"])("%s row sizing", (command) => {
  test.each([
    {
      name: "automatic",
      attrs: {
        height: null,
        heightRule: null,
        _resolvedHeight: null,
        _resolvedHeightRule: null,
      },
    },
    {
      name: "inherited",
      attrs: {
        height: null,
        heightRule: null,
        _resolvedHeight: 720,
        _resolvedHeightRule: "exact",
      },
    },
    {
      name: "direct",
      attrs: {
        height: 480,
        heightRule: "exact",
        _resolvedHeight: null,
        _resolvedHeightRule: null,
      },
    },
  ])("keeps the neighbour's $name height", ({ attrs }) => {
    const state = createTableStateWithNullBorders();
    const styled = state.apply(state.tr.setNodeMarkup(1, undefined, attrs));
    const edited = runTableCommand(styled, command);
    const table = edited.doc.child(0);
    expect(table.childCount).toBe(2);
    const index = command === "addRowAbove" ? 0 : 1;
    expect(table.child(index).attrs).toMatchObject(attrs);
    const { formatting } = itemAt(
      standaloneTableRowsFromProseMirror(table),
      index,
    );
    expect(formatting?.height?.value).toBe(attrs.height ?? undefined);
    expect(formatting?.heightRule).toBe(attrs.heightRule ?? undefined);
  });
});
