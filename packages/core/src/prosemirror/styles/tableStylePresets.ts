import type { TableStyleCommand } from "../extensions/types";

export type TableStylePreset = Omit<TableStyleCommand, "styleId"> & {
  id: string;
  name: string;
};

const border1 = (rgb: string) => ({
  style: "single" as const,
  size: 4,
  color: { rgb },
});

const gridBorders = (rgb: string) => ({
  top: border1(rgb),
  bottom: border1(rgb),
  left: border1(rgb),
  right: border1(rgb),
  insideH: border1(rgb),
  insideV: border1(rgb),
});
const headerLook = () => ({
  firstRow: true,
  lastRow: false,
  noHBand: true,
  noVBand: true,
});
const bandedLook = () => ({ ...headerLook(), noHBand: false });
const coloredHeader = (backgroundColor: string) => ({
  bold: true,
  color: "#FFFFFF",
  backgroundColor,
});

export const TABLE_GRID_ID = "TableGrid";
export const BUILTIN_TABLE_STYLES: readonly TableStylePreset[] = [
  {
    id: "TableNormal",
    name: "Normal Table",
    look: { firstRow: false, lastRow: false, noHBand: true, noVBand: true },
  },
  {
    id: TABLE_GRID_ID,
    name: "Table Grid",
    tableBorders: gridBorders("000000"),
    look: { firstRow: false, lastRow: false, noHBand: true, noVBand: true },
  },
  {
    id: "TableGridLight",
    name: "Grid Table Light",
    tableBorders: gridBorders("BFBFBF"),
    look: headerLook(),
    conditionals: {
      firstRow: { bold: true, borders: { bottom: border1("000000") } },
    },
  },
  {
    id: "PlainTable1",
    name: "Plain Table 1",
    tableBorders: {
      top: border1("BFBFBF"),
      bottom: border1("BFBFBF"),
      insideH: border1("BFBFBF"),
    },
    look: headerLook(),
    conditionals: { firstRow: { bold: true } },
  },
  {
    id: "PlainTable2",
    name: "Plain Table 2",
    look: bandedLook(),
    conditionals: {
      firstRow: { bold: true, borders: { bottom: border1("7F7F7F") } },
      band1Horz: { backgroundColor: "#F2F2F2" },
    },
  },
  {
    id: "PlainTable3",
    name: "Plain Table 3",
    look: bandedLook(),
    conditionals: {
      firstRow: coloredHeader("#A5A5A5"),
      band1Horz: { backgroundColor: "#E7E7E7" },
    },
  },
  {
    id: "PlainTable4",
    name: "Plain Table 4",
    look: bandedLook(),
    conditionals: {
      firstRow: coloredHeader("#000000"),
      band1Horz: { backgroundColor: "#F2F2F2" },
    },
  },
  {
    id: "GridTable1Light-Accent1",
    name: "Grid Table 1 Light Accent 1",
    tableBorders: gridBorders("B4C6E7"),
    look: headerLook(),
    conditionals: {
      firstRow: { bold: true, borders: { bottom: border1("4472C4") } },
    },
  },
  {
    id: "GridTable4-Accent1",
    name: "Grid Table 4 Accent 1",
    tableBorders: gridBorders("4472C4"),
    look: bandedLook(),
    conditionals: {
      firstRow: coloredHeader("#4472C4"),
      band1Horz: { backgroundColor: "#D6E4F0" },
    },
  },
  {
    id: "GridTable5Dark-Accent1",
    name: "Grid Table 5 Dark Accent 1",
    tableBorders: gridBorders("FFFFFF"),
    look: bandedLook(),
    conditionals: {
      firstRow: coloredHeader("#4472C4"),
      band1Horz: { backgroundColor: "#D6E4F0" },
      band2Horz: { backgroundColor: "#B4C6E7" },
    },
  },
  {
    id: "ListTable3-Accent2",
    name: "List Table 3 Accent 2",
    tableBorders: {
      top: border1("ED7D31"),
      bottom: border1("ED7D31"),
    },
    look: bandedLook(),
    conditionals: {
      firstRow: coloredHeader("#ED7D31"),
      band1Horz: { backgroundColor: "#FBE4D5" },
    },
  },
  {
    id: "ListTable4-Accent3",
    name: "List Table 4 Accent 3",
    tableBorders: {
      top: border1("A5A5A5"),
      bottom: border1("A5A5A5"),
      insideH: border1("A5A5A5"),
    },
    look: bandedLook(),
    conditionals: {
      firstRow: coloredHeader("#A5A5A5"),
      band1Horz: { backgroundColor: "#EDEDED" },
    },
  },
  {
    id: "GridTable4-Accent5",
    name: "Grid Table 4 Accent 5",
    tableBorders: gridBorders("5B9BD5"),
    look: bandedLook(),
    conditionals: {
      firstRow: coloredHeader("#5B9BD5"),
      band1Horz: { backgroundColor: "#DEEAF6" },
    },
  },
  {
    id: "GridTable4-Accent6",
    name: "Grid Table 4 Accent 6",
    tableBorders: gridBorders("70AD47"),
    look: bandedLook(),
    conditionals: {
      firstRow: coloredHeader("#70AD47"),
      band1Horz: { backgroundColor: "#E2EFDA" },
    },
  },
];
