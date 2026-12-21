import type { CellMargins } from "../types/document";

// Newly authored tables have a generous inset on purpose. It belongs in the
// exported table style, never in the fallback used for imported packages.
export const normalTableCellMargins = (): CellMargins => ({
  top: { type: "dxa", value: 0 },
  bottom: { type: "dxa", value: 0 },
  left: { type: "dxa", value: 108 },
  right: { type: "dxa", value: 108 },
});
