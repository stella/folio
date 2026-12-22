import {
  BUILTIN_TABLE_STYLES,
  type TableStylePreset,
} from "@stll/folio-core/prosemirror";
import type { Style } from "@stll/folio-core/types/document";

export type { TableStylePreset };

/** Get a built-in style preset by ID. */
export const getBuiltinTableStyle = (
  styleId: string,
): TableStylePreset | undefined =>
  BUILTIN_TABLE_STYLES.find((s) => s.id === styleId);

/** Convert a document Style (from styles.xml) to a TableStylePreset. */
export const documentStyleToPreset = (style: Style): TableStylePreset => {
  const preset: TableStylePreset = {
    id: style.styleId,
    name: style.name ?? style.styleId,
    look: { firstRow: true, lastRow: false, noHBand: false, noVBand: true },
  };

  if (style.tblPr?.borders) {
    const b = style.tblPr.borders;
    preset.tableBorders = {};
    for (const side of [
      "top",
      "bottom",
      "left",
      "right",
      "insideH",
      "insideV",
    ] as const) {
      const bs = b[side];
      if (bs) {
        preset.tableBorders[side] = {
          style: bs.style,
          ...(bs.size !== undefined ? { size: bs.size } : {}),
          ...(bs.color?.rgb ? { color: { rgb: bs.color.rgb } } : {}),
        };
      }
    }
  }

  if (style.tblStylePr) {
    preset.conditionals = {};
    for (const cond of style.tblStylePr) {
      const entry: NonNullable<TableStylePreset["conditionals"]>[string] = {};
      if (cond.tcPr?.shading?.fill?.rgb) {
        entry.backgroundColor = `#${cond.tcPr.shading.fill.rgb}`;
      }
      if (cond.tcPr?.borders) {
        entry.borders = {};
        for (const side of ["top", "bottom", "left", "right"] as const) {
          const bs = cond.tcPr.borders[side];
          if (bs) {
            entry.borders[side] = {
              style: bs.style,
              ...(bs.size !== undefined ? { size: bs.size } : {}),
              ...(bs.color?.rgb ? { color: { rgb: bs.color.rgb } } : {}),
            };
          }
        }
      }
      if (cond.rPr?.bold) {
        entry.bold = true;
      }
      if (cond.rPr?.color?.rgb) {
        entry.color = `#${cond.rPr.color.rgb}`;
      }
      preset.conditionals[cond.type] = entry;
    }
  }

  return preset;
};
