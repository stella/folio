import {
  packageResourcesOpOf,
  referencedStyleIdsOf,
} from "@stll/docx-core/ops";

import { ConditionalStyleTypeSchema, narrowEnum } from "../docx/parserEnums";
import { inheritStyle } from "../docx/styleParser";
import { normalTableCellMargins } from "../docx/tableCellMargins";
import type { TableStyleCommand } from "../prosemirror/extensions/types";
import {
  BUILTIN_TABLE_STYLES,
  TABLE_GRID_ID,
} from "../prosemirror/styles/tableStylePresets";
import type { Document, Style, TableCellBorders } from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import { createRgbColor, isValidHexColor } from "../utils/colorResolver";

const styleFromPreset = (
  styleId: string,
  preset: TableStyleCommand,
): Style | undefined => {
  const builtin = BUILTIN_TABLE_STYLES.find(({ id }) => id === preset.styleId);
  const borders = preset.tableBorders ?? builtin?.tableBorders;
  const style: Style = {
    type: "table",
    styleId,
    name: builtin?.name ?? preset.styleId,
  };
  if (borders) {
    style.tblPr = { borders };
    if (preset.styleId === TABLE_GRID_ID && preset.tableBorders === undefined) {
      const automatic: TableCellBorders = {};
      for (const side of [
        "top",
        "bottom",
        "left",
        "right",
        "insideH",
        "insideV",
      ] as const) {
        const border = borders[side];
        if (border) automatic[side] = { ...border, color: { auto: true } };
      }
      style.tblPr = { borders: automatic };
    }
  }
  for (const [key, region] of Object.entries(
    preset.conditionals ?? builtin?.conditionals ?? {},
  )) {
    const type = narrowEnum(key, ConditionalStyleTypeSchema);
    const { backgroundColor, color, bold } = region;
    if (
      !type ||
      (color !== undefined && !isValidHexColor(color)) ||
      (backgroundColor !== undefined && !isValidHexColor(backgroundColor))
    )
      return undefined;
    const cellBorders: TableCellBorders = {};
    for (const side of ["top", "bottom", "left", "right"] as const) {
      const border = region.borders?.[side];
      if (border !== undefined) cellBorders[side] = border ?? { style: "nil" };
    }
    style.tblStylePr ??= [];
    style.tblStylePr.push({
      type,
      ...(color !== undefined || bold !== undefined
        ? {
            rPr: {
              ...(bold !== undefined && { bold }),
              ...(color !== undefined && { color: createRgbColor(color) }),
            },
          }
        : {}),
      ...(backgroundColor !== undefined || region.borders
        ? {
            tcPr: {
              ...(region.borders && { borders: cellBorders }),
              ...(backgroundColor !== undefined && {
                shading: {
                  pattern: "clear",
                  fill: createRgbColor(backgroundColor),
                },
              }),
            },
          }
        : {}),
    });
  }
  return style;
};

/** Stage definitions beside their references so undo restores the package too. */
export const tableStylePlan = (before: Document) => {
  const definitions = before.package.styles;
  const added = new Map<string, Style>();
  const ensure = (preset: TableStyleCommand): string | null | undefined => {
    const { styleId } = preset;
    const styles = definitions?.styles ?? [];
    const pending = added.get(styleId);
    if (pending !== undefined) return pending.styleId;
    const parent = styles.find((s) => s.type === "table" && s.default === true);
    if (styleId === "TableNormal" && parent) return parent.styleId;
    if (styles.some((s) => s.styleId === styleId && s.type === "table"))
      return styleId;
    const builtin = BUILTIN_TABLE_STYLES.find((s) => s.id === styleId);
    if (builtin) {
      const localized = styles.find(
        (s) =>
          s.type === "table" &&
          s.name?.toLowerCase() === builtin.name.toLowerCase(),
      );
      if (localized) return localized.styleId;
    } else if (!preset.conditionals && !preset.tableBorders && !preset.look) {
      return parent?.styleId ?? null;
    }
    const own = styleFromPreset(styleId, preset);
    if (!own) return undefined;
    const style = parent
      ? inheritStyle({ ...own, basedOn: parent.styleId }, parent)
      : {
          ...own,
          tblPr: { ...own.tblPr, cellMargins: normalTableCellMargins() },
        };
    // A definition under a dangling reference would restyle unrelated tables
    // and its inverse could no longer remove the still-referenced resource.
    const name = style.name ?? styleId;
    const prefix = styleId + "_";
    for (const existing of styles) {
      if (
        existing.type !== "table" ||
        !existing.styleId.startsWith(prefix) ||
        !/^\d+$/u.test(existing.styleId.slice(prefix.length)) ||
        !(
          existing.name === name ||
          existing.name?.startsWith(name + " (") === true
        )
      )
        continue;
      if (
        canonicalJson(existing) ===
        canonicalJson({
          ...style,
          styleId: existing.styleId,
          name: existing.name,
        })
      )
        return existing.styleId;
    }
    const ids = new Set(referencedStyleIdsOf(before));
    for (const pendingStyle of added.values()) ids.add(pendingStyle.styleId);
    const names = new Set(
      [...styles, ...added.values()].map((s) =>
        (s.name ?? s.styleId).toLowerCase(),
      ),
    );
    let uniqueName = name;
    for (let i = 2; names.has(uniqueName.toLowerCase()); i++)
      uniqueName = name + " (" + i + ")";
    let id = styleId;
    for (let i = 1; ids.has(id); i++) id = prefix + i;
    style.name = uniqueName;
    style.styleId = id;
    added.set(styleId, style);
    return id;
  };
  const resources = () =>
    added.size === 0
      ? []
      : [
          packageResourcesOpOf({
            before,
            after: {
              ...before,
              package: {
                ...before.package,
                styles: {
                  ...definitions,
                  styles: [...(definitions?.styles ?? []), ...added.values()],
                },
              },
            },
          }),
        ];
  return { ensure, resources };
};
