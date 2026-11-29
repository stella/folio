/**
 * The table style a source table is written with where the plan gives it
 * none of the template's.
 *
 * A table takes much of its look from its table style: the lines of a
 * grid, the fill and the bold of a header row. Written without one, it
 * shows only what it states for itself, often nothing at all. The output
 * keeps that look: the template's table style of the same name where the
 * template has one, else a table style of its own that carries the source
 * style's look (borders, cell margins, fills and the emphasis of its
 * conditional rows and columns) and nothing of its fonts or spacing, which
 * stay the template's. A source style that shows nothing gives no style.
 */
import { borderStyleFrom, statesNoBorder } from "@stll/docx-core/model";

import { parseShading } from "../../shadingParser";
import type { XmlElement } from "../../xmlParser";
import type { AnalyzedDocument } from "./blocks";
import {
  elementChildren,
  escapeXmlAttribute,
  readRawPart,
  wAttr,
  wChild,
  wName,
} from "./xml";

type StylesDocument = Pick<AnalyzedDocument, "stylesPath" | "stylesXml">;

/** Attributes of a border that state its look by themselves; a theme
 *  colour would be read from the template's theme. */
const BORDER_ATTRIBUTES = ["val", "sz", "space", "color"] as const;
const SHADING_ATTRIBUTES = ["val", "color", "fill"] as const;
const MARGIN_ATTRIBUTES = ["w", "type"] as const;
/** Run properties of a conditional format that set a row or column apart. */
const EMPHASIS = ["b", "bCs", "i", "iCs", "caps", "smallCaps"] as const;

/** One property as attribute pairs, merged side by side down a chain. */
type Attributes = readonly (readonly [string, string])[];

type Look = {
  tableBorders: Map<string, Attributes>;
  cellMargins: Map<string, Attributes>;
  tableShading: Attributes | null;
  cellBorders: Map<string, Attributes>;
  cellShading: Attributes | null;
  emphasis: Map<string, Attributes>;
  color: Attributes | null;
  /** A fill the look paints, read as the shading reader reads it. */
  fills: boolean;
};

const emptyLook = (): Look => ({
  tableBorders: new Map(),
  cellMargins: new Map(),
  tableShading: null,
  cellBorders: new Map(),
  cellShading: null,
  emphasis: new Map(),
  color: null,
  fills: false,
});

/** Whether a shading element paints a fill of a stated colour. */
const paintsFill = (shading: XmlElement | null): boolean => {
  const fill = parseShading(shading)?.fill;
  return (
    fill !== undefined &&
    fill.auto !== true &&
    fill.rgb !== undefined &&
    fill.rgb.toUpperCase() !== "FFFFFF"
  );
};

const attributesOf = (
  element: XmlElement,
  names: readonly string[],
): Attributes =>
  names.flatMap((name) => {
    const value = wAttr(element, name);
    return value === null ? [] : [[name, value] as const];
  });

/** Each side of a borders or margins element over what stands before. */
const mergeSides = (
  into: Map<string, Attributes>,
  element: XmlElement | null,
  names: readonly string[],
): void => {
  for (const side of elementChildren(element)) {
    const name = wName(side);
    const attributes = attributesOf(side, names);
    if (name !== null && attributes.length > 0) {
      into.set(name, attributes);
    }
  }
};

const shadingOf = (element: XmlElement | null): Attributes | null => {
  const shading = wChild(element, "shd");
  if (shading === null) {
    return null;
  }
  const attributes = attributesOf(shading, SHADING_ATTRIBUTES);
  return attributes.length === 0 ? null : attributes;
};

/** What one style element states of the look, over `look`. */
const readLook = (
  look: Look,
  container: XmlElement,
  { conditional }: { conditional: boolean },
): void => {
  const table = wChild(container, "tblPr");
  mergeSides(look.tableBorders, wChild(table, "tblBorders"), BORDER_ATTRIBUTES);
  mergeSides(look.cellMargins, wChild(table, "tblCellMar"), MARGIN_ATTRIBUTES);
  look.tableShading = shadingOf(table) ?? look.tableShading;
  const cell = wChild(container, "tcPr");
  mergeSides(look.cellBorders, wChild(cell, "tcBorders"), BORDER_ATTRIBUTES);
  look.cellShading = shadingOf(cell) ?? look.cellShading;
  look.fills ||=
    paintsFill(wChild(table, "shd")) || paintsFill(wChild(cell, "shd"));
  // Fonts and sizes are the template's; a conditional row keeps what sets
  // it apart from the others.
  if (!conditional) {
    return;
  }
  const run = wChild(container, "rPr");
  for (const name of EMPHASIS) {
    const element = wChild(run, name);
    if (element !== null) {
      look.emphasis.set(name, attributesOf(element, ["val"]));
    }
  }
  const color = wChild(run, "color");
  if (color !== null) {
    const attributes = attributesOf(color, ["val"]);
    look.color = attributes.length === 0 ? look.color : attributes;
  }
};

const isVisibleBorder = (attributes: Attributes): boolean => {
  const value = attributes.find(([name]) => name === "val")?.[1];
  return value !== undefined && !statesNoBorder(borderStyleFrom(value));
};

const showsSomething = (look: Look): boolean =>
  [...look.tableBorders.values(), ...look.cellBorders.values()].some(
    isVisibleBorder,
  ) ||
  look.fills ||
  [...look.emphasis.values()].some(
    (attributes) =>
      !attributes.some(([, value]) => value === "0" || value === "false"),
  );

const elementXml = (w: string, name: string, attributes: Attributes): string =>
  `<${w}:${name}${attributes.map(([attribute, value]) => ` ${w}:${attribute}="${escapeXmlAttribute(value)}"`).join("")}/>`;

/** Sides in the order the schema lists them. */
const SIDE_ORDER = [
  "top",
  "start",
  "left",
  "bottom",
  "end",
  "right",
  "insideH",
  "insideV",
  "tl2br",
  "tr2bl",
];

const sidesXml = (
  w: string,
  name: string,
  sides: ReadonlyMap<string, Attributes>,
): string => {
  if (sides.size === 0) {
    return "";
  }
  const ordered = [...sides.entries()].toSorted(
    ([left], [right]) => SIDE_ORDER.indexOf(left) - SIDE_ORDER.indexOf(right),
  );
  return `<${w}:${name}>${ordered.map(([side, attributes]) => elementXml(w, side, attributes)).join("")}</${w}:${name}>`;
};

const tablePropertiesXml = (w: string, look: Look): string => {
  const inner = `${sidesXml(w, "tblBorders", look.tableBorders)}${look.tableShading === null ? "" : elementXml(w, "shd", look.tableShading)}${sidesXml(w, "tblCellMar", look.cellMargins)}`;
  return inner === "" ? "" : `<${w}:tblPr>${inner}</${w}:tblPr>`;
};

const cellPropertiesXml = (w: string, look: Look): string => {
  const inner = `${sidesXml(w, "tcBorders", look.cellBorders)}${look.cellShading === null ? "" : elementXml(w, "shd", look.cellShading)}`;
  return inner === "" ? "" : `<${w}:tcPr>${inner}</${w}:tcPr>`;
};

const runPropertiesXml = (w: string, look: Look): string => {
  const inner = `${EMPHASIS.flatMap((name) => {
    const attributes = look.emphasis.get(name);
    return attributes === undefined ? [] : [elementXml(w, name, attributes)];
  }).join("")}${look.color === null ? "" : elementXml(w, "color", look.color)}`;
  return inner === "" ? "" : `<${w}:rPr>${inner}</${w}:rPr>`;
};

type RawTableStyle = {
  element: XmlElement;
  name: string | null;
  basedOn: string | null;
  isDefault: boolean;
};

const tableStylesOf = (
  document: StylesDocument,
): { styles: Map<string, RawTableStyle>; ids: Set<string> } => {
  const styles = new Map<string, RawTableStyle>();
  const ids = new Set<string>();
  const root =
    document.stylesPath === null || document.stylesXml === null
      ? undefined
      : readRawPart(document.stylesPath, document.stylesXml)?.root;
  for (const child of elementChildren(root)) {
    const styleId = wName(child) === "style" ? wAttr(child, "styleId") : null;
    if (styleId === null) {
      continue;
    }
    ids.add(styleId);
    if (wAttr(child, "type") !== "table") {
      continue;
    }
    const isDefault = wAttr(child, "default");
    styles.set(styleId, {
      element: child,
      name: wAttr(wChild(child, "name"), "val"),
      basedOn: wAttr(wChild(child, "basedOn"), "val"),
      isDefault: isDefault === "1" || isDefault === "true",
    });
  }
  return { styles, ids };
};

/** The look of a source style down its chain, the style's own last. */
const flattenedLook = (
  styles: ReadonlyMap<string, RawTableStyle>,
  styleId: string,
): { whole: Look; conditional: Map<string, Look> } => {
  const chain: RawTableStyle[] = [];
  const seen = new Set<string>();
  for (
    let id: string | null = styleId;
    id !== null && !seen.has(id);
    id = styles.get(id)?.basedOn ?? null
  ) {
    seen.add(id);
    const style = styles.get(id);
    if (style === undefined) {
      break;
    }
    chain.unshift(style);
  }
  const whole = emptyLook();
  const conditional = new Map<string, Look>();
  for (const { element } of chain) {
    readLook(whole, element, { conditional: false });
    for (const part of elementChildren(element)) {
      const type = wName(part) === "tblStylePr" ? wAttr(part, "type") : null;
      if (type === null) {
        continue;
      }
      const look = conditional.get(type) ?? emptyLook();
      readLook(look, part, { conditional: true });
      conditional.set(type, look);
    }
  }
  return { whole, conditional };
};

export type SourceTableStyles = {
  /** The style the output writes a source table with where the plan gives
   *  it none; null writes it with no style. The same for every call. */
  styleFor: (table: XmlElement) => string | null;
  /** The definitions of the styles of `styleIds` the output's styles part
   *  takes; a template style handed out needs none. */
  definitions: (prefix: string, styleIds: ReadonlySet<string>) => string[];
};

export const sourceTableStylesFor = (
  template: StylesDocument,
  source: StylesDocument,
): SourceTableStyles => {
  const own = tableStylesOf(template);
  const theirs = tableStylesOf(source);
  const templateByName = new Map<string, string>();
  for (const [styleId, { name }] of own.styles) {
    if (name !== null) {
      templateByName.set(name.toLowerCase(), styleId);
    }
  }
  const defaultId =
    [...theirs.styles.entries()].find(([, { isDefault }]) => isDefault)?.[0] ??
    null;
  /** An id of the output for a source style: its own where the template
   *  does not use it, else with digits; never another source style's. */
  const outputId = (styleId: string): string => {
    let id = styleId;
    for (
      let suffix = 1;
      own.ids.has(id) || (id !== styleId && theirs.ids.has(id));
      suffix += 1
    ) {
      id = `${styleId}${String(suffix)}`;
    }
    return id;
  };
  const resolved = new Map<
    string,
    { styleId: string; definition: ((prefix: string) => string) | null } | null
  >();
  const resolve = (styleId: string) => {
    const known = resolved.get(styleId);
    if (known !== undefined) {
      return known;
    }
    const style = theirs.styles.get(styleId);
    const { whole, conditional } = flattenedLook(theirs.styles, styleId);
    const shows =
      style !== undefined &&
      (showsSomething(whole) || [...conditional.values()].some(showsSomething));
    let result: {
      styleId: string;
      definition: ((prefix: string) => string) | null;
    } | null = null;
    const sameName =
      style?.name === null || style?.name === undefined
        ? undefined
        : templateByName.get(style.name.toLowerCase());
    if (shows && sameName !== undefined) {
      result = { styleId: sameName, definition: null };
    } else if (shows) {
      const id = outputId(styleId);
      const name = style?.name ?? styleId;
      result = {
        styleId: id,
        definition: (w) => {
          const parts = [...conditional.entries()]
            .filter(([, look]) => showsSomething(look))
            .map(
              ([type, look]) =>
                `<${w}:tblStylePr ${w}:type="${escapeXmlAttribute(type)}">${runPropertiesXml(w, look)}${tablePropertiesXml(w, look)}${cellPropertiesXml(w, look)}</${w}:tblStylePr>`,
            )
            .join("");
          return `<${w}:style ${w}:type="table" ${w}:styleId="${escapeXmlAttribute(id)}"><${w}:name ${w}:val="${escapeXmlAttribute(name)}"/><${w}:uiPriority ${w}:val="59"/>${tablePropertiesXml(w, whole)}${cellPropertiesXml(w, whole)}${parts}</${w}:style>`;
        },
      };
    }
    resolved.set(styleId, result);
    return result;
  };
  return {
    styleFor: (table) => {
      const stated = wAttr(wChild(wChild(table, "tblPr"), "tblStyle"), "val");
      const styleId = stated ?? defaultId;
      return styleId === null ? null : (resolve(styleId)?.styleId ?? null);
    },
    definitions: (prefix, styleIds) =>
      [...resolved.values()].flatMap((entry) =>
        entry === null ||
        entry.definition === null ||
        !styleIds.has(entry.styleId)
          ? []
          : [entry.definition(prefix)],
      ),
  };
};
