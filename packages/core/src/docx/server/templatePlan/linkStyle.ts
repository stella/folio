/**
 * The character style the output's links are written with.
 *
 * A link takes the template's own Hyperlink style. A template without one
 * would leave the source's links looking like the text around them: the
 * output then gets a Hyperlink style of its own with the look the source's
 * gives its links (colour and underline), nothing else of it.
 */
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

/** Run properties of a link style that make its look. */
const LOOK = ["color", "u"] as const;

/** Attributes of those properties, in the order the schema lists them. */
const LOOK_ATTRIBUTES: Record<(typeof LOOK)[number], readonly string[]> = {
  color: ["val", "themeColor", "themeTint", "themeShade"],
  u: ["val", "color", "themeColor", "themeTint", "themeShade"],
};

export type LinkStyle = {
  /** The style id links are written with; null writes them unstyled. */
  styleId: string | null;
  /** The definition the output's styles part takes, or null where the
   *  template's own style serves. Its prefix is the part's. */
  definition: ((prefix: string) => string) | null;
};

const styleNamedIn = (
  { styles }: Pick<AnalyzedDocument, "styles">,
  name: string,
): string | null =>
  [...styles.values()].find(
    (style) => style.type === "character" && style.name?.toLowerCase() === name,
  )?.styleId ?? null;

const rawStyle = (
  document: Pick<AnalyzedDocument, "stylesPath" | "stylesXml">,
  styleId: string,
): XmlElement | null => {
  if (document.stylesPath === null || document.stylesXml === null) {
    return null;
  }
  const root = readRawPart(document.stylesPath, document.stylesXml)?.root;
  return (
    elementChildren(root).find(
      (child) =>
        wName(child) === "style" &&
        wAttr(child, "type") === "character" &&
        wAttr(child, "styleId") === styleId,
    ) ?? null
  );
};

/** An id the template's styles do not use, from `Hyperlink` on. */
const freeId = ({ styles }: Pick<AnalyzedDocument, "styles">): string => {
  let id = "Hyperlink";
  for (let suffix = 1; styles.has(id); suffix += 1) {
    id = `Hyperlink${String(suffix)}`;
  }
  return id;
};

/**
 * The style links are written with: the template's Hyperlink style, else
 * one carrying the source's link look, else none.
 */
export const linkStyleFor = (
  template: Pick<AnalyzedDocument, "styles">,
  source: Pick<AnalyzedDocument, "styles" | "stylesPath" | "stylesXml">,
): LinkStyle => {
  const own = styleNamedIn(template, "hyperlink");
  if (own !== null) {
    return { styleId: own, definition: null };
  }
  const sourceId = styleNamedIn(source, "hyperlink");
  const properties = wChild(
    sourceId === null ? null : rawStyle(source, sourceId),
    "rPr",
  );
  const look = LOOK.flatMap((name) => {
    const element = wChild(properties, name);
    if (element === null) {
      return [];
    }
    const attributes = LOOK_ATTRIBUTES[name].flatMap((attribute) => {
      const value = wAttr(element, attribute);
      return value === null ? [] : [[attribute, value] as const];
    });
    return attributes.length === 0 ? [] : [{ name, attributes }];
  });
  if (look.length === 0) {
    return { styleId: null, definition: null };
  }
  const styleId = freeId(template);
  return {
    styleId,
    definition: (w) => {
      const runProperties = look
        .map(
          ({ name, attributes }) =>
            `<${w}:${name}${attributes.map(([attribute, value]) => ` ${w}:${attribute}="${escapeXmlAttribute(value)}"`).join("")}/>`,
        )
        .join("");
      return `<${w}:style ${w}:type="character" ${w}:styleId="${escapeXmlAttribute(styleId)}"><${w}:name ${w}:val="Hyperlink"/><${w}:uiPriority ${w}:val="99"/><${w}:unhideWhenUsed/><${w}:rPr>${runProperties}</${w}:rPr></${w}:style>`;
    },
  };
};
