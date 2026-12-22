import { escapeXmlAttribute, pushOnOffElement } from "@stll/docx-core";

import type { Style, StyleDefinitions } from "../../types/document";
import { serializeParagraphFormatting } from "./paragraphSerializer";
import { serializePartElement } from "./partNamespaces";
import {
  serializeTableCellFormatting,
  serializeTableFormatting,
  serializeTableRowFormatting,
} from "./tableSerializer";
import { serializeTextFormatting } from "./textFormattingSerializer";

export const serializeStylesXml = (definitions: StyleDefinitions): string => {
  const docDefaults =
    definitions.docDefaults === undefined
      ? ""
      : serializeDocumentDefaults(definitions);
  const latentStyles = serializeLatentStyles(definitions);
  const styles = definitions.styles
    .map((style) => serializeStyle(style))
    .join("");
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    serializePartElement({
      partPath: "word/styles.xml",
      rootName: "w:styles",
      baselinePrefixes: ["w"],
      sourceBindings: undefined,
      model: definitions,
      body: `${docDefaults}${latentStyles}${styles}`,
    })
  );
};

/** The `w:docDefaults` element a style table's defaults serialize to. */
export const serializeDocumentDefaults = (
  definitions: StyleDefinitions,
): string => {
  const rPr = serializeTextFormatting(definitions.docDefaults?.rPr);
  const rPrDefault =
    rPr === "" ? "<w:rPrDefault/>" : `<w:rPrDefault>${rPr}</w:rPrDefault>`;
  const pPr =
    serializeParagraphFormatting(definitions.docDefaults?.pPr) || "<w:pPr/>";
  return `<w:docDefaults>${rPrDefault}<w:pPrDefault>${pPr}</w:pPrDefault></w:docDefaults>`;
};

const serializeStyleParagraphFormatting = ({ pPr }: Style): string => {
  const overrides = pPr?.numberingStyleIndentOverrides;
  if (!pPr || !overrides) {
    return serializeParagraphFormatting(pPr);
  }
  // Keep the indent groups below the numbering binding inherited on rebuild.
  const authored = { ...pPr };
  if (!overrides.left) delete authored.indentLeft;
  if (!overrides.firstLine) {
    delete authored.indentFirstLine;
    delete authored.hangingIndent;
  }
  return serializeParagraphFormatting(authored);
};

type LatentStyles = NonNullable<StyleDefinitions["latentStyles"]>;

const latentStylesAttributes = (latent: LatentStyles): string[] => {
  const attrs: string[] = [];
  pushBooleanAttr(attrs, "w:defLockedState", latent.defLockedState);
  if (latent.defUIPriority !== undefined) {
    attrs.push(`w:defUIPriority="${latent.defUIPriority}"`);
  }
  pushBooleanAttr(attrs, "w:defSemiHidden", latent.defSemiHidden);
  pushBooleanAttr(attrs, "w:defUnhideWhenUsed", latent.defUnhideWhenUsed);
  pushBooleanAttr(attrs, "w:defQFormat", latent.defQFormat);
  return attrs;
};

const serializeLatentStyles = (definitions: StyleDefinitions): string => {
  const latent = definitions.latentStyles;
  if (!latent) {
    return "";
  }
  const attrs = latentStylesAttributes(latent);
  return `<w:latentStyles${attrs.length > 0 ? ` ${attrs.join(" ")}` : ""}/>`;
};

/**
 * A `w:latentStyles` element carrying the model's defaults around the
 * exceptions the source element listed, which the model does not hold.
 */
export const serializeLatentStylesAround = (
  latent: LatentStyles,
  exceptions: string,
): string => {
  const attrs = latentStylesAttributes(latent);
  if (latent.count !== undefined) attrs.push(`w:count="${latent.count}"`);
  const open = `<w:latentStyles${attrs.length > 0 ? ` ${attrs.join(" ")}` : ""}`;
  return exceptions === ""
    ? `${open}/>`
    : `${open}>${exceptions}</w:latentStyles>`;
};

/** ECMA-376 `CT_Style` child order. */
export const STYLE_CHILD_ORDER: readonly string[] = [
  "name",
  "aliases",
  "basedOn",
  "next",
  "link",
  "autoRedefine",
  "hidden",
  "uiPriority",
  "semiHidden",
  "unhideWhenUsed",
  "qFormat",
  "locked",
  "personal",
  "personalCompose",
  "personalReply",
  "rsid",
  "pPr",
  "rPr",
  "tblPr",
  "trPr",
  "tcPr",
  "tblStylePr",
];

export const serializeStyle = (
  style: Style,
  mode: "authored" | "resolved" = "authored",
): string => {
  const attrs = [
    `w:type="${style.type}"`,
    `w:styleId="${escapeXmlAttribute(style.styleId)}"`,
  ];
  if (style.default) {
    attrs.push('w:default="1"');
  }
  const parts: string[] = [];
  parts.push(
    `<w:name w:val="${escapeXmlAttribute(style.name ?? style.styleId)}"/>`,
  );
  if (style.basedOn) {
    parts.push(`<w:basedOn w:val="${escapeXmlAttribute(style.basedOn)}"/>`);
  }
  if (style.next) {
    parts.push(`<w:next w:val="${escapeXmlAttribute(style.next)}"/>`);
  }
  if (style.link) {
    parts.push(`<w:link w:val="${escapeXmlAttribute(style.link)}"/>`);
  }
  if (style.uiPriority !== undefined) {
    parts.push(`<w:uiPriority w:val="${style.uiPriority}"/>`);
  }
  for (const name of [
    "hidden",
    "semiHidden",
    "unhideWhenUsed",
    "qFormat",
    "personal",
  ] as const) {
    pushOnOffElement(parts, style[name], name);
  }
  parts.push(
    mode === "resolved"
      ? serializeParagraphFormatting(style.pPr)
      : serializeStyleParagraphFormatting(style),
  );
  parts.push(serializeTextFormatting(style.rPr));
  parts.push(serializeTableFormatting(style.tblPr));
  parts.push(serializeTableRowFormatting(style.trPr));
  parts.push(serializeTableCellFormatting(style.tcPr));
  for (const conditional of style.tblStylePr ?? []) {
    parts.push(
      `<w:tblStylePr w:type="${conditional.type}">${serializeParagraphFormatting(conditional.pPr)}${serializeTextFormatting(conditional.rPr)}${serializeTableFormatting(conditional.tblPr)}${serializeTableRowFormatting(conditional.trPr)}${serializeTableCellFormatting(conditional.tcPr)}</w:tblStylePr>`,
    );
  }
  return `<w:style ${attrs.join(" ")}>${parts.join("")}</w:style>`;
};

const pushBooleanAttr = (
  attrs: string[],
  name: string,
  value: boolean | undefined,
): void => {
  if (value !== undefined) {
    attrs.push(`${name}="${value ? 1 : 0}"`);
  }
};
