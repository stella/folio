import { escapeXmlAttribute, serializeOnOffElement } from "@stll/docx-core";

import type { DocumentSettings } from "../../types/document";
import {
  COMPAT_SETTING_URI,
  TABLE_STYLE_OVERRIDE,
} from "../tableStyleCompatibility";
import { serializePartElement } from "./partNamespaces";
import { intAttr } from "./xmlUtils";

/**
 * Named compatibility settings written on alongside `compatibilityMode` 15 and
 * later. Layout never gates run typography on a compatibility setting and
 * never flips `w:mirrorIndents`, so declaring both on describes how the
 * package is already laid out.
 */
const MODERN_COMPAT_SETTINGS = [
  "enableOpenTypeFeatures",
  "doNotFlipMirrorIndents",
] as const;

const FIRST_MODERN_COMPATIBILITY_MODE = 15;

const compatSettingXml = (name: string, val: number): string =>
  `<w:compatSetting w:name="${name}" w:uri="${COMPAT_SETTING_URI}" w:val="${intAttr(val)}"/>`;

const serializeCompat = (settings: DocumentSettings): string => {
  const compatSettings: string[] = [];
  const compatibilityMode = settings.compatibilityMode;
  if (compatibilityMode !== undefined) {
    compatSettings.push(
      compatSettingXml("compatibilityMode", compatibilityMode),
    );
  }
  if (
    compatibilityMode !== undefined &&
    compatibilityMode >= FIRST_MODERN_COMPATIBILITY_MODE
  ) {
    for (const name of MODERN_COMPAT_SETTINGS) {
      compatSettings.push(compatSettingXml(name, 1));
    }
  }
  const override = settings[TABLE_STYLE_OVERRIDE];
  if (override !== undefined)
    compatSettings.push(
      compatSettingXml(TABLE_STYLE_OVERRIDE, Number(override)),
    );
  const switches = [
    serializeOnOffElement(settings.noColumnBalance, "noColumnBalance"),
    serializeOnOffElement(settings.noExtraLineSpacing, "noExtraLineSpacing"),
    serializeOnOffElement(settings.suppressTopSpacing, "suppressTopSpacing"),
  ].join("");
  if (!switches && !compatSettings.length) return "";
  return `<w:compat>${switches}${compatSettings.join("")}</w:compat>`;
};

const serializeDocumentProtection = (settings: DocumentSettings): string => {
  if (settings.documentProtection !== undefined) {
    const attrs: string[] = [];
    if (settings.documentProtection.edit !== undefined) {
      attrs.push(
        `w:edit="${escapeXmlAttribute(settings.documentProtection.edit)}"`,
      );
    }
    if (settings.documentProtection.enforcement) {
      attrs.push('w:enforcement="1"');
    }
    if (attrs.length > 0) {
      return `<w:documentProtection ${attrs.join(" ")}/>`;
    }
  }
  return settings.enforcedReview === "trackedChanges"
    ? '<w:documentProtection w:edit="trackedChanges" w:enforcement="1"/>'
    : "";
};

const serializeDocVars = (settings: DocumentSettings): string => {
  const entries = settings.docVars ? Object.entries(settings.docVars) : [];
  if (entries.length === 0) return "";
  const items = entries
    .map(
      ([name, val]) =>
        `<w:docVar w:name="${escapeXmlAttribute(name)}" w:val="${escapeXmlAttribute(val)}"/>`,
    )
    .join("");
  return `<w:docVars>${items}</w:docVars>`;
};

export const serializeSettingsXml = (settings: DocumentSettings): string => {
  const parts = [
    serializeDocumentProtection(settings),
    `<w:defaultTabStop w:val="${intAttr(settings.defaultTabStop)}"/>`,
    serializeOnOffElement(settings.evenAndOddHeaders, "evenAndOddHeaders"),
    serializeOnOffElement(settings.updateFields, "updateFields"),
    serializeCompat(settings),
    serializeDocVars(settings),
  ];
  if (settings.themeFontLang) {
    const attrs: string[] = [];
    if (settings.themeFontLang.eastAsia) {
      attrs.push(
        `w:eastAsia="${escapeXmlAttribute(settings.themeFontLang.eastAsia)}"`,
      );
    }
    if (settings.themeFontLang.bidi) {
      attrs.push(`w:bidi="${escapeXmlAttribute(settings.themeFontLang.bidi)}"`);
    }
    if (attrs.length > 0) {
      parts.push(`<w:themeFontLang ${attrs.join(" ")}/>`);
    }
  }
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    serializePartElement({
      partPath: "word/settings.xml",
      rootName: "w:settings",
      baselinePrefixes: ["w"],
      sourceBindings: undefined,
      model: settings,
      body: parts.join(""),
    })
  );
};
