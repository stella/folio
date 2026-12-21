/**
 * settings.xml parser
 *
 * Extracts document-wide settings the layout pipeline consumes at render
 * time. We deliberately read only the handful of settings that affect
 * layout, including the line-breaking compatibility controls Folio supports;
 * the rest of settings.xml is preserved opaquely by the rezip step.
 *
 * See ECMA-376 §17.15 for the full settings part.
 */

import { DEFAULT_TAB_STOP_TWIPS } from "@stll/docx-core/model";

import type { DocumentSettings } from "../types/document";
import { parseEndnoteProperties } from "./notePropertiesParser";
import {
  findChild,
  findChildByNamespaceUri,
  findChildren,
  findChildrenByNamespaceUri,
  getAttribute,
  getAttributeByNamespaceUri,
  parseBooleanElement,
  parseOnOffValue,
  parseXmlDocument,
  WORDPROCESSINGML_NAMESPACE_URIS,
} from "./xmlParser";
import type { XmlElement } from "./xmlParser";

export { DEFAULT_TAB_STOP_TWIPS } from "@stll/docx-core/model";

/**
 * Sanity cap on `w:defaultTabStop`. Word's maximum margin is ~22 inches
 * (31 680 twips); anything past that is corruption or a hostile input and
 * we substitute the OOXML default instead.
 */
const MAX_TAB_STOP_TWIPS = 31_680;
const MAX_HYPHENATION_ZONE_TWIPS = 31_680;
const MAX_CONSECUTIVE_HYPHEN_LIMIT = 255;

/**
 * Floor on `w:defaultTabStop`, in twips (1/12 inch). A near-zero value would
 * force the layout engine to generate thousands of tab stops across a
 * single line; below this floor we substitute the OOXML default instead.
 */
const MIN_TAB_STOP_TWIPS = 120;

/**
 * Sanity cap on parsed `w:noLineBreaksBefore`/`w:noLineBreaksAfter`
 * character lists. Typical kinsoku overrides list a handful of prohibited
 * characters; anything past this is corruption or a hostile input crafted
 * to inflate the per-character membership set built at measure time.
 */
const MAX_KINSOKU_CHARACTERS_LENGTH = 128;

export function parseSettings(xml: string | null): DocumentSettings {
  const root = xml ? (parseXmlDocument(xml) as XmlElement | null) : null;
  const settings: DocumentSettings = {
    defaultTabStop: parseDefaultTabStop(root),
  };
  const protection = findChildByNamespaceUri(
    root,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "documentProtection",
  );
  const protectionAttribute = (name: string) =>
    getAttributeByNamespaceUri(
      protection,
      WORDPROCESSINGML_NAMESPACE_URIS,
      name,
    );
  const protectionEdit = parseDocumentProtectionEdit(
    protectionAttribute("edit"),
  );
  const protectionEnforcement = parseOnOffValue(
    protectionAttribute("enforcement"),
  );
  if (
    protection !== null &&
    (protectionEdit !== undefined || protectionEnforcement)
  ) {
    settings.documentProtection = {
      ...(protectionEdit !== undefined ? { edit: protectionEdit } : {}),
      ...(protectionEnforcement ? { enforcement: true } : {}),
    };
  }
  if (protectionEdit === "trackedChanges" && protectionEnforcement) {
    settings.enforcedReview = "trackedChanges";
  }
  // On/off flags are resolved by namespace URI: a foreign-namespace element
  // that happens to share the local name must not switch them on (and
  // `updateFields` in particular makes the consumer recompute every field).
  // Absent and an explicit off are kept apart, because the serializer writes
  // the off back and a settings part that stated one must keep stating it.
  const wordprocessingFlag = (localName: string): boolean | undefined => {
    const element = findChildByNamespaceUri(
      root,
      WORDPROCESSINGML_NAMESPACE_URIS,
      localName,
    );
    return element === null ? undefined : parseBooleanElement(element);
  };
  // `w:evenAndOddHeaders` lives in settings.xml, not sectPr.
  const evenAndOddHeaders = wordprocessingFlag("evenAndOddHeaders");
  if (evenAndOddHeaders !== undefined) {
    settings.evenAndOddHeaders = evenAndOddHeaders;
  }
  const mirrorMargins = wordprocessingFlag("mirrorMargins");
  if (mirrorMargins !== undefined) {
    settings.mirrorMargins = mirrorMargins;
  }
  const gutterAtTop = wordprocessingFlag("gutterAtTop");
  if (gutterAtTop !== undefined) {
    settings.gutterAtTop = gutterAtTop;
  }
  const updateFields = wordprocessingFlag("updateFields");
  if (updateFields !== undefined) {
    settings.updateFields = updateFields;
  }

  // `w:themeFontLang` selects the concrete typeface for the empty `<a:ea>` /
  // `<a:cs>` theme slots (see eigenpal/docx-editor#949). Record only the
  // EastAsian/bidi tags; the primary `w:val` lang does not drive theme fonts.
  const themeFontLangEl = root ? findChild(root, "w", "themeFontLang") : null;
  const eastAsiaLang = themeFontLangEl
    ? getAttribute(themeFontLangEl, "w", "eastAsia") || undefined
    : undefined;
  const bidiLang = themeFontLangEl
    ? getAttribute(themeFontLangEl, "w", "bidi") || undefined
    : undefined;
  if (eastAsiaLang || bidiLang) {
    settings.themeFontLang = {
      ...(eastAsiaLang ? { eastAsia: eastAsiaLang } : {}),
      ...(bidiLang ? { bidi: bidiLang } : {}),
    };
  }

  const autoHyphenation = parseOnOffSetting(root, "autoHyphenation");
  if (autoHyphenation !== undefined) {
    settings.autoHyphenation = autoHyphenation;
  }
  const doNotHyphenateCaps = parseOnOffSetting(root, "doNotHyphenateCaps");
  if (doNotHyphenateCaps !== undefined) {
    settings.doNotHyphenateCaps = doNotHyphenateCaps;
  }
  const consecutiveHyphenLimit = parseIntegerSetting(
    root,
    "consecutiveHyphenLimit",
    MAX_CONSECUTIVE_HYPHEN_LIMIT,
  );
  if (consecutiveHyphenLimit !== undefined) {
    settings.consecutiveHyphenLimit = consecutiveHyphenLimit;
  }
  const hyphenationZoneTwips = parseIntegerSetting(
    root,
    "hyphenationZone",
    MAX_HYPHENATION_ZONE_TWIPS,
  );
  if (hyphenationZoneTwips !== undefined) {
    settings.hyphenationZoneTwips = hyphenationZoneTwips;
  }

  const noLineBreaksBefore = parseKinsokuOverride(root, "noLineBreaksBefore");
  const noLineBreaksAfter = parseKinsokuOverride(root, "noLineBreaksAfter");
  const compat = root ? findChild(root, "w", "compat") : null;
  const compatibilityMode = parseCompatibilityMode(compat);
  if (compatibilityMode !== undefined) {
    settings.compatibilityMode = compatibilityMode;
  }
  const noColumnBalance = compat
    ? findChildByNamespaceUri(
        compat,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "noColumnBalance",
      )
    : null;
  if (noColumnBalance !== null) {
    settings.noColumnBalance = parseBooleanElement(noColumnBalance);
  }
  const splitPageBreakAndParagraphMark = compat
    ? findChild(compat, "w", "splitPgBreakAndParaMark")
    : null;
  if (
    splitPageBreakAndParagraphMark &&
    parseBooleanElement(splitPageBreakAndParagraphMark)
  ) {
    settings.splitPageBreakAndParagraphMark = true;
  }
  const wordprocessingCompat = root
    ? findChildByNamespaceUri(root, WORDPROCESSINGML_NAMESPACE_URIS, "compat")
    : null;
  const suppressTopSpacing = wordprocessingCompat
    ? findChildByNamespaceUri(
        wordprocessingCompat,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "suppressTopSpacing",
      )
    : null;
  if (suppressTopSpacing && parseBooleanElement(suppressTopSpacing)) {
    settings.suppressTopSpacing = true;
  }
  const noExtraLineSpacing = wordprocessingCompat
    ? findChildByNamespaceUri(
        wordprocessingCompat,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "noExtraLineSpacing",
      )
    : null;
  if (noExtraLineSpacing && parseBooleanElement(noExtraLineSpacing)) {
    settings.noExtraLineSpacing = true;
  }
  const adjustLineHeightInTable = wordprocessingCompat
    ? findChildByNamespaceUri(
        wordprocessingCompat,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "adjustLineHeightInTable",
      )
    : null;
  if (adjustLineHeightInTable && parseBooleanElement(adjustLineHeightInTable)) {
    settings.adjustLineHeightInTable = true;
  }
  const doNotUseIndentAsNumberingTabStop = wordprocessingCompat
    ? findChildByNamespaceUri(
        wordprocessingCompat,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "doNotUseIndentAsNumberingTabStop",
      )
    : null;
  if (
    doNotUseIndentAsNumberingTabStop &&
    parseBooleanElement(doNotUseIndentAsNumberingTabStop)
  ) {
    settings.doNotUseIndentAsNumberingTabStop = true;
  }
  const doNotUseHTMLParagraphAutoSpacing = wordprocessingCompat
    ? findChildByNamespaceUri(
        wordprocessingCompat,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "doNotUseHTMLParagraphAutoSpacing",
      )
    : null;
  if (
    doNotUseHTMLParagraphAutoSpacing &&
    parseBooleanElement(doNotUseHTMLParagraphAutoSpacing)
  ) {
    settings.doNotUseHTMLParagraphAutoSpacing = true;
  }
  const applyBreakingRules = compat
    ? findChild(compat, "w", "applyBreakingRules")
    : null;
  const useLegacyEthiopicAmharicRules =
    applyBreakingRules !== null && parseBooleanElement(applyBreakingRules);
  if (
    noLineBreaksBefore ||
    noLineBreaksAfter ||
    useLegacyEthiopicAmharicRules
  ) {
    settings.lineBreakRules = {
      ...(noLineBreaksBefore ? { noLineBreaksBefore } : {}),
      ...(noLineBreaksAfter ? { noLineBreaksAfter } : {}),
      ...(useLegacyEthiopicAmharicRules
        ? { useLegacyEthiopicAmharicRules: true }
        : {}),
    };
  }

  // Document-wide endnote placement and numbering (§17.11.4). The
  // `w:endnote` special-note references inside it are not layout inputs.
  const endnotePr = root ? findChild(root, "w", "endnotePr") : null;
  if (endnotePr) {
    const endnoteProperties = parseEndnoteProperties(endnotePr);
    if (Object.keys(endnoteProperties).length > 0) {
      settings.endnotePr = endnoteProperties;
    }
  }

  // Document variables (`w:docVars`, ECMA-376 §17.15.1.30).
  const docVarsElement = findChildByNamespaceUri(
    root,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "docVars",
  );
  if (docVarsElement !== null) {
    const docVars = new Map<string, string>();
    for (const entry of findChildrenByNamespaceUri(
      docVarsElement,
      WORDPROCESSINGML_NAMESPACE_URIS,
      "docVar",
    )) {
      const name = getAttributeByNamespaceUri(
        entry,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "name",
      );
      if (!name) continue;
      const val =
        getAttributeByNamespaceUri(
          entry,
          WORDPROCESSINGML_NAMESPACE_URIS,
          "val",
        ) ?? "";
      docVars.set(name, val);
    }
    if (docVars.size > 0) {
      settings.docVars = Object.fromEntries(docVars);
    }
  }

  return settings;
}

const PROTECTION_EDITS = new Set([
  "none",
  "readOnly",
  "comments",
  "trackedChanges",
  "forms",
] as const);

function parseDocumentProtectionEdit(
  value: string | null | undefined,
): NonNullable<DocumentSettings["documentProtection"]>["edit"] {
  if (!value) return undefined;
  for (const allowed of PROTECTION_EDITS) {
    if (allowed === value) return allowed;
  }
  return undefined;
}

function parseCompatibilityMode(compat: XmlElement | null): number | undefined {
  if (!compat) {
    return undefined;
  }
  const setting = findChildren(compat, "w", "compatSetting").find(
    (candidate) => getAttribute(candidate, "w", "name") === "compatibilityMode",
  );
  const raw = setting ? getAttribute(setting, "w", "val") : null;
  if (raw === null || !/^\d+$/u.test(raw)) {
    return undefined;
  }
  const parsed = Number.parseInt(raw, 10);
  return Number.isSafeInteger(parsed) ? parsed : undefined;
}

type OnOffSettingName = "autoHyphenation" | "doNotHyphenateCaps";

function parseOnOffSetting(
  root: XmlElement | null,
  name: OnOffSettingName,
): boolean | undefined {
  if (!root) {
    return undefined;
  }
  const element = findChild(root, "w", name);
  return element ? parseBooleanElement(element) : undefined;
}

type IntegerSettingName = "consecutiveHyphenLimit" | "hyphenationZone";

function parseIntegerSetting(
  root: XmlElement | null,
  name: IntegerSettingName,
  maximum: number,
): number | undefined {
  if (!root) {
    return undefined;
  }
  const element = findChild(root, "w", name);
  const raw = element ? getAttribute(element, "w", "val") : null;
  if (raw === null || !/^\d+$/u.test(raw)) {
    return undefined;
  }
  const parsed = Number.parseInt(raw, 10);
  return Number.isSafeInteger(parsed) && parsed <= maximum ? parsed : undefined;
}

function parseKinsokuOverride(
  root: XmlElement | null,
  name: "noLineBreaksBefore" | "noLineBreaksAfter",
): { language?: string; characters: string } | undefined {
  if (!root) {
    return undefined;
  }
  const element = findChild(root, "w", name);
  const characters = element ? getAttribute(element, "w", "val") : null;
  if (!characters) {
    return undefined;
  }
  const language = getAttribute(element, "w", "lang") || undefined;
  return {
    // Code-point safe truncation: slicing the raw string could split a
    // surrogate pair in half.
    characters: Array.from(characters)
      .slice(0, MAX_KINSOKU_CHARACTERS_LENGTH)
      .join(""),
    ...(language ? { language } : {}),
  };
}

function parseDefaultTabStop(root: XmlElement | null): number {
  if (!root) {
    return DEFAULT_TAB_STOP_TWIPS;
  }
  const el = findChild(root, "w", "defaultTabStop");
  if (!el) {
    return DEFAULT_TAB_STOP_TWIPS;
  }
  const raw = getAttribute(el, "w", "val");
  if (raw === null) {
    return DEFAULT_TAB_STOP_TWIPS;
  }
  const parsed = Number.parseInt(raw, 10);
  if (
    !Number.isFinite(parsed) ||
    parsed < MIN_TAB_STOP_TWIPS ||
    parsed > MAX_TAB_STOP_TWIPS
  ) {
    return DEFAULT_TAB_STOP_TWIPS;
  }
  return parsed;
}
