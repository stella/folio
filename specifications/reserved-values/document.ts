/** Reserved-value decisions for document settings and the package. */

import type { RecordField } from "../../packages/docx-core/src/model/deepReadonly";
import type {
  Document,
  DocumentSettings,
  DocxPackage,
} from "../../packages/docx-core/src/model/document";
import type { ExhaustiveFields } from "../../packages/docx-core/src/model/exhaustiveFields";
import {
  NO_RESERVED_VALUE,
  type ReservedValueDisposition,
  toggle,
} from "./disposition.ts";

export const DOCUMENT_SETTINGS_RESERVED = {
  enforcedReview: toggle("w:documentProtection@enforcement"),
  documentProtection: NO_RESERVED_VALUE,
  docVars: NO_RESERVED_VALUE,
  compatibilityMode: NO_RESERVED_VALUE,
  // This named compatSetting uses a literal boolean, not a style toggle.
  overrideTableStyleFontSizeAndJustification: NO_RESERVED_VALUE,
  defaultTabStop: NO_RESERVED_VALUE,
  noColumnBalance: NO_RESERVED_VALUE,
  clrSchemeMapping: NO_RESERVED_VALUE,
  evenAndOddHeaders: toggle("w:evenAndOddHeaders@val"),
  mirrorMargins: toggle("w:mirrorMargins@val"),
  gutterAtTop: toggle("w:gutterAtTop@val"),
  adjustLineHeightInTable: toggle("w:adjustLineHeightInTable@val"),
  doNotUseIndentAsNumberingTabStop: toggle(
    "w:doNotUseIndentAsNumberingTabStop@val",
  ),
  doNotUseHTMLParagraphAutoSpacing: toggle(
    "w:doNotUseHTMLParagraphAutoSpacing@val",
  ),
  suppressTopSpacing: toggle("w:suppressTopSpacing@val"),
  noExtraLineSpacing: toggle("w:noExtraLineSpacing@val"),
  updateFields: toggle("w:updateFields@val"),
  themeFontLang: NO_RESERVED_VALUE,
  autoHyphenation: toggle("w:autoHyphenation@val"),
  doNotHyphenateCaps: toggle("w:doNotHyphenateCaps@val"),
  consecutiveHyphenLimit: NO_RESERVED_VALUE,
  hyphenationZoneTwips: NO_RESERVED_VALUE,
  lineBreakRules: NO_RESERVED_VALUE,
  splitPageBreakAndParagraphMark: toggle("w:splitPgBreakAndParaMark@val"),
  endnotePr: NO_RESERVED_VALUE,
} satisfies Record<RecordField<DocumentSettings>, ReservedValueDisposition>;

export type ExhaustiveDocumentSettingsReserved = ExhaustiveFields<
  DocumentSettings,
  keyof typeof DOCUMENT_SETTINGS_RESERVED
>;

/** `ST_ColorSchemeIndex` names a theme slot in every member. */
export const CLR_SCHEME_MAPPING_RESERVED = {
  bg1: NO_RESERVED_VALUE,
  t1: NO_RESERVED_VALUE,
  bg2: NO_RESERVED_VALUE,
  t2: NO_RESERVED_VALUE,
  accent1: NO_RESERVED_VALUE,
  accent2: NO_RESERVED_VALUE,
  accent3: NO_RESERVED_VALUE,
  accent4: NO_RESERVED_VALUE,
  accent5: NO_RESERVED_VALUE,
  accent6: NO_RESERVED_VALUE,
  hyperlink: NO_RESERVED_VALUE,
  followedHyperlink: NO_RESERVED_VALUE,
} satisfies Record<
  RecordField<NonNullable<DocumentSettings["clrSchemeMapping"]>>,
  ReservedValueDisposition
>;

export type ExhaustiveClrSchemeMappingReserved = ExhaustiveFields<
  NonNullable<DocumentSettings["clrSchemeMapping"]>,
  keyof typeof CLR_SCHEME_MAPPING_RESERVED
>;

export const DOCUMENT_PROTECTION_RESERVED = {
  edit: NO_RESERVED_VALUE,
  enforcement: toggle("w:documentProtection@enforcement"),
} satisfies Record<
  RecordField<NonNullable<DocumentSettings["documentProtection"]>>,
  ReservedValueDisposition
>;

export type ExhaustiveDocumentProtectionReserved = ExhaustiveFields<
  NonNullable<DocumentSettings["documentProtection"]>,
  keyof typeof DOCUMENT_PROTECTION_RESERVED
>;

export const THEME_FONT_LANG_RESERVED = {
  eastAsia: NO_RESERVED_VALUE,
  bidi: NO_RESERVED_VALUE,
} satisfies Record<
  RecordField<NonNullable<DocumentSettings["themeFontLang"]>>,
  ReservedValueDisposition
>;

export type ExhaustiveThemeFontLangReserved = ExhaustiveFields<
  NonNullable<DocumentSettings["themeFontLang"]>,
  keyof typeof THEME_FONT_LANG_RESERVED
>;

export const LINE_BREAK_RULES_RESERVED = {
  noLineBreaksBefore: NO_RESERVED_VALUE,
  noLineBreaksAfter: NO_RESERVED_VALUE,
  useLegacyEthiopicAmharicRules: NO_RESERVED_VALUE,
} satisfies Record<
  RecordField<NonNullable<DocumentSettings["lineBreakRules"]>>,
  ReservedValueDisposition
>;

export type ExhaustiveLineBreakRulesReserved = ExhaustiveFields<
  NonNullable<DocumentSettings["lineBreakRules"]>,
  keyof typeof LINE_BREAK_RULES_RESERVED
>;

/** `noLineBreaksBefore` and `noLineBreaksAfter` carry the same pair. */
type LineBreakRule = NonNullable<
  NonNullable<DocumentSettings["lineBreakRules"]>["noLineBreaksBefore"]
>;

export const LINE_BREAK_RULE_RESERVED = {
  language: NO_RESERVED_VALUE,
  characters: NO_RESERVED_VALUE,
} satisfies Record<RecordField<LineBreakRule>, ReservedValueDisposition>;

export type ExhaustiveLineBreakRuleReserved = ExhaustiveFields<
  LineBreakRule,
  keyof typeof LINE_BREAK_RULE_RESERVED
>;

export const DOCX_PACKAGE_RESERVED = {
  conformanceClass: NO_RESERVED_VALUE,
  document: NO_RESERVED_VALUE,
  settings: NO_RESERVED_VALUE,
  styles: NO_RESERVED_VALUE,
  theme: NO_RESERVED_VALUE,
  numbering: NO_RESERVED_VALUE,
  fontTable: NO_RESERVED_VALUE,
  footnotes: NO_RESERVED_VALUE,
  // The separator stories are read for layout as the part holds them.
  footnoteSeparator: NO_RESERVED_VALUE,
  footnoteContinuationSeparator: NO_RESERVED_VALUE,
  endnotes: NO_RESERVED_VALUE,
  endnoteSeparator: NO_RESERVED_VALUE,
  endnoteContinuationSeparator: NO_RESERVED_VALUE,
  headers: NO_RESERVED_VALUE,
  footers: NO_RESERVED_VALUE,
  relationships: NO_RESERVED_VALUE,
  media: NO_RESERVED_VALUE,
  // Copied parts are bytes the model does not read.
  copiedParts: NO_RESERVED_VALUE,
  // Relationship ids and targets are read as the part holds them.
  annotationRelationships: NO_RESERVED_VALUE,
  properties: NO_RESERVED_VALUE,
  // Markup the reader captured, held in memory and never saved.
  readerCaptures: NO_RESERVED_VALUE,
  // Prefixes and URIs as the parts bind them; no value stands for another.
  foreignNamespaces: NO_RESERVED_VALUE,
} satisfies Record<RecordField<DocxPackage>, ReservedValueDisposition>;

export type ExhaustiveDocxPackageReserved = ExhaustiveFields<
  DocxPackage,
  keyof typeof DOCX_PACKAGE_RESERVED
>;

export const DOCX_PACKAGE_PROPERTIES_RESERVED = {
  title: NO_RESERVED_VALUE,
  subject: NO_RESERVED_VALUE,
  creator: NO_RESERVED_VALUE,
  keywords: NO_RESERVED_VALUE,
  description: NO_RESERVED_VALUE,
  lastModifiedBy: NO_RESERVED_VALUE,
  category: NO_RESERVED_VALUE,
  company: NO_RESERVED_VALUE,
  manager: NO_RESERVED_VALUE,
  template: NO_RESERVED_VALUE,
  custom: NO_RESERVED_VALUE,
  revision: NO_RESERVED_VALUE,
  created: NO_RESERVED_VALUE,
  modified: NO_RESERVED_VALUE,
} satisfies Record<
  RecordField<NonNullable<DocxPackage["properties"]>>,
  ReservedValueDisposition
>;

export type ExhaustiveDocxPackagePropertiesReserved = ExhaustiveFields<
  NonNullable<DocxPackage["properties"]>,
  keyof typeof DOCX_PACKAGE_PROPERTIES_RESERVED
>;

export const DOCUMENT_RESERVED = {
  // Runtime editor policy only. A protected document cannot be saved.
  editorProtection: NO_RESERVED_VALUE,
  package: NO_RESERVED_VALUE,
  originalBuffer: NO_RESERVED_VALUE,
  templateVariables: NO_RESERVED_VALUE,
  requiredFonts: NO_RESERVED_VALUE,
  warnings: NO_RESERVED_VALUE,
  parseWarnings: NO_RESERVED_VALUE,
} satisfies Record<RecordField<Document>, ReservedValueDisposition>;

export type ExhaustiveDocumentReserved = ExhaustiveFields<
  Document,
  keyof typeof DOCUMENT_RESERVED
>;
