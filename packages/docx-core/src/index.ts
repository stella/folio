export type {
  BlockContent,
  BreakContent,
  Document,
  DocumentBackground,
  DocumentBackgroundDrawing,
  DocumentBody,
  DocxConformanceClass,
  DocxPackage,
  Paragraph,
  ParagraphContent,
  PositionalTab,
  Run,
  RunContent,
  SectionProperties,
  Style,
  Table,
  TableCell,
  TableRow,
  TextContent,
} from "./model/document";
export { DOCX_CONFORMANCE_CLASSES } from "./model/document";
export {
  finalizeParagraphFormatting,
  isCanonicallyEmptyParagraphFormatting,
  setDocumentBodyComments,
} from "./model/document";

export {
  compileLegalSourceToDocument,
  compileLegalSourceToDocx,
  parseLegalSource,
  signatureCellLines,
  signaturePartyKey,
  validateLegalDraft,
} from "./legal-source";
export type {
  Autofix,
  CompiledLegalDocument,
  LegalDraft,
  LegalDraftBlock,
  LegalDraftDiagnostic,
  LegalSignatory,
  LegalSignatureParty,
  LegalSourceCompileOptions,
  LegalSourceCompileResult,
  LegalSourceDocxCompileResult,
  LegalSourceParseResult,
  SignatureCellLine,
} from "./legal-source";
export { compileMarkdownToContent } from "./markdown/content";
export type { MarkdownContent } from "./markdown/content";
export { sanitizeExternalUrl } from "./markdown/href";
export { serializeDocumentToDocx } from "./serialize/docx";
export {
  assertValidOoxmlNumericId,
  assertValidOoxmlNumericIds,
  isValidOoxmlNumericId,
  mayContainInvalidOoxmlNumericIds,
  mayContainOoxmlNumericIds,
  isOoxmlNumericIdAttributeName,
  ooxmlNumericIdDomain,
  InvalidOoxmlNumericIdError,
} from "./serialize/numericIds";
export { pushOnOffElement, serializeOnOffElement } from "./serialize/xml";
export {
  escapeXmlAttribute,
  escapeXmlText,
  hasIllegalXmlCharacters,
  sanitizeXmlCharacters,
} from "./serialize/xmlEscape";
export { requiresXmlSpacePreserve } from "./serialize/textWhitespace";
export {
  assertValidDocumentModel,
  commentAuthorIssue,
  DOCX_PACKAGE_ISSUE_CODES,
  listDocxPackageIssues,
  trackedChangeAuthorIssue,
  validateDocxPackage,
  validateDocumentModel,
} from "./validate/docx";
export type {
  DocxPackageIssueCode,
  ValidateDocumentModelIssue,
  ValidateDocumentModelResult,
  ValidateDocxPackageResult,
} from "./validate/docx";
