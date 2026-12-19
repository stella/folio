// Public DOCX entry point. Editor adapters use direct subpaths so that
// importing numbering helpers does not pull in the encrypted reader.
export { getCachedNumberingMap } from "./numberingParser";
export {
  isNumberingReference,
  mergeParagraphNumbering,
  NO_NUMBERING_NUM_ID,
  NO_PARAGRAPH_NUMBERING,
  paragraphNumberingFromSlots,
  paragraphNumberingLevel,
  paragraphNumberingReferenceId,
  paragraphNumberingSlots,
  readParagraphNumbering,
  resolveParagraphNumbering,
  sameEffectiveParagraphNumbering,
  sameStatedParagraphNumbering,
  type ParagraphNumberingOverride,
  type ParagraphNumberingSlots,
  type ResolvedParagraphNumbering,
} from "./numberingReference";
export {
  FOLIO_DOCUMENT_METADATA_PROPERTIES,
  FOLIO_DOCUMENT_PRIVACY_TRANSFORMS,
  FolioDocumentPrivacyArchiveError,
  InvalidFolioDocumentPrivacyOptionsError,
  isFolioDocumentPrivacyTransform,
  rewriteDocxMetadataPrivacy,
  type FolioDocumentMetadataProperty,
  type FolioDocumentPrivacyOptions,
  type FolioDocumentPrivacyReport,
  type FolioDocumentPrivacyTransform,
  type RewriteDocxMetadataPrivacyResult,
} from "./metadataPrivacy";
export { removeReviewHistory } from "./reviewHistoryRemoval";
export {
  applyLetterhead,
  LETTERHEAD_ERROR_CODES,
  LetterheadError,
  type ApplyLetterheadOptions,
  type ApplyLetterheadResult,
  type LetterheadErrorCode,
} from "./letterhead";
export {
  DOCX_ENCRYPTION_ERROR_CODES,
  DocxEncryptionError,
  decryptDocxIfNeeded,
  isDocxEncryptionError,
  openDocxBuffer,
  type DecryptDocxOptions,
  type DecryptDocxResult,
  type DocxEncryptionErrorCode,
} from "./encryption";
