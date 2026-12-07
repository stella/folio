/**
 * Word's layout fallback when an imported OOXML style hierarchy never supplies
 * `w:sz`. ECMA-376 deliberately leaves that terminal fallback to the consumer;
 * this value matches Word and is therefore applied by the DOCX composition
 * roots, while standalone ProseMirror documents keep the layout engine's 11pt
 * default.
 */
export const WORD_UNSPECIFIED_FONT_SIZE = 10;
