/**
 * The field characters a field that spans paragraphs is read as. Such a
 * field cannot be one inline atom: its `begin`, instruction, `separate` and
 * `end` stand apart, each kept as the markup it was written as. A table of
 * contents is the common one: it opens in its first entry and closes in its
 * last, so an entry a revision adds or removes there moves the character.
 */

import { canonicalJson } from "../utils/canonicalJson";

const FIELD_CHARACTER_XML =
  /^(?:<w:r(?:\s[^>]*)?>(?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?)?(?:<w:fldChar\b[^>]*\/>|<w:fldChar\b[^>]*>(?:(?!<\/w:fldChar>)[\s\S])*<\/w:fldChar>|<w:instrText\b[^>]*>[^<]*<\/w:instrText>)(?:<\/w:r>)?$/;

/**
 * The identity of a field character kept as `xml`, or `null` for any other
 * markup. Revision-session ids are no document fact of it.
 */
export const fieldCharacterKey = (xml: string): string | null => {
  if (!FIELD_CHARACTER_XML.test(xml)) return null;
  return canonicalJson({
    type: "fieldCharacter",
    xml: xml.replaceAll(/\sw:rsid\w*="[^"]*"/g, ""),
  });
};

/**
 * Annotation markup written between runs — proofing marks, editing
 * permission bounds, custom XML range bounds. No revision records adding or
 * removing one, so like a bookmark it says nothing about where an atom is
 * restored: a revised document's grammar mark beside a field is no structure
 * a redline could reproduce.
 */
const UNREVISABLE_ANNOTATION_XML =
  /^<(?:[\w.-]+:)?(?:proofErr|permStart|permEnd|customXml(?:Del|Ins|MoveFrom|MoveTo)Range(?:Start|End))[\s/>]/;

export const isUnrevisableAnnotationXml = (xml: string): boolean =>
  UNREVISABLE_ANNOTATION_XML.test(xml);
