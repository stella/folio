/**
 * Footnote/Endnote Serializer - Serialize footnotes/endnotes back to OOXML XML
 *
 * Converts the parsed Footnote[] / Endnote[] model back into valid
 * word/footnotes.xml / word/endnotes.xml. Reuses the same paragraph, table,
 * and block-SDT serializers the document body and header/footer serializers
 * use, so note bodies round-trip the full block model (runs, tracked changes,
 * fields, content controls) instead of a flattened subset.
 *
 * OOXML Reference:
 * - Footnotes root: w:footnotes; each note: w:footnote[@w:id][@w:type]
 * - Endnotes root:  w:endnotes;  each note: w:endnote[@w:id][@w:type]
 *
 * The document model only retains the normal (content) notes: the separator /
 * continuationSeparator notes Word requires are dropped during parsing
 * (`getNormalFootnotes`). Callers therefore must NOT overwrite the whole part
 * with this output — it would lose those separators. The selective save path
 * uses this serializer only to extract the edited note paragraph by `paraId`
 * and splices it into the original part, keeping separators and unedited notes
 * byte-exact.
 */

import { noteUsesCustomMark } from "@stll/docx-core/ops";

import type {
  BlockContent,
  Document,
  Endnote,
  Footnote,
} from "../../types/document";
import { hasNoteReferenceMark } from "../noteReferenceMark";
import { serializeBlockCustomXml } from "./blockCustomXmlSerializer";
import { serializeBlockSdt } from "./blockSdtSerializer";
import {
  serializeBookmarkMarker,
  serializeCommentRangeMarker,
  serializeMoveRangeMarker,
} from "./markupRangeAttributes";
import { serializeParagraph } from "./paragraphSerializer";
import {
  type OoxmlNamespacePrefix,
  serializePartElement,
} from "./partNamespaces";
import { serializeTable } from "./tableSerializer";

// Prefixes a notes part declares whether or not the bodies use them. Mirrors
// the header/footer baseline so note bodies carrying DrawingML, math, or
// raw-replayed SDT extensions land on a root that declares every prefix they
// might use.
const NOTE_BASELINE_PREFIXES = [
  "wpc",
  "mc",
  "o",
  "r",
  "m",
  "v",
  "a",
  "pic",
  "wp14",
  "wp",
  "w10",
  "w",
  "w14",
  "w15",
  "w16",
  "w16cex",
  "w16cid",
  "w16sdtdh",
  "w16se",
  "wpg",
  "wps",
] as const satisfies readonly OoxmlNamespacePrefix[];

type SerializeNotePartOptions = {
  sourceBindings?: ReadonlyMap<string, string> | undefined;
  elementName: "footnote" | "endnote";
  notes: readonly (Footnote | Endnote)[];
  body: string;
};

const serializeNotePart = ({
  elementName,
  notes,
  body,
  sourceBindings,
}: SerializeNotePartOptions): string =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  serializePartElement({
    partPath: `word/${elementName}s.xml`,
    rootName: `w:${elementName}s`,
    baselinePrefixes: NOTE_BASELINE_PREFIXES,
    sourceBindings,
    model: notes,
    body,
  });

/**
 * Serialize a block content item (paragraph, table, or block-level SDT) for a
 * note body.
 */
function serializeBlock(block: BlockContent): string {
  switch (block.type) {
    case "paragraph":
      return serializeParagraph(block);
    case "table":
      return serializeTable(block, serializeParagraph);
    case "blockSdt":
      return serializeBlockSdt(block, serializeBlock);
    case "blockCustomXml":
      return serializeBlockCustomXml(block, serializeBlock);
    case "preservedBlock":
      return block.xml;
    // The container declares the marker beside its blocks and the model keeps
    // it there, so the save writes it back between the same two siblings.
    case "bookmarkStart":
    case "bookmarkEnd":
      return serializeBookmarkMarker(block);
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
      return serializeMoveRangeMarker(block);
    case "commentRangeStart":
    case "commentRangeEnd":
      return serializeCommentRangeMarker(block);
    default: {
      const unreachable: never = block;
      return unreachable;
    }
  }
}

/**
 * Serialize a single note element. Footnotes and endnotes share the same
 * structure, differing only in the wrapper element name.
 */
function serializeNote(
  elementName: "footnote" | "endnote",
  note: Footnote | Endnote,
): string {
  const attrs: string[] = [];
  // Word emits w:type before w:id on typed (separator) notes; mirror that
  // ordering. Normal notes carry no type attribute.
  if (note.noteType && note.noteType !== "normal") {
    attrs.push(`w:type="${note.noteType}"`);
  }
  attrs.push(`w:id="${note.id}"`);

  const body = note.content.map((block) => serializeBlock(block)).join("");
  return `<w:${elementName} ${attrs.join(" ")}>${body}</w:${elementName}>`;
}

const NOTE_SEPARATOR_BODY =
  '<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>';

function serializeRequiredNoteSeparators(
  elementName: "footnote" | "endnote",
): string {
  return (
    `<w:${elementName} w:type="separator" w:id="-1">${NOTE_SEPARATOR_BODY}` +
    `<w:r><w:separator/></w:r></w:p></w:${elementName}>` +
    `<w:${elementName} w:type="continuationSeparator" w:id="0">${NOTE_SEPARATOR_BODY}` +
    `<w:r><w:continuationSeparator/></w:r></w:p></w:${elementName}>`
  );
}

type InsertNoteReferenceMarkOptions = {
  xml: string;
  elementName: "footnote" | "endnote";
  note: Footnote | Endnote;
  customMark: boolean;
};

function insertNoteReferenceMark({
  xml,
  elementName,
  note,
  customMark,
}: InsertNoteReferenceMarkOptions): string {
  if (customMark) return xml;
  // Both session modes create the same typed marker, including in deletion wrappers.
  if (hasNoteReferenceMark(elementName, note.content)) return xml;
  const paragraphOpen = /<w:p(?=[\s>])[^>]*>/u.exec(xml);
  if (!paragraphOpen) {
    const referenceParagraph =
      `<w:p><w:r><w:rPr><w:rStyle w:val="${elementName === "footnote" ? "FootnoteReference" : "EndnoteReference"}"/></w:rPr>` +
      `<w:${elementName}Ref/></w:r></w:p>`;
    return `${referenceParagraph}${xml}`;
  }

  const paragraphStart = paragraphOpen.index + paragraphOpen[0].length;
  const paragraphEnd = xml.indexOf("</w:p>", paragraphStart);
  const propertiesEnd = xml.indexOf("</w:pPr>", paragraphStart);
  const insertAt =
    propertiesEnd !== -1 && propertiesEnd < paragraphEnd
      ? propertiesEnd + "</w:pPr>".length
      : paragraphStart;
  const referenceRun =
    `<w:r><w:rPr><w:rStyle w:val="${elementName === "footnote" ? "FootnoteReference" : "EndnoteReference"}"/></w:rPr>` +
    `<w:${elementName}Ref/></w:r>`;
  return `${xml.slice(0, insertAt)}${referenceRun}${xml.slice(insertAt)}`;
}

/** What a new note part is written for. */
export type NewNotePartContext = {
  sourceBindings?: ReadonlyMap<string, string>;
  /** The document the notes belong to, which says whether a note's reference shows a custom mark. */
  document?: Document;
  /**
   * Notes the source package already has. Their content says whether they
   * show a reference mark, as read, edited and resolved; only a note new to
   * the package is given one.
   */
  sourceNoteIds?: ReadonlySet<number>;
};

type NewNotePartOptions = NewNotePartContext & {
  elementName: "footnote" | "endnote";
  notes: readonly (Footnote | Endnote)[];
};

function serializeNewNotePart({
  elementName,
  notes,
  document,
  sourceNoteIds,
  sourceBindings,
}: NewNotePartOptions): string {
  const serializedNotes = notes
    .map((note) => {
      const xml = serializeNote(elementName, note);
      return sourceNoteIds?.has(note.id) === true
        ? xml
        : insertNoteReferenceMark({
            xml,
            elementName,
            note,
            customMark: document ? noteUsesCustomMark(document, note) : false,
          });
    })
    .join("");
  return serializeNotePart({
    elementName,
    notes,
    sourceBindings,
    body: serializeRequiredNoteSeparators(elementName) + serializedNotes,
  });
}

/**
 * Serialize footnotes to a complete word/footnotes.xml string.
 *
 * @param footnotes - Notes to serialize (the model's normal footnotes).
 * @returns Complete footnotes.xml string.
 */
export function serializeFootnotes(
  footnotes: readonly Footnote[],
  sourceBindings?: ReadonlyMap<string, string>,
): string {
  return serializeNotePart({
    sourceBindings,
    elementName: "footnote",
    notes: footnotes,
    body: footnotes.map((fn) => serializeNote("footnote", fn)).join(""),
  });
}

/**
 * Serialize endnotes to a complete word/endnotes.xml string.
 *
 * @param endnotes - Notes to serialize (the model's normal endnotes).
 * @returns Complete endnotes.xml string.
 */
export function serializeEndnotes(
  endnotes: readonly Endnote[],
  sourceBindings?: ReadonlyMap<string, string>,
): string {
  return serializeNotePart({
    sourceBindings,
    elementName: "endnote",
    notes: endnotes,
    body: endnotes.map((en) => serializeNote("endnote", en)).join(""),
  });
}

/** Serialize a brand-new footnote part, including Word's required separators
 * and the automatic reference mark at the start of every normal note new to
 * the package. */
export function serializeNewFootnotesPart(
  footnotes: readonly Footnote[],
  context: NewNotePartContext = {},
): string {
  return serializeNewNotePart({
    ...context,
    elementName: "footnote",
    notes: footnotes,
  });
}

/** Serialize a brand-new endnote part, including Word's required separators
 * and the automatic reference mark at the start of every normal note new to
 * the package. */
export function serializeNewEndnotesPart(
  endnotes: readonly Endnote[],
  context: NewNotePartContext = {},
): string {
  return serializeNewNotePart({
    ...context,
    elementName: "endnote",
    notes: endnotes,
  });
}
