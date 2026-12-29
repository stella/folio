/**
 * Live text a source package holds inside a `w:del`, respelled on save.
 *
 * A word processor refuses such text. The writer spells it as deleted text,
 * but a save copies whatever nobody changed from the package it opened, so a
 * package that already holds it would keep it. Only the names of those text
 * elements change; every other byte of the saved part stays as it was.
 */
import { Result } from "better-result";

import {
  getXmlSourceRange,
  parseStreamingXmlWithSourceRanges,
} from "@stll/docx-core/xml";
import { readDocxZip, type ZipArchive } from "@stll/docx-core/zip";

import { readPackageForSave } from "./mainDocumentPart";
import { RESPELLED_NAMES } from "./serializer/capturedTextSpelling";
import {
  getChildElements,
  getLocalName,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

const DELETED_NAMES = RESPELLED_NAMES.deletedText;

/**
 * The tags that decide whether a part can hold live text in a deletion.
 * Comments, CDATA and processing instructions match whole, so that nothing
 * written in one is taken for a tag.
 */
const SPELLING_TAGS =
  /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)(?:[^\s<>/:!?]+:)?(del|t|instrText)(?=[\s/>])(?:"[^"]*"|'[^']*'|[^"'>])*>/gu;

/** A lexical check that spares almost every part the parse. */
const mayHoldLiveDeletedText = (xml: string): boolean => {
  if (!/[<:]del[\s>]/u.test(xml)) return false;
  let deletions = 0;
  for (const { 0: markup, 1: close, 2: name } of xml.matchAll(SPELLING_TAGS)) {
    if (name === undefined) continue;
    if (name !== "del") {
      if (deletions > 0) return true;
    } else if (close !== "") deletions -= 1;
    else if (!markup.endsWith("/>")) deletions += 1;
  }
  return false;
};

/** Elements whose text is spelled apart from a deletion around them. */
const SPELLS_ITS_OWN_TEXT: ReadonlySet<string> = new Set([
  "ins",
  "moveFrom",
  "moveTo",
  "p",
]);

/**
 * Text elements inside a deletion of their own paragraph that spell live
 * text. The paragraphs of a text box have revisions of their own.
 */
const liveDeletedText = (root: XmlElement): XmlElement[] => {
  const found: XmlElement[] = [];
  const pending = [{ node: root, deleted: false }];
  for (let next = pending.pop(); next !== undefined; next = pending.pop()) {
    let { deleted } = next;
    if (WORDPROCESSINGML_NAMESPACE_URIS.has(next.node.namespaceUri ?? "")) {
      const name = getLocalName(next.node.name);
      if (SPELLS_ITS_OWN_TEXT.has(name)) deleted = false;
      else if (name === "del") deleted = true;
      else if (deleted && DELETED_NAMES.has(name)) found.push(next.node);
    }
    for (const node of getChildElements(next.node))
      pending.push({ node, deleted });
  }
  return found;
};

/** `xml` with the live text of its deletions named as deleted text. */
export const withDeletedTextNames = (xml: string): string => {
  if (!mayHoldLiveDeletedText(xml)) return xml;
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  if (parsed.status !== "parsed") return xml;
  /** Where each name to replace begins, and what replaces it. */
  const names = new Map<number, { name: string; target: string }>();
  for (const root of getChildElements(parsed.value))
    for (const element of liveDeletedText(root)) {
      const range = getXmlSourceRange(element);
      const { name } = element;
      const target = DELETED_NAMES.get(getLocalName(name));
      if (!range || name === undefined || target === undefined) continue;
      const renamed = {
        name,
        target: name.replace(/[^:]+$/u, target),
      };
      names.set(range.start + "<".length, renamed);
      // The closing tag ends the range, so its opening bracket is before the end.
      const close = xml.lastIndexOf("</", range.end - 1);
      if (close > range.start) names.set(close + "</".length, renamed);
    }
  let respelled = "";
  let copied = 0;
  for (const [start, { name, target }] of [...names].toSorted(
    ([left], [right]) => left - right,
  )) {
    respelled += xml.slice(copied, start) + target;
    copied = start + name.length;
  }
  return respelled + xml.slice(copied);
};

/** The parts of a package that hold live text in a deletion, respelled. */
const respelledParts = async (
  zip: ZipArchive,
  paths: Iterable<string>,
): Promise<Map<string, string>> => {
  const parts = new Map<string, string>();
  for (const path of paths) {
    // oxlint-disable-next-line no-await-in-loop -- one part at a time bounds the text held at once
    const xml = await Result.tryPromise({
      try: async () => await zip.entry(path)?.text(),
      catch: (cause) => cause,
    });
    // A part that does not inflate is written back unread, as it was held.
    if (xml.isErr() || xml.value === undefined) continue;
    const respelled = withDeletedTextNames(xml.value);
    if (respelled !== xml.value) parts.set(path, respelled);
  }
  return parts;
};

const WORD_PART = /^word\/(?:[^/]+\/)*[^/]+\.xml$/iu;

/** The source package does not change, so every save of it reads this once. */
const sourcePartsByPackage = new WeakMap<ArrayBuffer, Promise<string[]>>();

const readSourceParts = async (source: ArrayBuffer): Promise<string[]> => {
  const zip = await readPackageForSave(source);
  const parts = await respelledParts(
    zip,
    zip.paths().filter((path) => WORD_PART.test(path)),
  );
  return [...parts.keys()];
};

/** `saved` without the live deleted text it copied from `source`. */
export const withSourceDeletedTextNames = async (
  saved: ArrayBuffer,
  source: ArrayBuffer,
): Promise<ArrayBuffer> => {
  let reading = sourcePartsByPackage.get(source);
  if (reading === undefined) {
    reading = readSourceParts(source);
    sourcePartsByPackage.set(source, reading);
  }
  const paths = await reading;
  if (paths.length === 0) return saved;
  const zip = await readDocxZip(saved);
  const parts = await respelledParts(zip, paths);
  if (parts.size === 0) return saved;
  for (const [path, xml] of parts) {
    const modified = zip.entry(path)?.modified;
    zip.set(path, xml, modified === undefined ? {} : { modified });
  }
  return (await zip.generate({ level: 6 })).buffer;
};
