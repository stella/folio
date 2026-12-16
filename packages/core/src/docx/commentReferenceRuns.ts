/**
 * The run around a `w:commentReference`. The model holds only the comment's
 * id, so a rewritten paragraph spells the run anew; the run the source held
 * for the same comment, with its style, language and revision ids, goes back
 * in its place when the package is saved.
 */
import { Result } from "better-result";

import { readDocxZip, type ZipArchive } from "@stll/docx-core/zip";

import { readPackageForSave } from "./mainDocumentPart";
import {
  getAttributeByNamespaceUri,
  getLocalName,
  getTextContent,
  parseXmlDocument,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

/** The run a comment reference is written in. */
export const commentReferenceRun = (id: number): string =>
  `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;

const WRITTEN_RUN = new RegExp(
  commentReferenceRun(0)
    .replaceAll(/[.*+?^${}()|[\]\\]/gu, "\\$&")
    .replace('"0"', '"(-?\\d+)"'),
  "gu",
);

const WORD_ATTRIBUTES = String.raw`(?: w:[A-Za-z]+="[^"<>&]*")*`;

/**
 * A run that holds one reference, and before it only empty elements under the
 * `w` prefix. Its text stands in any part that binds `w` alike, so no other
 * namespace comes along; a change to the run's own properties has content and
 * does not match.
 */
const PLAIN_RUN = new RegExp(
  String.raw`<w:r${WORD_ATTRIBUTES}>(?:<w:rPr>(?:<w:[A-Za-z]+${WORD_ATTRIBUTES}\/>)*<\/w:rPr>)?<w:commentReference w:id="(\d+)"\/><\/w:r>`,
  "gu",
);

const REFERENCE =
  /<(?:[^\s<>/:]+:)?commentReference\s[^<>]*?\bid\s*=\s*["'](\d+)["']/gu;
const WORD_BINDING = /\sxmlns:w\s*=\s*["']([^"']*)["']/gu;

/** The parts a comment can be anchored in. */
const STORY_PART =
  /^word\/(?:[^/]+\/)*(?:document|header|footer|footnotes|endnotes)[^/]*\.xml$/iu;
const COMMENTS_PART = "word/comments.xml";

/** The one namespace a part binds `w` to, or `undefined` when it has several. */
const wordNamespaceOf = (xml: string): string | undefined => {
  const bound = new Set(
    Array.from(xml.matchAll(WORD_BINDING), ([, uri]) => uri),
  );
  return bound.size === 1 ? [...bound][0] : undefined;
};

type PartRuns = {
  wordNamespace: string;
  /** By comment id. */
  runs: ReadonlyMap<string, string>;
};

const partRunsOf = (xml: string): PartRuns | undefined => {
  const wordNamespace = wordNamespaceOf(xml);
  if (wordNamespace === undefined) return undefined;
  const references = new Map<string, number>();
  for (const [, id = ""] of xml.matchAll(REFERENCE))
    references.set(id, (references.get(id) ?? 0) + 1);
  const runs = new Map<string, string>();
  for (const [run, id = ""] of xml.matchAll(PLAIN_RUN))
    // Of two references to a comment the model keeps one, and does not say which.
    if (references.get(id) === 1) runs.set(id, run);
  return runs.size === 0 ? undefined : { wordNamespace, runs };
};

type CommentIdentity = { written: string; dated: boolean; text: string };

const wordAttribute = (element: XmlElement, name: string): string =>
  getAttributeByNamespaceUri(element, WORDPROCESSINGML_NAMESPACE_URIS, name) ??
  "";

/** The comments of a package by id, with what tells one from another. */
const commentsIn = async (
  zip: ZipArchive,
): Promise<ReadonlyMap<string, CommentIdentity>> => {
  const comments = new Map<string, CommentIdentity>();
  const xml = await zip.entry(COMMENTS_PART)?.text();
  const root = xml === undefined ? null : parseXmlDocument(xml);
  for (const comment of root?.elements ?? []) {
    if (getLocalName(comment.name ?? "") !== "comment") continue;
    const date = wordAttribute(comment, "date");
    comments.set(wordAttribute(comment, "id"), {
      written: JSON.stringify([wordAttribute(comment, "author"), date]),
      dated: date !== "",
      text: getTextContent(comment),
    });
  }
  return comments;
};

/** An id a deleted comment gave up may name another comment now. */
const isSameComment = (
  source: CommentIdentity | undefined,
  saved: CommentIdentity | undefined,
): boolean =>
  source !== undefined &&
  source.written === saved?.written &&
  (source.dated || source.text === saved.text);

type SourceRuns = {
  parts: ReadonlyMap<string, PartRuns>;
  comments: ReadonlyMap<string, CommentIdentity>;
};

/** The source package does not change, so every save of it reads this once. */
const sourceRunsByPackage = new WeakMap<ArrayBuffer, SourceRuns>();

const sourceRunsOf = async (source: ArrayBuffer): Promise<SourceRuns> => {
  const known = sourceRunsByPackage.get(source);
  if (known !== undefined) return known;
  const zip = await readPackageForSave(source);
  const parts = new Map<string, PartRuns>();
  for (const entry of zip.entries()) {
    if (!STORY_PART.test(entry.path)) continue;
    // oxlint-disable-next-line no-await-in-loop -- one part at a time bounds the text held at once
    const xml = await Result.tryPromise({
      try: () => entry.text(),
      catch: (cause) => cause,
    });
    // A part the document does not name is written back unread, so one that
    // does not inflate is no reason to refuse the save.
    if (xml.isErr()) continue;
    const part = partRunsOf(xml.value);
    if (part !== undefined) parts.set(entry.path, part);
  }
  const read = {
    parts,
    comments: parts.size === 0 ? new Map() : await commentsIn(zip),
  };
  sourceRunsByPackage.set(source, read);
  return read;
};

/** `saved` with each comment reference in the run `source` held it in. */
export const withSourceCommentReferenceRuns = async (
  saved: ArrayBuffer,
  source: ArrayBuffer,
): Promise<ArrayBuffer> => {
  const { parts, comments } = await sourceRunsOf(source);
  if (parts.size === 0) return saved;
  const zip = await readDocxZip(saved);
  const savedComments = await commentsIn(zip);
  let changed = false;
  for (const [path, { wordNamespace, runs }] of parts) {
    const entry = zip.entry(path);
    if (entry === undefined) continue;
    // oxlint-disable-next-line no-await-in-loop -- one part at a time bounds the text held at once
    const xml = await entry.text();
    if (wordNamespaceOf(xml) !== wordNamespace) continue;
    const rewritten = xml.replaceAll(WRITTEN_RUN, (written, id: string) =>
      isSameComment(comments.get(id), savedComments.get(id))
        ? (runs.get(id) ?? written)
        : written,
    );
    if (rewritten === xml) continue;
    zip.set(path, rewritten, { modified: entry.modified });
    changed = true;
  }
  return changed ? (await zip.generate({ level: 6 })).buffer : saved;
};
