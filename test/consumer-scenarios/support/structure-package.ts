/**
 * Story parts in and out of a package for the structure oracle, by the
 * package's own relationships, with nothing of folio's reader.
 */

import { readXml } from "@stll/docx-core/xml";
import { readDocxZip, ZipArchive } from "@stll/docx-core/zip";

import {
  describeMismatches,
  diffStructure,
  isW,
  parseXml,
  type StoryParts,
  type StructureMismatch,
  structureOf,
  type StructureOptions,
  type StructureView,
  wAttr,
  type XmlNode,
} from "./structure-signature.ts";

export type PackageStories = StoryParts & {
  /** Part names, for writing stories back. */
  paths: { document: string; footnotes?: string; endnotes?: string };
};

const REL_TYPE_SUFFIX = {
  document: "/officeDocument",
  footnotes: "/footnotes",
  endnotes: "/endnotes",
} as const;

const relationships = (
  xml: string,
): { id: string; type: string; target: string }[] =>
  [...xml.matchAll(/<(?:\w+:)?Relationship\b([^>]*)>/gu)].map((match) => {
    const attrs = match[1] ?? "";
    const value = (name: string) =>
      new RegExp(`\\b${name}="([^"]*)"`, "u").exec(attrs)?.[1] ?? "";
    return { id: value("Id"), type: value("Type"), target: value("Target") };
  });

const resolvePart = (base: string, target: string): string => {
  if (target.startsWith("/")) return target.slice(1);
  const parts = base.split("/").slice(0, -1);
  for (const segment of target.split("/")) {
    if (segment === "..") parts.pop();
    else if (segment !== ".") parts.push(segment);
  }
  return parts.join("/");
};

const relsOf = (part: string): string => {
  const slash = part.lastIndexOf("/");
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
};

export const readStories = async (
  bytes: Uint8Array,
  editLinks?: Map<string, string>,
): Promise<PackageStories> => {
  const zip = await ZipArchive.read(bytes);
  const text = async (path: string) => {
    const entry = zip.entry(path);
    return entry === undefined ? undefined : await entry.text();
  };
  const root = await text("_rels/.rels");
  const main = relationships(root ?? "").find(({ type }) =>
    type.endsWith(REL_TYPE_SUFFIX.document),
  );
  const documentPath =
    main === undefined ? "word/document.xml" : resolvePart("", main.target);
  const document = await text(documentPath);
  if (document === undefined)
    throw new Error(`structure: no main part ${documentPath}`);
  const relXml = await text(relsOf(documentPath));
  const documentRels = relationships(relXml ?? "");
  const storyPath = (kind: "footnotes" | "endnotes") => {
    const found = documentRels.find(({ type }) =>
      type.endsWith(REL_TYPE_SUFFIX[kind]),
    );
    return found === undefined
      ? undefined
      : resolvePart(documentPath, found.target);
  };
  const footnotesPath = storyPath("footnotes");
  const endnotesPath = storyPath("endnotes");
  if (editLinks) {
    // Relationship ids are local to a story and can be reassigned on save.
    const add = (story: string, xml: string | undefined) => {
      if (!xml) return;
      for (const rel of parseXml(xml).kids[0]?.kids ?? []) {
        const id = rel.attrs.get("Id");
        if (rel.tag !== "Relationship" || !id) continue;
        editLinks.set(
          story + ":" + id,
          JSON.stringify([
            rel.attrs.get("Type"),
            rel.attrs.get("TargetMode") ?? "Internal",
            rel.attrs.get("Target"),
          ]),
        );
      }
    };
    add("main", relXml);
    if (footnotesPath) add("fn", await text(relsOf(footnotesPath)));
    if (endnotesPath) add("en", await text(relsOf(endnotesPath)));
  }
  return {
    document,
    footnotes:
      footnotesPath === undefined
        ? null
        : ((await text(footnotesPath)) ?? null),
    endnotes:
      endnotesPath === undefined ? null : ((await text(endnotesPath)) ?? null),
    paths: {
      document: documentPath,
      ...(footnotesPath === undefined ? {} : { footnotes: footnotesPath }),
      ...(endnotesPath === undefined ? {} : { endnotes: endnotesPath }),
    },
  };
};

/** Compare an edit against each story's own link targets and field instructions. */
export const rejectedEditSignature = async (
  bytes: Uint8Array,
  document?: string,
) => {
  const editLinks = new Map<string, string>();
  const stories = await readStories(bytes, editLinks);
  return structureOf(
    document === undefined ? stories : { ...stories, document },
    "reject",
    { comments: false, editLinks },
  );
};

/** `bytes` with its story parts replaced; every other part as it was. */
export const writeStories = async (
  bytes: Uint8Array,
  paths: PackageStories["paths"],
  stories: { document: string; footnotes?: string | null },
): Promise<Uint8Array> => {
  const zip = await ZipArchive.read(bytes);
  zip.set(paths.document, stories.document);
  if (paths.footnotes !== undefined && typeof stories.footnotes === "string")
    zip.set(paths.footnotes, stories.footnotes);
  return await zip.generate();
};

export const signatureOfPackage = async (
  bytes: Uint8Array,
  view: StructureView,
  options: StructureOptions = {},
) => structureOf(await readStories(bytes), view, options);

const REVIEW_MARKUP = new Set([
  "ins",
  "del",
  "moveFrom",
  "moveTo",
  "cellIns",
  "cellDel",
  "cellMerge",
  "rPrChange",
  "pPrChange",
  "sectPrChange",
  "tblPrChange",
  "tblPrExChange",
  "trPrChange",
  "tcPrChange",
  "customXmlInsRangeStart",
  "customXmlDelRangeStart",
  "customXmlMoveFromRangeStart",
  "customXmlMoveToRangeStart",
]);

/** A run that holds nothing but its properties: a change there changes nothing. */
const isEmptyRun = (node: XmlNode): boolean =>
  isW(node, "r") && node.kids.every((kid) => isW(kid, "rPr"));

/**
 * Block content (a table or a paragraph) inside an inline control of a
 * paragraph: markup no schema admits, which a reader keeps whole and does not
 * review.
 */
const isBlockInsideInlineControl = (node: XmlNode, parent: XmlNode): boolean =>
  isW(parent, "p") &&
  isW(node, "sdt") &&
  node.kids.some(
    (kid) =>
      isW(kid, "sdtContent") &&
      kid.kids.some((block) => isW(block, "tbl") || isW(block, "p")),
  );

/**
 * Whether a story carries a reviewable revision: one in a run that holds
 * something, outside block content an inline control wraps.
 */
export const hasTrackedMarkup = (xml: string): boolean => {
  const pending = [parseXml(xml)];
  for (let node = pending.pop(); node !== undefined; node = pending.pop()) {
    if (isW(node, node.tag) && REVIEW_MARKUP.has(node.tag)) return true;
    for (const child of node.kids)
      if (!isEmptyRun(child) && !isBlockInsideInlineControl(child, node))
        pending.push(child);
  }
  return false;
};

export type ResolutionCheck = {
  /** Differences from the expected structure; empty when it matches. */
  mismatches: StructureMismatch[];
  /**
   * The output still carries tracked markup (a change held by a locked
   * content control, say). Its structure is still checked in `view`, where
   * a change left pending reads as resolved.
   */
  pending: boolean;
};

/**
 * Whether `output`, the result of resolving every change of `input` the
 * `view` way, has the structure the raw input reads with in that view.
 * With `expected` (an endpoint a mutator or a test wrote by hand), the
 * structure that endpoint reads with in the view instead.
 */
export const checkResolution = async ({
  input,
  output,
  view,
  expected,
  options,
}: {
  input: Uint8Array;
  output: Uint8Array;
  view: StructureView;
  expected?: Uint8Array;
  options?: StructureOptions;
}): Promise<ResolutionCheck> => {
  const want = await signatureOfPackage(expected ?? input, view, options);
  const stories = await readStories(output);
  return {
    mismatches: diffStructure(want, structureOf(stories, view, options)),
    pending: hasTrackedMarkup(stories.document),
  };
};

/**
 * A redline of `original` against `revised`: accepted it must have the
 * revised document's structure, rejected the original's.
 */
export const checkRedline = async ({
  original,
  revised,
  redline,
}: {
  original: Uint8Array;
  revised: Uint8Array;
  redline: Uint8Array;
}): Promise<{ accept: StructureMismatch[]; reject: StructureMismatch[] }> => ({
  accept: diffStructure(
    await signatureOfPackage(revised, "accept"),
    await signatureOfPackage(redline, "accept"),
  ),
  reject: diffStructure(
    await signatureOfPackage(original, "accept"),
    await signatureOfPackage(redline, "reject"),
  ),
});

export type RawCommentRangeStory =
  | { type: "main" }
  | { type: "footnote"; noteId: number }
  | { type: "endnote"; noteId: number }
  | { type: "header" | "footer"; relationshipId: string };

/**
 * Scan raw saved XML for WordprocessingML commentRangeStart / commentRangeEnd
 * markers before `parseDocx` repairs unpaired references.
 */
export const rawStoryCommentRangePresence = async (
  bytes: Uint8Array,
  story: RawCommentRangeStory,
): Promise<{ rawStart: Set<number>; rawEnd: Set<number> }> => {
  const rawStart = new Set<number>();
  const rawEnd = new Set<number>();
  const stories = await readStories(bytes);
  let xml: string | null | undefined;
  if (story.type === "main") {
    xml = stories.document;
  } else if (story.type === "footnote") {
    xml = stories.footnotes;
  } else if (story.type === "endnote") {
    xml = stories.endnotes;
  } else {
    const zip = await readDocxZip(bytes);
    const relXml = await zip.entry(relsOf(stories.paths.document))?.text();
    const rel = relationships(relXml ?? "").find(
      ({ id }) => id === story.relationshipId,
    );
    const partPath = rel
      ? resolvePart(stories.paths.document, rel.target)
      : undefined;
    xml =
      partPath === undefined ? undefined : await zip.entry(partPath)?.text();
  }
  if (xml === undefined || xml === null) {
    throw new Error(
      `saved package is missing XML part for story ${JSON.stringify(story)}`,
    );
  }
  if (readXml(xml, { conformance: "ooxml" }).status !== "parsed") {
    throw new Error(
      `failed to parse XML part for story ${JSON.stringify(story)}`,
    );
  }
  const visit = (node: XmlNode): void => {
    if (isW(node, "commentRangeStart")) {
      const id = Number(wAttr(node, "id"));
      if (Number.isSafeInteger(id)) rawStart.add(id);
    } else if (isW(node, "commentRangeEnd")) {
      const id = Number(wAttr(node, "id"));
      if (Number.isSafeInteger(id)) rawEnd.add(id);
    }
    for (const kid of node.kids) visit(kid);
  };
  const root = parseXml(xml).kids[0];
  if (root !== undefined) {
    if (story.type === "footnote" || story.type === "endnote") {
      const noteTag = story.type;
      const noteId = String(story.noteId);
      for (const kid of root.kids) {
        if (isW(kid, noteTag) && wAttr(kid, "id") === noteId) {
          visit(kid);
        }
      }
    } else {
      visit(root);
    }
  }
  return { rawStart, rawEnd };
};

export { describeMismatches };
