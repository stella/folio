/**
 * A package names its main document through the `officeDocument` relationship,
 * and nothing requires that name to be `word/document.xml`: some producers write
 * `word/document2.xml`. The parts the main document names by relationship
 * (styles, numbering, settings, notes, comments and the like, ECMA-376 Part 1
 * §11.3) are not bound to their conventional names either. Every reader and
 * writer here works at the standard paths, so a package opens with those parts
 * moved there, and every save reads the package it writes over through
 * {@link readPackageForSave}, which moves them the same way. Which part a
 * package names as its main document is answered by
 * {@link mainDocumentPartPath} alone.
 */

import { readDocxZip, ZipArchive } from "@stll/docx-core/zip";

import { resolvePackageRelationshipTarget } from "./packageParts";

const STANDARD_PATH = "word/document.xml";
const STANDARD_RELATIONSHIPS_PATH = "word/_rels/document.xml.rels";
const PACKAGE_RELATIONSHIPS_PATH = "_rels/.rels";
const CONTENT_TYPES_PATH = "[content_types].xml";
const OFFICE_DOCUMENT_TYPE = /\/officeDocument["']/u;
const WORD_MAIN_CONTENT_TYPE = /wordprocessingml\.[a-z.]*main\+xml/iu;

/** The reads that find a package's main document. */
export type PackagePartReader = {
  paths: () => readonly string[];
  text: (path: string) => Promise<string | undefined>;
};

const zipPartReader = (zip: ZipArchive): PackagePartReader => ({
  paths: () => zip.paths(),
  text: async (path) => await zip.entry(path)?.text(),
});

const entryNamed = (
  source: Pick<PackagePartReader, "paths">,
  lowerPath: string,
) => source.paths().find((path) => path.toLowerCase() === lowerPath);

const directoryOf = (part: string): string => {
  const slash = part.lastIndexOf("/");
  return part.slice(0, slash + 1);
};

const relationshipsPathOf = (part: string): string => {
  const slash = part.lastIndexOf("/");
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
};

/** A relationship's relative target as an absolute part name. */
const absolutePartPath = (directory: string, relative: string): string => {
  const segments: string[] = [];
  for (const segment of `${directory}${relative}`.split("/")) {
    if (segment === "..") segments.pop();
    else if (segment !== "" && segment !== ".") segments.push(segment);
  }
  return `/${segments.join("/")}`;
};

const escapeForRegExp = (text: string): string =>
  text.replaceAll(/[.*+?^${}()|[\]\\]/gu, String.raw`\$&`);

const targetOf = (element: string): string | null =>
  /\bTarget\s*=\s*["']([^"']+)["']/u.exec(element)?.[1] ?? null;

type DeclaredMainDocument = {
  packagePath: string;
  packageXml: string;
  relationship: string;
  /** The entry the relationship names, spelled as the archive spells it. */
  part: string;
};

const declaredMainDocument = async (
  reader: PackagePartReader,
): Promise<DeclaredMainDocument | undefined> => {
  const packagePath = entryNamed(reader, PACKAGE_RELATIONSHIPS_PATH);
  if (packagePath === undefined) return undefined;
  const packageXml = await reader.text(packagePath);
  if (packageXml === undefined) return undefined;
  const relationship = [
    ...packageXml.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/gu),
  ]
    .map(([element]) => element)
    .find((element) => OFFICE_DOCUMENT_TYPE.test(element));
  const target = relationship && targetOf(relationship);
  if (!relationship || !target) return undefined;
  const lowerPath = resolvePackageRelationshipTarget(
    target,
    PACKAGE_RELATIONSHIPS_PATH,
  );
  if (lowerPath === undefined) return undefined;
  const part = entryNamed(reader, lowerPath);
  if (part === undefined) return undefined;
  return { packagePath, packageXml, relationship, part };
};

/**
 * The part the package's `officeDocument` relationship names, as the archive
 * spells it, or `undefined` when the package names no part it holds.
 */
export const mainDocumentPartPath = async (
  source: ZipArchive | PackagePartReader,
): Promise<string | undefined> =>
  (
    await declaredMainDocument(
      source instanceof ZipArchive ? zipPartReader(source) : source,
    )
  )?.part;

const overrideFor = (part: string): RegExp =>
  new RegExp(
    String.raw`<(?:\w+:)?Override\b[^>]*PartName\s*=\s*["']/${escapeForRegExp(part)}["'][^>]*>`,
    "iu",
  );

const RELATIONSHIP_ELEMENT = /<(?:\w+:)?Relationship\b[^>]*>/gu;
const EXTERNAL_TARGET = /TargetMode\s*=\s*["']External["']/iu;

type MovePartOptions = {
  zip: ZipArchive;
  contentTypes: string;
  /** The part as the archive spells it. */
  from: string;
  /** Its standard path. */
  to: string;
};

/**
 * Move one part, with its relationships, to `to`; returns the content types
 * naming it there. Relative targets of its relationships are anchored where
 * the part was, and a part already at `to` is replaced.
 */
const movePart = async ({
  zip,
  contentTypes,
  from,
  to,
}: MovePartOptions): Promise<string | undefined> => {
  const bytes = await zip.entry(from)?.bytes();
  if (bytes === undefined) return undefined;

  const relationshipsPath = entryNamed(
    zip,
    relationshipsPathOf(from).toLowerCase(),
  );
  const relationships =
    relationshipsPath === undefined
      ? undefined
      : await zip.entry(relationshipsPath)?.text();
  const directory = directoryOf(from);
  const anchored =
    relationships === undefined || directory === directoryOf(to)
      ? relationships
      : relationships.replaceAll(RELATIONSHIP_ELEMENT, (element) =>
          EXTERNAL_TARGET.test(element)
            ? element
            : element.replace(
                /\bTarget\s*=\s*(["'])(?!\/)([^"']+)\1/u,
                (_match, quote: string, relative: string) => {
                  const absolute = absolutePartPath(directory, relative);
                  return `Target=${quote}${absolute}${quote}`;
                },
              ),
        );

  zip.delete(from);
  if (relationshipsPath !== undefined) zip.delete(relationshipsPath);
  const replaced = entryNamed(zip, to.toLowerCase());
  if (replaced !== undefined) zip.delete(replaced);
  const replacedRelationships = entryNamed(
    zip,
    relationshipsPathOf(to).toLowerCase(),
  );
  if (replacedRelationships !== undefined) zip.delete(replacedRelationships);

  zip.set(to, bytes);
  if (anchored !== undefined) zip.set(relationshipsPathOf(to), anchored);
  const declared = overrideFor(from).exec(contentTypes)?.[0];
  const withoutReplaced = contentTypes.replace(overrideFor(to), "");
  return declared === undefined
    ? withoutReplaced
    : withoutReplaced.replace(
        overrideFor(from),
        declared.replace(/PartName\s*=\s*(["'])[^"']+\1/u, `PartName="/${to}"`),
      );
};

/** Moves the main document to the standard path. Returns whether it moved. */
const moveMainDocument = async (
  zip: ZipArchive,
  contentTypesPath: string,
): Promise<boolean> => {
  const declaredMain = await declaredMainDocument(zipPartReader(zip));
  if (
    declaredMain === undefined ||
    declaredMain.part.toLowerCase() === STANDARD_PATH
  )
    return false;
  const contentTypes = await zip.entry(contentTypesPath)?.text();
  if (contentTypes === undefined) return false;
  const { packagePath, packageXml, relationship, part } = declaredMain;

  const declared = overrideFor(part).exec(contentTypes)?.[0];
  if (declared === undefined || !WORD_MAIN_CONTENT_TYPE.test(declared)) {
    return false;
  }
  const moved = await movePart({
    zip,
    contentTypes,
    from: part,
    to: STANDARD_PATH,
  });
  if (moved === undefined) return false;
  zip.set(
    packagePath,
    packageXml.replace(
      relationship,
      relationship.replace(
        /\bTarget\s*=\s*(["'])[^"']+\1/u,
        `Target="${STANDARD_PATH}"`,
      ),
    ),
  );
  zip.set(contentTypesPath, moved);
  return true;
};

const TRANSITIONAL_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const STRICT_RELATIONSHIPS =
  "http://purl.oclc.org/ooxml/officeDocument/relationships/";
const OFFICE_EXTENSION_RELATIONSHIPS = "http://schemas.microsoft.com/office/";

/**
 * The parts the main document names by relationship type (ECMA-376 Part 1,
 * §11.3) and the path every reader and writer here finds each at. A type
 * names its part in either the Transitional or the Strict namespace.
 */
const STANDARD_RELATED_PARTS: readonly {
  readonly types: readonly string[];
  readonly path: string;
}[] = [
  ...(
    [
      ["styles", "word/styles.xml"],
      ["numbering", "word/numbering.xml"],
      ["settings", "word/settings.xml"],
      ["webSettings", "word/webSettings.xml"],
      ["fontTable", "word/fontTable.xml"],
      ["theme", "word/theme/theme1.xml"],
      ["footnotes", "word/footnotes.xml"],
      ["endnotes", "word/endnotes.xml"],
      ["comments", "word/comments.xml"],
    ] as const
  ).map(([name, path]) => ({
    types: [
      `${TRANSITIONAL_RELATIONSHIPS}${name}`,
      `${STRICT_RELATIONSHIPS}${name}`,
    ],
    path,
  })),
  {
    types: [
      `${OFFICE_EXTENSION_RELATIONSHIPS}2011/relationships/commentsExtended`,
    ],
    path: "word/commentsExtended.xml",
  },
  {
    types: [
      `${OFFICE_EXTENSION_RELATIONSHIPS}2016/09/relationships/commentsIds`,
    ],
    path: "word/commentsIds.xml",
  },
  {
    types: [
      `${OFFICE_EXTENSION_RELATIONSHIPS}2018/08/relationships/commentsExtensible`,
    ],
    path: "word/commentsExtensible.xml",
  },
  {
    types: [`${OFFICE_EXTENSION_RELATIONSHIPS}2011/relationships/people`],
    path: "word/people.xml",
  },
];

const typeOf = (element: string): string | null =>
  /\bType\s*=\s*["']([^"']+)["']/u.exec(element)?.[1] ?? null;

/** A relationship target of the main document as an archive path. */
const mainTargetPath = (target: string): string =>
  (target.startsWith("/")
    ? absolutePartPath("", target.slice(1))
    : absolutePartPath(directoryOf(STANDARD_PATH), target)
  ).slice(1);

/**
 * Moves each part the main document names by a known relationship type to
 * its standard path. Returns whether any moved. A part stays put when another
 * relationship of the main document already names its standard path.
 */
const moveRelatedParts = async (
  zip: ZipArchive,
  contentTypesPath: string,
): Promise<boolean> => {
  const relationshipsPath = entryNamed(zip, STANDARD_RELATIONSHIPS_PATH);
  if (relationshipsPath === undefined) return false;
  const relationships = await zip.entry(relationshipsPath)?.text();
  let contentTypes = await zip.entry(contentTypesPath)?.text();
  if (relationships === undefined || contentTypes === undefined) return false;

  const elements = [...relationships.matchAll(RELATIONSHIP_ELEMENT)]
    .map(([element]) => element)
    .filter((element) => !EXTERNAL_TARGET.test(element));
  const named = new Set(
    elements.flatMap((element) => {
      const target = targetOf(element);
      return target === null ? [] : [mainTargetPath(target).toLowerCase()];
    }),
  );

  let rewritten = relationships;
  for (const { types, path } of STANDARD_RELATED_PARTS) {
    const element = elements.find((candidate) =>
      types.includes(typeOf(candidate) ?? ""),
    );
    const target = element === undefined ? null : targetOf(element);
    if (element === undefined || target === null) continue;
    const from = entryNamed(zip, mainTargetPath(target).toLowerCase());
    if (from === undefined || from.toLowerCase() === path.toLowerCase()) {
      continue;
    }
    if (named.has(path.toLowerCase())) continue;
    // oxlint-disable-next-line no-await-in-loop -- each move rewrites the content types the next one reads
    const moved = await movePart({ zip, contentTypes, from, to: path });
    if (moved === undefined) continue;
    contentTypes = moved;
    named.add(path.toLowerCase());
    rewritten = rewritten.replace(
      element,
      element.replace(
        /\bTarget\s*=\s*(["'])[^"']+\1/u,
        `Target="${path.slice(directoryOf(STANDARD_PATH).length)}"`,
      ),
    );
  }
  if (rewritten === relationships) return false;
  zip.set(relationshipsPath, rewritten);
  zip.set(contentTypesPath, contentTypes);
  return true;
};

/**
 * Moves the main document, and each part it names by a known relationship
 * type, to the standard path every reader and writer here works at. Returns
 * whether anything moved. What is not a word processing main part, a theme
 * package say, stays put.
 */
export const moveToStandardPartPaths = async (
  zip: ZipArchive,
): Promise<boolean> => {
  const contentTypesPath = entryNamed(zip, CONTENT_TYPES_PATH);
  if (contentTypesPath === undefined) return false;
  const movedMain = await moveMainDocument(zip, contentTypesPath);
  if ((await mainDocumentPartPath(zip))?.toLowerCase() !== STANDARD_PATH) {
    return movedMain;
  }
  const movedRelated = await moveRelatedParts(zip, contentTypesPath);
  return movedMain || movedRelated;
};

/**
 * The package a save writes over, with its main document at the standard
 * path. Every save entry that takes the bytes of an opened package reads them
 * here, so bytes handed over as the producer wrote them save to one main part
 * exactly as the bytes the reader kept do.
 */
export const readPackageForSave = async (
  bytes: Uint8Array | ArrayBuffer,
): Promise<ZipArchive> => {
  const zip = await readDocxZip(bytes);
  await moveToStandardPartPaths(zip);
  return zip;
};
