/**
 * A package whose parts hold annotations drawing their `w:id` from the space
 * tracked changes share, and the ids a saved package carries.
 */
import { ZipArchive } from "@stll/docx-core/zip";

import {
  ANNOTATION_ELEMENT_NAMES,
  REVISION_ELEMENT_NAMES,
} from "../docx/revisionIdNormalization";
import { buildRawPackage, SECTION } from "./documentShapes";

const WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const OMML = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const BY = `w:author="Reviewer" w:date="2026-01-01T00:00:00Z"`;
export const TEXTS = ["Alpha one", "Beta two", "Gamma three"] as const;

export const PARTS = ["body", "header", "footnote"] as const;
export type Part = (typeof PARTS)[number];

type Placed = { before: string; after: string } | { between: string };

/** Annotations the document model keeps: an editor's projection holds them. */
export const KEPT_ANNOTATIONS = {
  bookmark: (id: number): Placed => ({
    before: `<w:bookmarkStart w:id="${id}" w:name="mark${id}"/>`,
    after: `<w:bookmarkEnd w:id="${id}"/>`,
  }),
  bookmarkBetweenBlocks: (id: number): Placed => ({
    between: `<w:bookmarkStart w:id="${id}" w:name="mark${id}"/><w:bookmarkEnd w:id="${id}"/>`,
  }),
  commentRange: (id: number): Placed => ({
    before: `<w:commentRangeStart w:id="${id}"/>`,
    after: `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`,
  }),
  pointComment: (id: number): Placed => ({
    before: "",
    after: `<w:r><w:commentReference w:id="${id}"/></w:r>`,
  }),
  moveRange: (id: number): Placed => ({
    before: `<w:moveFromRangeStart w:id="${id}" w:name="move${id}" ${BY}/>`,
    after: `<w:moveFromRangeEnd w:id="${id}"/>`,
  }),
  /** A bookmark inside an equation's markup, which the model keeps as captured. */
  equationBookmark: (id: number): Placed => ({
    before: `<m:oMath xmlns:m="${OMML}"><w:bookmarkStart w:id="${id}" w:name="eq${id}"/><m:r><m:t>x</m:t></m:r><w:bookmarkEnd w:id="${id}"/></m:oMath>`,
    after: "",
  }),
  /** A move range whose ends stand between a table row's cells. */
  rowMoveRange: (id: number): Placed => ({
    between:
      `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>` +
      `<w:moveFromRangeStart w:id="${id}" w:name="row${id}" ${BY}/>` +
      `<w:tc><w:p>${run("Cell")}</w:p></w:tc>` +
      `<w:moveFromRangeEnd w:id="${id}"/></w:tr></w:tbl>`,
  }),
} as const;

export const ANNOTATIONS = {
  ...KEPT_ANNOTATIONS,
  /** A custom XML insertion range between two paragraphs. */
  rangeBetweenBlocks: (id: number): Placed => ({
    between: `<w:customXmlInsRangeStart w:id="${id}" ${BY}/><w:customXmlInsRangeEnd w:id="${id}"/>`,
  }),
  /** A custom XML deletion range inside a paragraph. */
  rangeInParagraph: (id: number): Placed => ({
    before: `<w:customXmlDelRangeStart w:id="${id}" ${BY}/>`,
    after: `<w:customXmlDelRangeEnd w:id="${id}"/>`,
  }),
  permission: (id: number): Placed => ({
    before: `<w:permStart w:id="${id}" w:edGrp="everyone"/>`,
    after: `<w:permEnd w:id="${id}"/>`,
  }),
} as const;
export type AnnotationKind = keyof typeof ANNOTATIONS;
export const ANNOTATION_KINDS = Object.keys(ANNOTATIONS).filter(
  (kind): kind is AnnotationKind => kind in ANNOTATIONS,
);
export const KEPT_KINDS = Object.keys(KEPT_ANNOTATIONS).filter(
  (kind): kind is keyof typeof KEPT_ANNOTATIONS => kind in KEPT_ANNOTATIONS,
);
export const COMMENT_KINDS: ReadonlySet<AnnotationKind> = new Set([
  "commentRange",
  "pointComment",
]);

export type Annotation = { kind: AnnotationKind; part: Part; id: number };
const run = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

/** One part's paragraphs, each annotation placed by its kind. */
const partXml = (
  part: Part,
  annotations: readonly Annotation[],
  repeated: number | null,
): string => {
  const mine = annotations.filter((annotation) => annotation.part === part);
  return TEXTS.map((text, index) => {
    let inner = run(text);
    let between = "";
    for (const [order, { kind, id }] of mine.entries()) {
      if (order % TEXTS.length !== index) continue;
      const placed = ANNOTATIONS[kind](id);
      if ("between" in placed) between += placed.between;
      else inner = placed.before + inner + placed.after;
    }
    if (part === "body" && repeated !== null && index > 0)
      inner += `<w:ins w:id="${repeated}" ${BY}>${run(" added")}</w:ins>`;
    return `<w:p>${inner}</w:p>${between}`;
  }).join("");
};

export type AnnotatedPackage = {
  annotations: readonly Annotation[];
  /** An insertion id two body paragraphs repeat, which opening renumbers. */
  repeated: number | null;
};

/** A package whose body, header and footnote hold `annotations`. */
export const buildAnnotatedPackage = async ({
  annotations,
  repeated,
}: AnnotatedPackage): Promise<ArrayBuffer> => {
  const comments = annotations
    .filter(({ kind }) => COMMENT_KINDS.has(kind))
    .map(
      ({ id }) =>
        `<w:comment w:id="${id}" ${BY}><w:p>${run(`Remark ${id}`)}</w:p></w:comment>`,
    )
    .join("");
  const bytes = await buildRawPackage({
    body:
      partXml("body", annotations, repeated) +
      "<w:p/>" +
      `<w:p>${run("Noted")}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>` +
      SECTION(`<w:headerReference w:type="default" r:id="rIdH"/>`),
    styles: `<w:styles xmlns:w="${WML}"/>`,
    parts: [
      {
        path: "word/header1.xml",
        contentType: `${WML_CT}.header+xml`,
        relationshipType: "header",
        relationshipId: "rIdH",
        body: `<w:hdr xmlns:w="${WML}">${partXml("header", annotations, null)}</w:hdr>`,
      },
      {
        path: "word/footnotes.xml",
        contentType: `${WML_CT}.footnotes+xml`,
        relationshipType: "footnotes",
        relationshipId: "rIdF",
        body:
          `<w:footnotes xmlns:w="${WML}">` +
          `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
          `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
          `<w:footnote w:id="1">${partXml("footnote", annotations, null)}</w:footnote></w:footnotes>`,
      },
      {
        path: "word/comments.xml",
        contentType: `${WML_CT}.comments+xml`,
        relationshipType: "comments",
        relationshipId: "rIdC",
        body: `<w:comments xmlns:w="${WML}">${comments}</w:comments>`,
      },
    ],
  });
  return bytes.slice().buffer;
};

export type PackageIds = {
  revisions: Set<number>;
  annotations: Set<number>;
  /** The ids of comment definitions, which are annotations too. */
  comments: Set<number>;
};

/** The ids of every revision record and annotation in the package's word parts. */
export const packageIds = async (docx: ArrayBuffer): Promise<PackageIds> => {
  const zip = await ZipArchive.read(docx);
  const ids: PackageIds = {
    revisions: new Set(),
    annotations: new Set(),
    comments: new Set(),
  };
  for (const path of zip.paths()) {
    if (!path.startsWith("word/") || !path.endsWith(".xml")) continue;
    const xml = (await zip.entry(path)?.text()) ?? "";
    for (const [, name, id] of xml.matchAll(
      /<w:([A-Za-z]+)\b[^>]*?\sw:id="(-?\d+)"/gu,
    )) {
      if (name === undefined || id === undefined) continue;
      if (name === "comment") ids.comments.add(Number(id));
      if (ANNOTATION_ELEMENT_NAMES.has(name)) ids.annotations.add(Number(id));
      else if (REVISION_ELEMENT_NAMES.has(name)) ids.revisions.add(Number(id));
    }
  }
  return ids;
};
