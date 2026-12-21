/**
 * A tracked change and an annotation (a bookmark, a comment's range and mark,
 * a move or custom XML range, a permission range) draw their `w:id` from one
 * space. Some of those annotations the reader keeps and some it does not,
 * while a save writes them all; so every id folio mints, at opening or for an
 * edit, must be one no annotation of the package holds, in any part.
 */
import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import { EditorState, type Transaction } from "prosemirror-state";

import { sharedSpaceIds } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { applySuggestions } from "../ai-suggestions/apply";
import type { AISuggestion } from "../ai-suggestions/types";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { parseDocx } from "../docx/parser";
import {
  ANNOTATION_ELEMENT_NAMES,
  REVISION_ELEMENT_NAMES,
} from "../docx/revisionIdNormalization";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import {
  forEachAnnotationIdInDoc,
  nextRevisionId,
} from "../prosemirror/plugins/revisionIds";
import { FolioDocxReviewer } from "./headless";

setDefaultTimeout(propertyTestTimeout(30_000));

const WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const OMML = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const BY = `w:author="Reviewer" w:date="2026-01-01T00:00:00Z"`;
const TEXTS = ["Alpha one", "Beta two", "Gamma three"] as const;

const PARTS = ["body", "header", "footnote"] as const;
type Part = (typeof PARTS)[number];

type Placed = { before: string; after: string } | { between: string };

/** Annotations the document model keeps: an editor's projection holds them. */
const KEPT_ANNOTATIONS = {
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

const ANNOTATIONS = {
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
type AnnotationKind = keyof typeof ANNOTATIONS;
const ANNOTATION_KINDS = Object.keys(ANNOTATIONS).filter(
  (kind): kind is AnnotationKind => kind in ANNOTATIONS,
);
const KEPT_KINDS = Object.keys(KEPT_ANNOTATIONS).filter(
  (kind): kind is keyof typeof KEPT_ANNOTATIONS => kind in KEPT_ANNOTATIONS,
);
const COMMENT_KINDS: ReadonlySet<AnnotationKind> = new Set([
  "commentRange",
  "pointComment",
]);

/** `pointComment` comments on the empty body paragraph: a point comment. */
const EDIT_MODES = ["replace", "insert", "comment", "pointComment"] as const;

type Annotation = { kind: AnnotationKind; part: Part; id: number };
type Edit = { block: 0 | 1 | 2; mode: (typeof EDIT_MODES)[number] };
type GeneratedCase = {
  annotations: readonly Annotation[];
  /** An insertion id two body paragraphs repeat, which opening renumbers. */
  repeated: number | null;
  edits: readonly Edit[];
  /** How many edits the first of two batches applies. */
  firstBatch: number;
};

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

const build = async ({
  annotations,
  repeated,
}: Pick<GeneratedCase, "annotations" | "repeated">): Promise<ArrayBuffer> => {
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

type PackageIds = {
  revisions: Set<number>;
  annotations: Set<number>;
  /** The ids of comment definitions, which are annotations too. */
  comments: Set<number>;
};

/** The ids of every revision record and annotation in the package's word parts. */
const idsIn = async (docx: ArrayBuffer): Promise<PackageIds> => {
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

/** Comments live in the body here: a header holds none. */
const placedIn = (kind: AnnotationKind, part: Part): Part =>
  COMMENT_KINDS.has(kind) ? "body" : part;

const generatedCase: fc.Arbitrary<GeneratedCase> = fc
  .record({
    ids: fc.uniqueArray(fc.integer({ min: 1, max: 9 }), {
      minLength: 2,
      maxLength: 7,
    }),
    kinds: fc.array(fc.constantFrom(...ANNOTATION_KINDS), {
      minLength: 7,
      maxLength: 7,
    }),
    parts: fc.array(fc.constantFrom(...PARTS), {
      minLength: 7,
      maxLength: 7,
    }),
    repeats: fc.boolean(),
    edits: fc.array(
      fc.record({
        block: fc.constantFrom(0, 1, 2),
        mode: fc.constantFrom(...EDIT_MODES),
      }),
      { minLength: 1, maxLength: 4 },
    ),
    split: fc.nat(),
  })
  .map(({ ids, kinds, parts, repeats, edits, split }) => {
    // The repeated insertion takes the last id, the annotations the rest.
    const repeated = repeats ? (ids.at(-1) ?? null) : null;
    const annotationIds = repeated === null ? ids : ids.slice(0, -1);
    return {
      annotations: annotationIds.map((id, index) => {
        const kind = kinds[index] ?? "bookmark";
        return { id, kind, part: placedIn(kind, parts[index] ?? "body") };
      }),
      repeated,
      edits,
      firstBatch: split % (edits.length + 1),
    };
  });

type BodyBlockIds = { texts: readonly string[]; empty: string };

const operationFor = (
  { block, mode }: Edit,
  index: number,
  blockIds: BodyBlockIds,
): FolioDocumentOperation => {
  const blockId = blockIds.texts[block];
  if (blockId === undefined) throw new Error("a body block is read");
  switch (mode) {
    case "replace":
      return {
        id: `edit${index}`,
        type: "replaceInBlock",
        blockId,
        find: TEXTS[block].split(" ")[0] ?? "",
        replace: `Changed${index}`,
      };
    case "insert":
      return {
        id: `edit${index}`,
        type: "insertAfterBlock",
        blockId,
        text: `Inserted ${index}`,
      };
    case "comment":
      return {
        id: `edit${index}`,
        type: "commentOnBlock",
        blockId,
        comment: { text: `Note ${index}` },
      };
    case "pointComment":
      return {
        id: `edit${index}`,
        type: "commentOnBlock",
        blockId: blockIds.empty,
        comment: { text: `Point ${index}` },
      };
    default:
      mode satisfies never;
      throw new Error("every edit mode is built");
  }
};

describe("every id folio mints is one no annotation of the package holds", () => {
  test("over generated annotations in every part, at opening and for batches of edits", async () => {
    await assertProperty(
      fc.asyncProperty(generatedCase, async (generated) => {
        const source = await build(generated);
        const before = await idsIn(source);
        const reviewer = await FolioDocxReviewer.fromBuffer(source, {
          author: "Editor",
        });
        const content = reviewer.getContent();
        const blockIds = {
          texts: content
            .filter(({ text }) => TEXTS.some((start) => text.startsWith(start)))
            .map(({ id }) => id),
          empty:
            content.find(({ text }) => text === "")?.id ??
            panic("the empty body paragraph is read"),
        };
        const operations = generated.edits.map((edit, index) =>
          operationFor(edit, index, blockIds),
        );
        // Two batches: the second seeds its ids from a document the first
        // has already given new comments.
        let applied = 0;
        for (const batch of [
          operations.slice(0, generated.firstBatch),
          operations.slice(generated.firstBatch),
        ]) {
          if (batch.length === 0) continue;
          applied += reviewer.applyDocumentOperations(
            {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              mode: "tracked-changes",
              operations: batch,
            },
            { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
          ).applied.length;
        }
        expect(applied).toBeGreaterThan(0);
        const after = await idsIn(await reviewer.toBuffer());
        const minted = [...after.revisions].filter(
          (id) => !before.revisions.has(id),
        );
        const isComment = (mode: Edit["mode"]) =>
          mode === "comment" || mode === "pointComment";
        const commented = generated.edits.some(({ mode }) => isComment(mode));
        if (generated.edits.some(({ mode }) => !isComment(mode)))
          expect(minted.length).toBeGreaterThan(0);
        for (const id of minted) {
          expect(after.annotations.has(id)).toBe(false);
          expect(after.comments.has(id)).toBe(false);
          expect(before.annotations.has(id)).toBe(false);
        }
        // A new comment's id is held by its definition and its own marks
        // only: by no revision, and by no annotation the source held.
        const comments = [...after.comments].filter(
          (id) => !before.comments.has(id),
        );
        if (commented) expect(comments.length).toBeGreaterThan(0);
        for (const id of comments) {
          expect(after.revisions.has(id)).toBe(false);
          expect(before.annotations.has(id)).toBe(false);
          expect(before.revisions.has(id)).toBe(false);
        }
      }),
      {
        id: "minted revision ids avoid every annotation id of the package",
        numRuns: 60,
      },
    );
  });
});

type SuggestionCase = {
  kinds: readonly (keyof typeof KEPT_ANNOTATIONS)[];
  /** Each annotation's id above the editor's next id, none shared. */
  offsets: readonly number[];
  blocks: readonly (0 | 1 | 2)[];
};

const suggestionCase: fc.Arbitrary<SuggestionCase> = fc.record({
  kinds: fc.array(fc.constantFrom(...KEPT_KINDS), {
    minLength: 4,
    maxLength: 4,
  }),
  offsets: fc.uniqueArray(fc.integer({ min: 0, max: 5 }), {
    minLength: 1,
    maxLength: 4,
  }),
  blocks: fc.uniqueArray(fc.constantFrom(0, 1, 2), {
    minLength: 1,
    maxLength: 3,
  }),
});

/** The revision ids the marks of `doc` carry. */
const markRevisionIds = (doc: EditorState["doc"]): Set<number> => {
  const ids = new Set<number>();
  doc.descendants((node) => {
    for (const mark of node.marks) {
      const id: unknown = mark.attrs["revisionId"];
      if (typeof id === "number") ids.add(id);
    }
  });
  return ids;
};

/** Where the first word of body paragraph `block` sits. */
const firstWordOf = (
  doc: EditorState["doc"],
  block: 0 | 1 | 2,
): { from: number; word: string } => {
  const word = TEXTS[block].split(" ")[0] ?? "";
  let from = -1;
  doc.descendants((node, position) => {
    if (from >= 0 || !node.isText) return from < 0;
    const at = node.text?.indexOf(word) ?? -1;
    if (at >= 0) from = position + at;
    return false;
  });
  if (from < 0) throw new Error("a paragraph's first word is found");
  return { from, word };
};

describe("an editor's suggestions mint ids no annotation it holds carries", () => {
  test("over generated bookmarks, comments and move ranges of the body", async () => {
    await assertProperty(
      fc.asyncProperty(suggestionCase, async ({ kinds, offsets, blocks }) => {
        // Ids from the editor's next one up, so the seed is what keeps a
        // suggestion off them whatever earlier runs minted.
        const base = nextRevisionId();
        const annotations = offsets.map((offset, index) => ({
          id: base + offset,
          kind: kinds[index] ?? "bookmark",
          part: "body" as const,
        }));
        const document = await parseDocx(
          await build({ annotations, repeated: null }),
          { preloadFonts: false },
        );
        const view = {
          state: EditorState.create({ doc: toProseDoc(document) }),
          dispatch: (tr: Transaction) => {
            view.state = view.state.apply(tr);
          },
        };
        // The editor's seed visits every id the model's shared space holds:
        // the projection reads the markers the package index counts.
        const visited = new Set<number>();
        forEachAnnotationIdInDoc(view.state.doc, (id) => visited.add(id));
        for (const id of sharedSpaceIds(document))
          expect(visited.has(id)).toBe(true);
        const held = markRevisionIds(view.state.doc);
        const suggestions = blocks.map((block): AISuggestion => {
          const { from, word } = firstWordOf(view.state.doc, block);
          return {
            id: `suggestion${block}`,
            topic: "Text",
            severity: "style",
            status: "pending",
            range: { from, to: from + word.length },
            originalText: word,
            suggestedText: `Changed${block}`,
            contextBefore: "",
            contextAfter: "",
            rationale: "Replace text",
          };
        });
        const { applied } = applySuggestions({
          view,
          suggestions,
          mode: "tracked-changes",
          author: "Reviewer",
        });
        expect(applied.length).toBe(blocks.length);
        const minted = [...markRevisionIds(view.state.doc)].filter(
          (id) => !held.has(id),
        );
        expect(minted.length).toBe(blocks.length);
        for (const id of minted)
          expect(annotations.some((annotation) => annotation.id === id)).toBe(
            false,
          );
      }),
      {
        id: "suggestion revision ids avoid the annotations an editor holds",
        numRuns: 40,
      },
    );
  });
});
