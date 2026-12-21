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

import { sharedSpaceIds } from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  type AnnotatedPackage,
  ANNOTATION_KINDS,
  type AnnotationKind,
  buildAnnotatedPackage,
  COMMENT_KINDS,
  KEPT_KINDS,
  packageIds,
  type Part,
  PARTS,
  TEXTS,
} from "../__tests__/annotatedPackage";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { parseDocx } from "../docx/parser";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { forEachAnnotationIdInDoc } from "../prosemirror/plugins/revisionIds";
import { FolioDocxReviewer } from "./headless";

setDefaultTimeout(propertyTestTimeout(30_000));

/** `pointComment` comments on the empty body paragraph: a point comment. */
const EDIT_MODES = ["replace", "insert", "comment", "pointComment"] as const;

type Edit = { block: 0 | 1 | 2; mode: (typeof EDIT_MODES)[number] };
type GeneratedCase = AnnotatedPackage & {
  edits: readonly Edit[];
  /** How many edits the first of two batches applies. */
  firstBatch: number;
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
        const source = await buildAnnotatedPackage(generated);
        const before = await packageIds(source);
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
        const after = await packageIds(await reviewer.toBuffer());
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

const seedCase = fc.record({
  kinds: fc.array(fc.constantFrom(...KEPT_KINDS), {
    minLength: 4,
    maxLength: 4,
  }),
  ids: fc.uniqueArray(fc.integer({ min: 1, max: 9 }), {
    minLength: 1,
    maxLength: 4,
  }),
});

describe("an editor's id seed visits every annotation it holds", () => {
  test("over generated bookmarks, comments and move ranges of the body", async () => {
    await assertProperty(
      fc.asyncProperty(seedCase, async ({ kinds, ids }) => {
        const document = await parseDocx(
          await buildAnnotatedPackage({
            annotations: ids.map((id, index) => ({
              id,
              kind: kinds[index] ?? "bookmark",
              part: "body" as const,
            })),
            repeated: null,
          }),
          { preloadFonts: false },
        );
        // The projection reads the markers the package index counts.
        const visited = new Set<number>();
        forEachAnnotationIdInDoc(toProseDoc(document), (id) => visited.add(id));
        for (const id of sharedSpaceIds(document))
          expect(visited.has(id)).toBe(true);
      }),
      {
        id: "editor id seed visits every annotation id",
        numRuns: 40,
      },
    );
  });
});
