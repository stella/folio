/**
 * A bookmark shares its `w:id` space with revisions, comments and the other
 * annotations. A bookmark folio adds, for a table of contents or a paste, and
 * a comment it adds, take an id none of them holds: a revision or bookmark of
 * the model, or an annotation the opened package held whether or not the
 * model kept it.
 */
import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { freshCommentId } from "../comments";
import { compileEditorIntent, type EditorIntent } from "../editorIntent";
import { sharedSpaceIds, sharedSpaceTaken } from "../editorIntentCensus";
import { keepSourceIdCensus } from "../idLease";
import { createTrackedPlan } from "../plan";
import { DOCUMENT_OP_TYPES, OP_STORIES } from "../types";

setDefaultTimeout(propertyTestTimeout(30_000));

const HEADING = "12345678";
const TARGET = "23456789";
const INTENTS = ["toc", "paste"] as const;

type GeneratedCase = {
  intent: (typeof INTENTS)[number];
  /** The id of a pending property change on the heading. */
  pending: number;
  /** An annotation id only the opened package holds. */
  held: number;
  /** The id of a bookmark the body holds. */
  bookmark: number;
  /** The id of a comment definition. */
  comment: number;
};

const TAIL = "3456789A";

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

const documentFor = ({
  pending,
  bookmark,
  comment,
}: GeneratedCase): Document => ({
  originalBuffer: new ArrayBuffer(1),
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: HEADING,
          formatting: { alignment: "start" },
          propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id: pending, author: "Earlier" },
              previousFormatting: { alignment: "end" },
            },
          ],
          content: [run("Head")],
        },
        {
          type: "paragraph",
          paraId: TARGET,
          content: [
            { type: "bookmarkStart", id: bookmark, name: "Kept" },
            run("Body"),
            { type: "bookmarkEnd", id: bookmark },
          ],
        },
        { type: "paragraph", paraId: TAIL, content: [run("Tail")] },
      ],
      comments: [{ id: comment, author: "Earlier", content: [] }],
    },
  },
});

const intentFor = (kind: GeneratedCase["intent"]): EditorIntent => {
  const at = { story: OP_STORIES.MAIN, blockId: TARGET, offset: 0 };
  switch (kind) {
    case "toc":
      return {
        type: "generateTOC",
        at,
        title: "Contents",
        headings: [{ blockId: HEADING, text: "Head", level: 0 }],
        tabPosition: 9360,
      };
    case "paste":
      return {
        type: "pasteBlocks",
        from: at,
        to: at,
        blocks: [
          {
            type: "paragraph",
            content: [
              { type: "bookmarkStart", id: 1, name: "Copied" },
              run("Copied"),
              { type: "bookmarkEnd", id: 1 },
            ],
          },
        ],
        openStart: 1,
        openEnd: 1,
        annotations: { notes: [], comments: [] },
      };
    default:
      kind satisfies never;
      throw new Error("every intent kind is built");
  }
};

const bookmarkIdsIn = (document: Document): number[] =>
  document.package.document.content.flatMap((block) =>
    block.type === "paragraph"
      ? block.content.flatMap((item) =>
          item.type === "bookmarkStart" ? [item.id] : [],
        )
      : [],
  );

const generatedCase: fc.Arbitrary<GeneratedCase> = fc
  .uniqueArray(fc.integer({ min: 1, max: 5 }), {
    minLength: 4,
    maxLength: 4,
  })
  .chain((ids) =>
    fc.record({
      intent: fc.constantFrom(...INTENTS),
      pending: fc.constant(ids[0] ?? 1),
      held: fc.constant(ids[1] ?? 2),
      bookmark: fc.constant(ids[2] ?? 3),
      comment: fc.constant(ids[3] ?? 4),
    }),
  );

/** `document` with its opened package's census kept beside it. */
const openedDocumentFor = (generated: GeneratedCase): Document => {
  const document = documentFor(generated);
  // The body's bookmark is left out of the census: the model's own
  // markers are found from the model.
  keepSourceIdCensus(document, {
    revisionIds: new Set([generated.pending]),
    annotationIds: new Set([generated.held]),
    changeRangeIds: new Set(),
  });
  return document;
};

const heldIds = (generated: GeneratedCase): number[] => [
  generated.pending,
  generated.held,
  generated.bookmark,
  generated.comment,
];

test("a bookmark folio adds takes an id no revision or annotation holds", async () => {
  await assertProperty(
    fc.property(generatedCase, (generated) => {
      const document = openedDocumentFor(generated);
      const compiled = compileEditorIntent(document, {
        intent: intentFor(generated.intent),
        mode: { type: "editing" },
      }).unwrap();
      const applied = applyDocumentOps(document, compiled.ops).unwrap();
      const all = bookmarkIdsIn(applied.document);
      // The body's bookmark is the only one holding its id.
      expect(all.filter((id) => id === generated.bookmark)).toHaveLength(1);
      const added = all.filter((id) => id !== generated.bookmark);
      expect(added.length).toBeGreaterThan(0);
      for (const id of added) expect(heldIds(generated)).not.toContain(id);
      expect(new Set(added).size).toBe(added.length);
      // A new comment's id, which shares the space too.
      expect(heldIds(generated)).not.toContain(
        freshCommentId(document).unwrap(),
      );
    }),
    {
      id: "a bookmark folio adds takes an id no revision or annotation holds",
      numRuns: 40,
    },
  );
});

test("the shared space lists exactly the ids it answers as held", async () => {
  await assertProperty(
    fc.property(generatedCase, (generated) => {
      const document = openedDocumentFor(generated);
      const taken = sharedSpaceTaken(document);
      const listed = sharedSpaceIds(document);
      for (const id of heldIds(generated)) expect(listed.has(id)).toBe(true);
      for (let id = 0; id <= 7; id += 1) expect(taken(id)).toBe(listed.has(id));
    }),
    {
      id: "the shared space lists exactly the ids it answers as held",
      numRuns: 40,
    },
  );
});

test("a tracked plan takes no candidate id the shared space holds", async () => {
  await assertProperty(
    fc.property(generatedCase, (generated) => {
      const document = openedDocumentFor(generated);
      const revision = {
        id: 9,
        author: "Reviewer",
        date: "2026-01-01T00:00:00Z",
      };
      // The one free candidate first, so a plan reading candidates from
      // either end meets a held one when it does not skip them.
      const free =
        [1, 2, 3, 4, 5].find((id) => !heldIds(generated).includes(id)) ??
        panic("four held ids leave one of five free");
      const plan = createTrackedPlan({
        document,
        revision,
        newIds: { revision: [free, ...heldIds(generated)], control: [] },
      });
      for (const blockId of [TARGET, TAIL])
        plan
          .append({
            type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
            story: OP_STORIES.MAIN,
            blockId,
            patch: { alignment: "center" },
            revision,
          })
          .unwrap();
      const ids = plan.ops.flatMap((op) =>
        "revision" in op && op.revision !== undefined ? [op.revision.id] : [],
      );
      expect(ids).toHaveLength(2);
      for (const id of ids) expect(heldIds(generated)).not.toContain(id);
    }),
    {
      id: "a tracked plan takes no candidate id the shared space holds",
      numRuns: 40,
    },
  );
});
