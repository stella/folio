/**
 * A canonical headless reviewer's resolved views read as the review rules
 * resolve the document.
 *
 * For every story of a document, the original and final views (text, blocks
 * and the changes left) and the story's tables in each view are read from
 * the canonical reviewer. A canonical reviewer reads them from a second
 * session resolved to the view, and leaves its own document as it was. A
 * story resolved to its final view keeps that view and holds no change.
 *
 * Each view is expected to read as the document `resolveRevision` leaves
 * when it rejects (original) or accepts (final) every revision of every
 * story, notes before the body: those are the stated review rules, which the
 * docx-core review laws hold it to. That document is packaged and read by a
 * second reviewer, which then resolves nothing: no review code of either
 * reviewer decides what a view expects.
 *
 * A note is part of a resolved view exactly when a reference to it survives
 * in that view, wherever the reference sits: in a run, a hyperlink, a content
 * control, a field or a table cell. A note whose every reference the view
 * removes leaves with it, as resolving the document removes it. A note no
 * reference reaches in the document itself stays in both views: resolving
 * removes only what a resolved change takes away.
 */

import { panic, type Result } from "better-result";
import { describe, expect, spyOn, test } from "bun:test";
import * as fc from "fast-check";
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";
import { isDeepStrictEqual } from "node:util";

import {
  type AppliedDocumentOp,
  applyDocumentOps,
  DOCUMENT_OP_REFUSAL_REASONS,
  DOCUMENT_OP_TYPES,
  type DocumentOpRefusal,
  documentStories,
  leasedIdCensus,
  normalizeForOps,
  OP_STORIES,
  storyBody,
  storyParagraphs,
} from "@stll/docx-core/ops";

import { reviewerDocumentArbitrary } from "../../../../test/generators/reviewerDocumentArbitraries";
import { namedProperty } from "../../../../test/property-symptoms";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { groundForDocumentOpRefusal } from "../canonical/canonicalRefusalGrounds";
import { CanonicalSessionError } from "../canonical/canonicalSession";
import { normalizeCanonicalSource } from "../canonical/canonicalSourceNormalization";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { paragraph, run } from "../docx/server/build";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { ProseMirrorDocumentValidationError } from "../prosemirror/validation";
import {
  CANONICAL_CONDITION,
  type HeadlessReviewerSession,
} from "../types/canonicalCapabilities";
import type {
  BlockContent,
  Document,
  Hyperlink,
  InlineSdt,
  Paragraph,
  ParagraphContent,
  Run,
  SimpleField,
} from "../types/document";
import {
  FOLIO_RESOLVED_REVIEWED_VIEWS,
  FolioDocxReviewer,
  type FolioEditableDocumentStoryHandle,
  type FolioResolvedReviewedView,
} from "./headless";

const FIXTURES_DIR = path.join(
  import.meta.dir,
  "../docx/__tests__/__fixtures__/corpus",
);

const FIXTURE_FILES: string[] = readdirSync(FIXTURES_DIR)
  .filter((name) => name.endsWith(".docx"))
  .sort();

const readFixture = (filename: string): ArrayBuffer => {
  const bytes = readFileSync(path.join(FIXTURES_DIR, filename));
  return bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  );
};

const ingested = async (buffer: ArrayBuffer): Promise<ArrayBuffer> => {
  const prepared = await prepareCanonicalDocxInput(buffer);
  if (prepared.isErr()) throw prepared.error;
  return prepared.value.slice().buffer;
};

const open = (buffer: ArrayBuffer, session: HeadlessReviewerSession) =>
  FolioDocxReviewer.fromBuffer(buffer.slice(0), { session });

const packaged = async (document: Document): Promise<ArrayBuffer | null> => {
  try {
    return await ingested(await createDocx(structuredClone(document)));
  } catch {
    return null;
  }
};

/** One story as `reviewer` reads it in `view`. */
const readView = (
  reviewer: FolioDocxReviewer,
  handle: FolioEditableDocumentStoryHandle,
  view: FolioResolvedReviewedView,
) => {
  const read = reviewer.readReviewedStory({ story: handle, view });
  return {
    handle,
    view,
    text: read?.text ?? null,
    changes: read?.changes ?? null,
    blocks: read?.snapshot.blocks ?? null,
    tables: reviewer
      .storyTables({ story: handle, view })
      .map((table) => table.node.textContent),
  };
};

/** Every story of `reviewer` in both resolved views. */
const views = (reviewer: FolioDocxReviewer) =>
  reviewer
    .listStories()
    .flatMap(({ handle }) =>
      FOLIO_RESOLVED_REVIEWED_VIEWS.map((view) =>
        readView(reviewer, handle, view),
      ),
    );

/**
 * `document` with every revision of every story resolved by `decision`, as
 * `resolveRevision` states the review rules. Notes resolve before the body,
 * whose references can take them away.
 */
const resolvedByRules = (
  document: Document,
  decision: "accept" | "reject",
): Result<AppliedDocumentOp, DocumentOpRefusal> => {
  const revisionIds = [...leasedIdCensus(document).revision];
  const stories = documentStories(document);
  return applyDocumentOps(
    document,
    [
      ...stories.filter((story) => story !== OP_STORIES.MAIN),
      OP_STORIES.MAIN,
    ].map((story) => ({
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story,
      revisionIds,
      decision,
    })),
  );
};

/** Whether the paragraph `paraId` is the only paragraph of its block list. */
const aloneInItsList = (document: Document, paraId: string): boolean =>
  documentStories(document).some((story) => {
    const paragraphs = storyParagraphs(storyBody(document, story));
    const own = paragraphs.find(
      (location) =>
        location.paragraph.paraId?.toUpperCase() === paraId.toUpperCase(),
    );
    return (
      own !== undefined &&
      paragraphs.filter(({ list }) => isDeepStrictEqual(list, own.list))
        .length === 1
    );
  });

/**
 * Whether the rules refuse resolving `document` for one of the input
 * boundaries generated documents can reach: a reviewed paragraph before its
 * container's final table or a standing range boundary, or the only
 * paragraph of its block list before that list's final table, which would
 * leave the list without one to anchor it.
 */
const knownInputBoundary = (
  document: Document,
  refusal: DocumentOpRefusal,
): boolean => {
  if (refusal.opType !== DOCUMENT_OP_TYPES.RESOLVE_REVISION) return false;
  if (refusal.reason === DOCUMENT_OP_REFUSAL_REASONS.CONTAINER_FINAL_MARK)
    return true;
  if (refusal.reason !== DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE) return false;
  const anchorless =
    /^Resolving the mark of ([0-9A-Fa-f]{8}) leaves no structural inverse anchor\.$/u.exec(
      refusal.message,
    )?.[1];
  return (
    /^Resolving the mark of [0-9A-Fa-f]{8} would leave its container without a final paragraph\.$/u.test(
      refusal.message,
    ) ||
    (anchorless !== undefined && aloneInItsList(document, anchorless))
  );
};

const viewLaws = async (
  buffer: ArrayBuffer,
  unsupported: "fail" | "known-input-boundaries" = "fail",
): Promise<void> => {
  let canonical: FolioDocxReviewer;
  try {
    canonical = await open(buffer, "canonical");
  } catch (error) {
    if (
      unsupported !== "known-input-boundaries" ||
      !CanonicalSessionError.is(error)
    )
      throw error;
    // Generated wrappers can repeat bookmark endpoints. Require the shared
    // source converter to independently diagnose that malformed input; an
    // otherwise valid document's session refusal must fail this law.
    const parsed = await parseDocx(buffer, {
      detectVariables: false,
      preloadFonts: false,
    });
    let invalid: unknown;
    try {
      toProseDoc(parsed);
    } catch (cause) {
      invalid = cause;
    }
    if (!(invalid instanceof ProseMirrorDocumentValidationError)) throw error;
    expect(invalid.issues.length).toBeGreaterThan(0);
    for (const issue of invalid.issues)
      expect(issue.message).toMatch(
        /^Bookmark .+ has more than one (?:start|end) boundary \(paragraph .+\)\.$/u,
      );
    expect(error.message).toBe(
      `Canonical projection failed: ${invalid.message}`,
    );
    expect(error.reason).toBe("refused");
    expect(error.ground).toEqual({ condition: CANONICAL_CONDITION.internal });
    return;
  }
  const before = canonical.toDocument();
  // The rules resolve the model the session holds: the document read in the
  // session's own form (a story that ends in a table closed by a paragraph),
  // without the empty records an untouched block has in its source.
  const held = normalizeForOps(normalizeCanonicalSource(before).document);
  const ruled = {
    original: resolvedByRules(held, "reject"),
    final: resolvedByRules(held, "accept"),
  } satisfies Record<FolioResolvedReviewedView, unknown>;
  let read: ReturnType<typeof views>;
  try {
    read = views(canonical);
  } catch (error) {
    // Generated input may reach a boundary the rules refuse to resolve
    // (`knownInputBoundary`): the view refuses as they do. An arbitrary
    // session refusal must fail this law, and fixed supported regressions
    // use the default strict policy.
    if (
      unsupported !== "known-input-boundaries" ||
      !CanonicalSessionError.is(error)
    )
      throw error;
    const boundaries = Object.values(ruled).flatMap((result) =>
      result.isErr() && knownInputBoundary(before, result.error)
        ? [result.error]
        : [],
    );
    expect(boundaries.map(({ message }) => message)).toContain(error.message);
    expect(error.reason).toBe("refused");
    // The view refuses under the ground of the reason the rules refuse with.
    expect(
      boundaries
        .filter(({ message }) => message === error.message)
        .map(({ reason }) => groundForDocumentOpRefusal(reason)),
    ).toContainEqual(error.ground);
    expect(canonical.toDocument()).toEqual(before);
    return;
  }
  // Each view reads as the document the rules resolve it to, read where
  // nothing is left to resolve.
  const readerOf = async (view: FolioResolvedReviewedView) => {
    const result = ruled[view];
    if (result.isErr()) throw result.error;
    // Packaged from the model alone: a part the source package held, such as
    // the notes of a note the view removes, is not carried over.
    const { originalBuffer: _source, ...model } = result.value.document;
    const resolved = await packaged(model);
    if (resolved === null) panic(`The ${view} view packages.`);
    return open(resolved, "canonical");
  };
  const readers = {
    original: await readerOf("original"),
    final: await readerOf("final"),
  } satisfies Record<FolioResolvedReviewedView, FolioDocxReviewer>;
  // A paragraph the session closed a story with carries an id it minted,
  // which reads as positional; the resolved package names it.
  const minted = new Set(
    normalizeCanonicalSource(before).normalized.flatMap(
      ({ minted: ids }) => ids,
    ),
  );
  const asMinted = (entry: ReturnType<typeof readView>) => ({
    ...entry,
    blocks:
      entry.blocks?.map((block) =>
        minted.has(block.id)
          ? { ...block, idStability: "positional" as const }
          : block,
      ) ?? null,
  });
  expect(read).toEqual(
    canonical
      .listStories()
      .flatMap(({ handle }) =>
        FOLIO_RESOLVED_REVIEWED_VIEWS.map((view) =>
          asMinted(readView(readers[view], handle, view)),
        ),
      ),
  );
  // Reading a view resolves nothing in the reviewer itself.
  expect(canonical.toDocument()).toEqual(before);

  // Resolving one story reads, afterwards, as that story's view did.
  for (const { handle } of canonical.listStories()) {
    const reviewer = await open(buffer, "canonical");
    const final = reviewer.readReviewedStory({ story: handle, view: "final" });
    expect(
      reviewer.resolveReviewedStory({ story: handle, view: "final" }),
    ).toBe(true);
    // Its final view is unchanged, and no change of it is left pending.
    const resolved = reviewer.readReviewedStory({
      story: handle,
      view: "final",
    });
    expect(resolved?.text).toBe(final?.text);
    expect(
      reviewer.readReviewedStory({ story: handle, view: "current-markup" })
        ?.changes,
    ).toEqual([]);
  }
};

// These malformed corpus documents fail session construction. Every other
// corpus document and every generated supported document must actually read.
describe("a canonical reviewer's resolved views", () => {
  test.each(FIXTURE_FILES)(
    "%s reads its resolved views as the review rules resolve it",
    async (filename) => {
      await viewLaws(await ingested(readFixture(filename)));
    },
    propertyTestTimeout(30_000),
  );

  test(
    "generated documents read their resolved views as the review rules resolve them",
    async () => {
      await assertProperty(
        namedProperty(
          "views.resolved-as-review-rules",
          "Resolved views read as the review rules resolve them",
          fc.property(reviewerDocumentArbitrary, async (document) => {
            const buffer = await packaged(document);
            if (buffer !== null)
              await viewLaws(buffer, "known-input-boundaries");
          }),
        ),
        {
          id: "generated documents read their resolved views as the review rules resolve them",
          numRuns: 25,
        },
      );
    },
    propertyTestTimeout(480_000),
  );
});

test("a typed refusal for a supported view fails the generated parity law", async () => {
  const buffer = await ingested(
    await createDocx(fromMarkdown("Supported source.")),
  );
  const read = spyOn(FolioDocxReviewer.prototype, "readReviewedStory");
  try {
    read.mockImplementation(() => {
      throw new CanonicalSessionError({
        reason: "refused",
        ground: { condition: CANONICAL_CONDITION.internal },
        message: "Unexpected supported-view refusal",
      });
    });
    await expect(viewLaws(buffer, "known-input-boundaries")).rejects.toThrow();
  } finally {
    read.mockRestore();
  }
});

/**
 * The boundaries of one bookmark in two paragraphs: at most one start and one
 * end, in either order. An id with two ends is refused where it is read.
 */
const BOOKMARK_BOUNDARIES = [
  [["bookmarkStart"], []],
  [["bookmarkEnd"], []],
  [["bookmarkStart"], ["bookmarkEnd"]],
  [["bookmarkEnd"], ["bookmarkStart"]],
  [["bookmarkStart", "bookmarkEnd"], []],
  [["bookmarkEnd", "bookmarkStart"], []],
  [[], ["bookmarkStart", "bookmarkEnd"]],
  [[], ["bookmarkEnd", "bookmarkStart"]],
] as const;

for (const kind of ["ins", "del"] as const)
  for (const resolved of [0, 1] as const)
    for (const paragraphs of BOOKMARK_BOUNDARIES)
      test(`paragraphs holding ${paragraphs.map((types) => types.join(" and ") || "nothing").join(", then ")} read where paragraph ${resolved + 1} has a pending ${kind} mark before a preserved block`, async () => {
        await viewLaws(
          await ingested(
            await createDocx({
              package: {
                document: {
                  content: [
                    ...paragraphs.flatMap((types, index): BlockContent[] => [
                      {
                        type: "paragraph",
                        paraId: `0000000${index + 1}`,
                        content: types.map((type) =>
                          type === "bookmarkStart"
                            ? { type, id: 32, name: "_Ref32" }
                            : { type, id: 32 },
                        ),
                        ...(index === resolved
                          ? {
                              pPrMark: {
                                kind,
                                info: { id: 1, author: "Reviewer" },
                              },
                            }
                          : {}),
                      },
                      { type: "preservedBlock", xml: "<w:altChunk/>" },
                    ]),
                    { type: "paragraph", paraId: "00000009", content: [] },
                  ],
                },
              },
            }),
          ),
        );
      });

for (const kind of ["ins", "del"] as const)
  for (const boundary of [
    { type: "bookmarkStart", id: 90, name: "_GoBack" },
    { type: "bookmarkEnd", id: 90 },
  ] as const)
    // Only the boundary follows the paragraph: nothing follows it, and
    // removing it would leave the boundary ending the body, so resolving its
    // mark keeps it, and every view reads.
    test(`a ${kind} mark before a trailing native ${boundary.type} boundary resolves and keeps its paragraph`, async () => {
      const buffer = await ingested(
        await createDocx({
          package: {
            document: {
              content: [
                {
                  type: "paragraph",
                  paraId: "00000001",
                  content: [],
                  pPrMark: { kind, info: { id: 1, author: "Reviewer" } },
                },
                boundary,
              ],
            },
          },
        }),
      );
      const reviewer = await open(buffer, "canonical");
      const before = reviewer.toDocument();
      const decision = kind === "ins" ? "reject" : "accept";
      const native = applyDocumentOps(before, [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [1],
          decision,
        },
      ]);
      if (native.isErr()) throw native.error;
      const blocks = native.value.document.package.document.content;
      expect(blocks.map(({ type }) => type)).toEqual([
        "paragraph",
        boundary.type,
      ]);
      expect(blocks.at(0)).not.toHaveProperty("pPrMark");
      await viewLaws(buffer);
      expect(reviewer.toDocument()).toEqual(before);

      const read = spyOn(FolioDocxReviewer.prototype, "readReviewedStory");
      try {
        read.mockImplementation(() => {
          throw new CanonicalSessionError({
            reason: "refused",
            ground: { condition: CANONICAL_CONDITION.internal },
            message: "Unexpected refusal on a supported input",
          });
        });
        await expect(viewLaws(buffer)).rejects.toThrow();
      } finally {
        read.mockRestore();
      }
    });

test.each(["ins", "del"] as const)(
  "a mark before a final table resolves once the session closes the body with a paragraph (%s)",
  async (kind) => {
    const buffer = await ingested(
      await createDocx({
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                paraId: "00000001",
                content: [],
                pPrMark: { kind, info: { id: 1, author: "Reviewer" } },
              },
              {
                type: "table",
                rows: [
                  {
                    type: "tableRow",
                    cells: [
                      {
                        type: "tableCell",
                        content: [
                          {
                            type: "paragraph",
                            paraId: "00000002",
                            content: [],
                          },
                        ],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        },
      }),
    );
    const reviewer = await open(buffer, "canonical");
    const before = reviewer.toDocument();
    const resolve = (document: Document) =>
      applyDocumentOps(document, [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [1],
          decision: kind === "ins" ? "reject" : "accept",
        },
      ]);
    // As the package states it, the table ends the body and the mark before
    // it cannot go.
    const asStated = resolve(before);
    expect(asStated.isErr()).toBe(true);
    if (asStated.isOk())
      return panic("The final table cannot end the resolved container.");
    expect(asStated.error.reason).toBe(DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE);
    expect(asStated.error.message).toBe(
      "Resolving the mark of 00000001 would leave its container without a final paragraph.",
    );
    // The session's model closes the body with a paragraph after the table,
    // so the mark resolves, and the views read as the rules resolve it.
    expect(resolve(normalizeCanonicalSource(before).document).isOk()).toBe(
      true,
    );
    await viewLaws(buffer);
    expect(reviewer.toDocument()).toEqual(before);
  },
);

test.each(["ins", "del"] as const)(
  "a resolved %s paragraph before an atomic block preserves its section and source markup",
  async (kind) => {
    const document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [],
              sectionProperties: { pageWidth: 11906 },
            },
            {
              type: "paragraph",
              paraId: "00000002",
              content: [],
              pPrMark: { kind, info: { id: 1, author: "Reviewer" } },
            },
            { type: "preservedBlock", xml: "<w:altChunk/>" },
          ],
          finalSectionProperties: { pageWidth: 12240, pageHeight: 15840 },
        },
      },
    } satisfies Document;
    const buffer = await ingested(await createDocx(document));
    await viewLaws(buffer);
    for (const session of ["canonical"] as const)
      for (const view of FOLIO_RESOLVED_REVIEWED_VIEWS) {
        const reviewer = await open(buffer, session);
        const before = reviewer.toDocument();
        const atomic = before.package.document.content.at(2);
        expect(atomic?.type).toBe("preservedBlock");
        const resolved = reviewer.toResolvedDocument(
          view === "final" ? "accept" : "reject",
        );
        // Rejecting the added mark of the empty paragraph takes it whole:
        // the block after it stays, so the story ends as it did before the
        // insertion. Accepting it, or resolving a deletion, keeps it unmarked.
        const goes = kind === "ins" && view !== "final";
        const assertSourceStructure = (read: Document) => {
          const blocks = read.package.document.content;
          expect(blocks.map(({ type }) => type)).toEqual(
            goes
              ? ["paragraph", "preservedBlock"]
              : ["paragraph", "paragraph", "preservedBlock"],
          );
          expect(blocks.at(0)).toMatchObject({
            type: "paragraph",
            paraId: "00000001",
            content: [],
            sectionProperties: { pageWidth: 11906 },
          });
          if (!goes) {
            expect(blocks.at(1)).toMatchObject({
              type: "paragraph",
              paraId: "00000002",
              content: [],
            });
            const target = blocks.at(1);
            expect(
              target?.type === "paragraph" ? target.pPrMark : "missing",
            ).toBeUndefined();
          }
          expect(blocks.at(-1)).toEqual(atomic);
          expect(read.package.document.finalSectionProperties).toMatchObject({
            pageWidth: 12240,
            pageHeight: 15840,
          });
        };
        assertSourceStructure(resolved);
        expect(reviewer.toDocument()).toEqual(before);
        // Force semantic serialization, rather than replay the source ZIP.
        const saved = await createDocx({ package: resolved.package });
        assertSourceStructure((await open(saved, session)).toDocument());
      }
  },
  propertyTestTimeout(30_000),
);

const NOTE_ID = 37;
const NOTE = { type: "footnote", noteId: NOTE_ID } as const;
const REFERENCE: Run = {
  type: "run",
  content: [{ type: "footnoteRef", id: NOTE_ID }],
};

type Placement = "run" | "hyperlink" | "contentControl" | "field" | "tableCell";

/** Where the note's only reference sits. */
const PLACEMENTS: Record<Placement, Run | Hyperlink | InlineSdt | SimpleField> =
  {
    run: REFERENCE,
    hyperlink: {
      type: "hyperlink",
      rId: "rId9",
      href: "https://example.org",
      children: [REFERENCE],
    } satisfies Hyperlink,
    contentControl: {
      type: "inlineSdt",
      properties: { sdtType: "richText", id: 42, tag: "clause" },
      content: [REFERENCE],
    } satisfies InlineSdt,
    field: {
      type: "simpleField",
      instruction: "PAGE",
      fieldType: "PAGE",
      content: [REFERENCE],
    } satisfies SimpleField,
    tableCell: REFERENCE,
  };

/** How the reference is tracked, and the views it survives in. */
const TRACKING = {
  none: ["original", "final"],
  insertion: ["final"],
  deletion: ["original"],
} as const satisfies Record<string, readonly FolioResolvedReviewedView[]>;

const referenceParagraph = (
  placement: Placement,
  tracking: keyof typeof TRACKING,
): Paragraph => {
  const carrier = PLACEMENTS[placement];
  const info = { id: 91, author: "A" };
  if (tracking === "none") return paragraph([run("See "), carrier]);
  const content: ParagraphContent =
    tracking === "insertion"
      ? { type: "insertion", info, content: [carrier] }
      : { type: "deletion", info, content: [carrier] };
  return paragraph([run("See "), content]);
};

const placedDocument = (
  placement: Placement,
  tracking: keyof typeof TRACKING,
): Document => {
  const document = fromMarkdown("Body.");
  const host = referenceParagraph(placement, tracking);
  document.package.document.content.push(
    placement === "tableCell"
      ? {
          type: "table",
          columnWidths: [4800],
          rows: [
            {
              type: "tableRow",
              cells: [{ type: "tableCell", content: [host] }],
            },
          ],
        }
      : host,
    paragraph("After."),
  );
  document.package.footnotes = [
    { type: "footnote", id: NOTE_ID, content: [paragraph("Note text.")] },
  ];
  return document;
};

describe("a note in a canonical reviewer's resolved views", () => {
  for (const placement of Object.keys(PLACEMENTS) as Placement[]) {
    for (const tracking of Object.keys(TRACKING) as Array<
      keyof typeof TRACKING
    >) {
      test(
        `a reference in a ${placement}, ${tracking}: the note reads in each view its reference survives`,
        async () => {
          const buffer = await ingested(
            await createDocx(placedDocument(placement, tracking)),
          );
          const reviewer = await open(buffer, "canonical");
          const survives: readonly FolioResolvedReviewedView[] =
            TRACKING[tracking];
          for (const view of FOLIO_RESOLVED_REVIEWED_VIEWS) {
            const text =
              reviewer.readReviewedStory({ story: NOTE, view })?.text ?? null;
            if (survives.includes(view)) expect(text).toContain("Note text.");
            else expect(text).toBeNull();
          }
          // The reviewer's own document keeps the note whatever the views do.
          expect(
            reviewer.readReviewedStory({ story: NOTE, view: "current-markup" })
              ?.text,
          ).toContain("Note text.");
        },
        propertyTestTimeout(30_000),
      );
    }
  }
});

describe("text a resolved paragraph mark joins into another paragraph", () => {
  test.each(["ins", "del", "moveFrom", "moveTo"] as const)(
    "%s keeps run and field formatting separate from the surviving mark",
    async (kind) => {
      for (const wrapper of ["run", "field"] as const)
        for (const styled of [false, true])
          for (const direct of [false, true]) {
            const document = fromMarkdown("x");
            document.package.styles = {
              docDefaults: { rPr: { fontSize: 22 } },
              styles: [
                { type: "paragraph", styleId: "Normal", default: true },
                {
                  type: "paragraph",
                  styleId: "Source",
                  basedOn: "Normal",
                  rPr: { fontSize: 20 },
                },
                {
                  type: "paragraph",
                  styleId: "Target",
                  basedOn: "Normal",
                  rPr: { fontSize: 28 },
                },
              ],
            };
            const mark = (id: number) => ({
              kind,
              info: { id, author: "Reviewer" },
            });
            const text = {
              ...run("a"),
              ...(direct ? { formatting: { fontSize: 30 } } : {}),
            };
            const payload =
              wrapper === "run"
                ? text
                : ({
                    type: "complexField",
                    instruction: "DATE",
                    fieldType: "DATE",
                    fieldCode: [
                      {
                        type: "run",
                        content: [{ type: "instrText", text: " DATE " }],
                      },
                    ],
                    fieldResult: [text],
                  } satisfies ParagraphContent);
            const targetStyle = styled ? "Target" : "Normal";
            document.package.document.content = [
              { type: "paragraph", content: [], pPrMark: mark(1) },
              {
                type: "paragraph",
                content: [payload],
                formatting: { styleId: "Source" },
                pPrMark: mark(2),
              },
              // The empty mark's caret glyph is8pt; incoming body runs are not.
              {
                type: "paragraph",
                content: [],
                formatting: {
                  styleId: targetStyle,
                  runProperties: { fontSize: 16 },
                },
              },
              {
                type: "paragraph",
                content: [run("b")],
                formatting: { styleId: targetStyle },
              },
            ];
            const buffer = await ingested(await createDocx(document));
            const view =
              kind === "ins" || kind === "moveTo" ? "original" : "final";
            for (const session of ["canonical"] as const) {
              const reviewer = await open(buffer, session);
              const before = reviewer.toDocument();
              const read = reviewer.readReviewedStory({
                story: { type: "main" },
                view,
              });
              const sizeOf = (wantedText: string) => {
                const block = read?.snapshot.blocks.find(
                  (candidate) =>
                    "previewRuns" in candidate &&
                    candidate.previewRuns?.at(0)?.text === wantedText,
                );
                return block !== undefined && "previewRuns" in block
                  ? block.previewRuns?.at(0)?.fontSizePt
                  : undefined;
              };
              expect(sizeOf("b")).toBe(styled ? 14 : 11);
              expect(sizeOf("a")).toBe(direct ? 15 : sizeOf("b"));
              expect(reviewer.toDocument()).toEqual(before);
              const resolved = reviewer.toResolvedDocument(
                view === "final" ? "accept" : "reject",
              );
              const surviving = resolved.package.document.content.at(0);
              expect(
                surviving?.type === "paragraph"
                  ? surviving.formatting?.runProperties?.fontSize
                  : "missing",
              ).toBe(16);
              const reopened = await open(
                await createDocx({ package: resolved.package }),
                session,
              );
              expect(
                reopened.readReviewedStory({ story: { type: "main" }, view })
                  ?.snapshot.blocks,
              ).toEqual(read?.snapshot.blocks);
            }
          }
    },
    propertyTestTimeout(30_000),
  );
});

// Seed 2113650910: once it passes, its path replays the whole shrink tree,
// which outlasts the property's budget, so the shrunk case is fixed here.
test("a comment range across a content control holding only a linked bookmark reads its resolved views", async () => {
  const commentBody = (id: number, paraId: string) => ({
    id,
    author: "A",
    content: [{ type: "paragraph" as const, paraId, content: [] }],
  });
  const buffer = await ingested(
    await createDocx({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [{ type: "commentRangeStart", id: 34 }],
            },
            {
              type: "blockSdt",
              properties: { sdtType: "group", id: 1 },
              content: [
                {
                  type: "paragraph",
                  paraId: "00000002",
                  content: [
                    {
                      type: "inlineSdt",
                      properties: { sdtType: "richText", id: 2, tag: "clause" },
                      content: [
                        {
                          type: "hyperlink",
                          rId: "rId9",
                          href: "https://example.org",
                          children: [
                            { type: "bookmarkStart", id: 1, name: "_Link" },
                          ],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
            {
              type: "paragraph",
              paraId: "00000003",
              content: [{ type: "commentRangeEnd", id: 34 }],
              sectionProperties: { pageWidth: 11906 },
            },
          ],
          finalSectionProperties: { pageWidth: 12240, pageHeight: 15840 },
          comments: [commentBody(7, "7FFFFFF0"), commentBody(34, "00000004")],
        },
      },
    }),
  );
  await viewLaws(buffer);
});
