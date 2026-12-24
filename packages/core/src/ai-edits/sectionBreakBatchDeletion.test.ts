import { panic } from "better-result";
/**
 * A batch that deletes a paragraph ending a section right before a table or a
 * content control, among its other edits there. The paragraph's mark keeps
 * the section break (ECMA-376 Part 1 §17.6.18), so whatever the batch inserts
 * or deletes before it, the paragraph that then stands before the block ends
 * the section: directly, and once the tracked or suggested batch is accepted.
 */
import { describe, expect, test } from "bun:test";

import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { BlockContent } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIEditOperation } from "./types";

const ENDING_WIDTH = 11_906;
const EARLIER_WIDTH = 7777;

const FOLLOWERS = ["table", "content control"] as const;
type Follower = (typeof FOLLOWERS)[number];

/** What stands before the paragraph the batch deletes. */
const OPENINGS = [
  "paragraphs",
  "paragraphs, the last ending a section",
  "nothing",
  "a table",
] as const;
type Opening = (typeof OPENINGS)[number];

/** The paragraph a bookmark spanning the rest of the body starts before. */
const BOUNDARIES = ["none", "ending", "second"] as const;
type Boundary = (typeof BOUNDARIES)[number];

type Shape = { follower: Follower; opening: Opening; boundary: Boundary };

const TEXT = { first: "First.", second: "Second.", ending: "Ending." } as const;
type Named = keyof typeof TEXT;

const contentControl: BlockContent = {
  type: "blockSdt",
  properties: { sdtType: "richText" },
  content: [
    {
      type: "paragraph",
      content: [{ type: "run", content: [{ type: "text", text: "Inside." }] }],
    },
  ],
};

const fixture = async ({ follower, opening, boundary }: Shape) => {
  const document = fromMarkdown(
    `${TEXT.first}\n\n${TEXT.second}\n\n${TEXT.ending}\n\n| A |\n| --- |\n| B |\n\nAfter.`,
  );
  const { content } = document.package.document;
  const [first, second, ending, table, after] = content;
  if (
    first?.type !== "paragraph" ||
    second?.type !== "paragraph" ||
    ending?.type !== "paragraph" ||
    table?.type !== "table" ||
    after === undefined
  )
    throw new TypeError("The fixture reads as three paragraphs and a table");
  first.formatting = { alignment: "both" };
  second.formatting = { alignment: "center" };
  ending.formatting = { alignment: "right" };
  ending.sectionProperties = { pageWidth: ENDING_WIDTH, pageHeight: 16_838 };
  if (opening === "paragraphs, the last ending a section")
    second.sectionProperties = {
      pageWidth: EARLIER_WIDTH,
      pageHeight: 16_838,
    };
  const start = { type: "bookmarkStart", id: 7, name: "Range" } as const;
  let before: BlockContent[] =
    boundary === "second" ? [first, start, second] : [first, second];
  if (opening === "nothing") before = [];
  if (opening === "a table") before = [first, structuredClone(table)];
  document.package.document.content = [
    ...before,
    ...(boundary === "ending" ? [start] : []),
    ending,
    follower === "table" ? table : contentControl,
    after,
    ...(boundary === "none" ? [] : [{ type: "bookmarkEnd" as const, id: 7 }]),
  ];
  return await createDocx(document);
};

const open = async (bytes: ArrayBuffer | Uint8Array) =>
  await FolioDocxReviewer.fromBuffer(
    (await prepareCanonicalDocxInput(bytes)).unwrap().slice().buffer,
    { author: "Reviewer", session: "canonical" },
  );

type Edit =
  | { type: "delete"; block: Named }
  | { type: "insert"; side: "after" | "before"; block: Named; text: string }
  | { type: "insertTable"; side: "after" | "before"; block: Named };

const remove = (block: Named): Edit => ({ type: "delete", block });
const put = (
  side: "after" | "before",
  block: Named,
  text = "Added.",
): Edit => ({ type: "insert", side, block, text });
const putTable = (side: "after" | "before", block: Named): Edit => ({
  type: "insertTable",
  side,
  block,
});

const nameOf = (edit: Edit): string =>
  edit.type === "delete"
    ? `delete ${edit.block}`
    : `${edit.type} ${edit.side} ${edit.block}`;

const BATCHES: readonly (readonly Edit[])[] = [
  [remove("ending")],
  [put("after", "second"), remove("ending")],
  [put("before", "ending"), remove("ending")],
  [put("after", "second"), put("after", "second", "More."), remove("ending")],
  [put("after", "second"), put("before", "ending", "More."), remove("ending")],
  [putTable("after", "second"), remove("ending")],
  [putTable("before", "ending"), remove("ending")],
  [putTable("after", "ending"), remove("ending")],
  [remove("second"), remove("ending")],
  [remove("first"), remove("second"), remove("ending")],
  [put("after", "first"), remove("second"), remove("ending")],
  [put("before", "second"), remove("second"), remove("ending")],
  [put("after", "second"), remove("second"), remove("ending")],
  [put("before", "ending"), remove("second"), remove("ending")],
  [putTable("after", "first"), remove("second"), remove("ending")],
  [putTable("before", "second"), remove("second"), remove("ending")],
  [putTable("after", "second"), remove("second"), remove("ending")],
  [put("before", "first"), remove("first"), remove("second"), remove("ending")],
];

/** The batches whose paragraphs the shape holds and whose break stays. */
const batchesFor = ({ opening }: Shape) =>
  BATCHES.filter((edits) => {
    if (opening === "nothing")
      return edits.length > 1 && edits.every(({ block }) => block === "ending");
    return (
      opening !== "a table" || edits.every(({ block }) => block === "ending")
    );
  });

const operationOf = (
  reviewer: FolioDocxReviewer,
  edit: Edit,
  index: number,
): FolioAIEditOperation => {
  const id = `edit-${index}`;
  const blockId = reviewer
    .snapshot()
    .blocks.find(({ text }) => text === TEXT[edit.block])?.id;
  if (blockId === undefined) throw new TypeError(`No ${edit.block} paragraph`);
  switch (edit.type) {
    case "delete":
      return { id, type: "deleteBlock", blockId };
    case "insert":
      return {
        id,
        type: edit.side === "after" ? "insertAfterBlock" : "insertBeforeBlock",
        blockId,
        text: edit.text,
      };
    case "insertTable":
      return {
        id,
        type: "insertTable",
        blockId,
        position: edit.side,
        rows: [["New."]],
      };
    default: {
      const unreachable: never = edit;
      return unreachable;
    }
  }
};

type DirectReplayOptions = {
  bytes: ArrayBuffer | Uint8Array;
  operations: FolioAIEditOperation[];
};

const directReplayOf = async ({ bytes, operations }: DirectReplayOptions) => {
  const { batchResult, batchReviewer } = await expectBatchEqualsReplay({
    bytes,
    mode: "direct",
    operations,
    author: "Reviewer",
  });
  expect(batchResult.skipped).toEqual([]);
  return batchReviewer;
};

/**
 * Whether an insertion goes to the place of a deleted paragraph where nothing
 * but the content control is left beside it. The batch still addresses that
 * place; a separate call has no block to name it by, as one beside the
 * control's own paragraph stands inside the control.
 */
const noCallNamesThePlace = (
  { follower, opening }: Shape,
  edits: readonly Edit[],
): boolean => {
  if (follower !== "content control" || opening === "a table") return false;
  const standing = new Set<Named>(
    opening === "nothing" ? ["ending"] : ["first", "second", "ending"],
  );
  for (const edit of edits) {
    if (edit.type !== "delete") return standing.size === 0;
    standing.delete(edit.block);
  }
  return false;
};

type PlaceBesideTableOptions = {
  shape: Shape;
  edits: readonly Edit[];
  bytes: ArrayBuffer | Uint8Array;
};

/**
 * The same edits before a table, whose place a call names by the table, leave
 * the same blocks but for the one that follows.
 */
const expectPlaceBesideTable = async ({
  shape,
  edits,
  bytes,
}: PlaceBesideTableOptions) => {
  const besideTable = await fixture({ ...shape, follower: "table" });
  const reference = await open(besideTable);
  const expected = await directReplayOf({
    bytes: besideTable,
    operations: edits.map((edit, index) => operationOf(reference, edit, index)),
  });
  const reviewer = await open(bytes);
  const original = project(reviewer);
  const { applied, skipped, undoHandle } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "direct",
      operations: edits.map((edit, index) =>
        operationOf(reviewer, edit, index),
      ),
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(skipped).toEqual([]);
  expect(applied).toHaveLength(edits.length);
  const follower = original.at(-2);
  expect(project(reviewer)).toEqual(
    project(expected).with(-2, follower ?? panic("A block follows.")),
  );
  if (undoHandle === null) panic("An applied batch can be undone.");
  const result = reviewer.fork();
  expect(reviewer.undoDocumentOperations(undoHandle).status).toBe("undone");
  expect(project(reviewer)).toEqual(original);
  return result;
};

const textOf = (value: unknown): string => {
  if (typeof value !== "object" || value === null) return "";
  if ("type" in value && value.type === "text" && "text" in value)
    return String(value.text);
  return "content" in value && Array.isArray(value.content)
    ? value.content.map(textOf).join("")
    : "";
};

const isBoundary = ({ type }: BlockContent) =>
  type === "bookmarkStart" || type === "bookmarkEnd";

/** The range boundaries below `value`, between blocks or in their text. */
const boundariesIn = (value: unknown): string[] => {
  if (typeof value !== "object" || value === null) return [];
  if (
    "type" in value &&
    (value.type === "bookmarkStart" || value.type === "bookmarkEnd")
  )
    return [value.type];
  return "content" in value && Array.isArray(value.content)
    ? value.content.flatMap(boundariesIn)
    : [];
};
const boundariesOf = (reviewer: FolioDocxReviewer) =>
  boundariesIn(reviewer.toDocument().package.document);

type BoundaryOffset = { type: string; offset: number };

/** The boundaries in `value`, each with the length of the text before it. */
const offsetsIn = (value: unknown, start = 0): BoundaryOffset[] => {
  if (typeof value !== "object" || value === null) return [];
  if (
    "type" in value &&
    (value.type === "bookmarkStart" || value.type === "bookmarkEnd")
  )
    return [{ type: value.type, offset: start }];
  if (!("content" in value) || !Array.isArray(value.content)) return [];
  const found: BoundaryOffset[] = [];
  let offset = start;
  for (const child of value.content) {
    found.push(...offsetsIn(child, offset));
    offset += textOf(child).length;
  }
  return found;
};

type BoundaryPlace = {
  type: string;
  block: number;
  offset: number | "between blocks";
};

/**
 * Where each range boundary stands: before the block at `block`, or inside
 * it at a text offset.
 */
const placesOf = (reviewer: FolioDocxReviewer): BoundaryPlace[] => {
  const places: BoundaryPlace[] = [];
  let block = 0;
  for (const child of reviewer.toDocument().package.document.content) {
    if (isBoundary(child)) {
      places.push({ type: child.type, block, offset: "between blocks" });
      continue;
    }
    for (const { type, offset } of offsetsIn(child))
      places.push({ type, block, offset });
    block += 1;
  }
  return places;
};

/** Each block past the range boundaries, with the section a paragraph ends. */
const project = (reviewer: FolioDocxReviewer) =>
  reviewer
    .toDocument()
    .package.document.content.filter((block) => !isBoundary(block))
    .map((block) =>
      block.type === "paragraph"
        ? {
            type: block.type,
            text: textOf(block),
            alignment: block.formatting?.alignment,
            ends: block.sectionProperties?.pageWidth,
          }
        : { type: block.type, ends: undefined },
    );

const accepted = (reviewer: FolioDocxReviewer) => {
  for (const { suggestionId } of reviewer.exportPendingSuggestions())
    expect(reviewer.acceptSuggestion(suggestionId)).toBe(true);
  reviewer.acceptAll();
  return { blocks: project(reviewer), boundaries: boundariesOf(reviewer) };
};

for (const follower of FOLLOWERS)
  for (const opening of OPENINGS)
    for (const boundary of BOUNDARIES) {
      if (boundary === "second" && !opening.startsWith("paragraphs")) continue;
      const shape: Shape = { follower, opening, boundary };
      describe(`before a ${follower}, after ${opening}${boundary === "none" ? "" : `, with a range from the ${boundary} paragraph`}`, () => {
        for (const stated of batchesFor(shape)) {
          for (const edits of [stated, stated.toReversed()]) {
            test(edits.map(nameOf).join(", "), async () => {
              const bytes = await fixture(shape);
              const opened = await open(bytes);
              const original = project(opened);
              const boundaries = boundariesOf(opened);
              const places = placesOf(opened);
              const operations = edits.map((edit, index) =>
                operationOf(opened, edit, index),
              );

              // Every order matches single-call replay in every mode.
              const directly = noCallNamesThePlace(shape, edits)
                ? await expectPlaceBesideTable({ shape, edits, bytes })
                : await directReplayOf({ bytes, operations });
              const direct = project(directly);

              // Check whether `ending` goes whole in direct mode (no surviving
              // paragraph before the follower after the batch runs, or the only
              // surviving paragraph before `ending` ends its own section).
              const endingAt = edits.findIndex(
                (edit) => edit.type === "delete" && edit.block === "ending",
              );
              const deleteFirstAt = edits.findIndex(
                (e) => e.type === "delete" && e.block === "first",
              );
              const deleteSecondAt = edits.findIndex(
                (e) => e.type === "delete" && e.block === "second",
              );
              const beforeEnding = edits.slice(0, endingAt);
              const lastDeleteAt = Math.max(
                endingAt,
                deleteFirstAt,
                deleteSecondAt,
              );
              const insertsBeforeLastDelete = edits
                .slice(0, lastDeleteAt)
                .some(
                  (e) =>
                    e.type === "insert" &&
                    !(e.block === "ending" && e.side === "after"),
                );
              const removesAllPreceding =
                deleteFirstAt >= 0 &&
                deleteSecondAt >= 0 &&
                !insertsBeforeLastDelete;
              const deletesSecondBefore = beforeEnding.some(
                (e) => e.type === "delete" && e.block === "second",
              );
              const goesWhole =
                removesAllPreceding ||
                ((opening === "nothing" ||
                  (opening === "paragraphs, the last ending a section" &&
                    !deletesSecondBefore)) &&
                  beforeEnding.every(
                    (edit) =>
                      edit.block === "ending" &&
                      (edit.type === "delete" ||
                        (edit.type === "insertTable" && edit.side === "after")),
                  ));
              if (!goesWhole) {
                expect(boundariesOf(directly)).toEqual(boundaries);
              }
              const ending = direct.findIndex(
                ({ ends }) => ends === ENDING_WIDTH,
              );
              expect(ending >= 0).toBe(!goesWhole);
              if (!goesWhole && edits === stated)
                expect(direct.at(ending + 1)?.type).not.toBe("paragraph");

              const trackedReplay = await expectBatchEqualsReplay({
                bytes,
                mode: "tracked-changes",
                operations,
                author: "Reviewer",
              });
              if (edits === stated) {
                expect(trackedReplay.batchResult.skipped).toEqual([]);
              }
              const tracked = trackedReplay.batchReviewer;
              const rejecting = await open(await tracked.toBuffer());
              rejecting.rejectAll();
              expect(project(rejecting)).toEqual(original);
              expect(placesOf(rejecting)).toEqual(places);
              // Forward orders (and any order where `delete ending` is last)
              // produce the same accepted document as direct mode.
              const deleteEndingLast = endingAt === edits.length - 1;
              if (deleteEndingLast) {
                expect(accepted(await open(await tracked.toBuffer()))).toEqual({
                  blocks: direct,
                  boundaries,
                });
              }

              // A table has no suggested form.
              if (edits.some(({ type }) => type === "insertTable")) return;
              const suggestedReplay = await expectBatchEqualsReplay({
                bytes,
                mode: "suggested",
                operations,
                author: "Reviewer",
              });
              if (edits === stated) {
                expect(suggestedReplay.batchResult.skipped).toEqual([]);
              }
              const declining = suggestedReplay.batchReviewer.fork();
              if (deleteEndingLast) {
                expect(accepted(suggestedReplay.batchReviewer)).toEqual({
                  blocks: direct,
                  boundaries,
                });
              }
              for (const {
                suggestionId,
              } of declining.exportPendingSuggestions())
                expect(declining.rejectSuggestion(suggestionId)).toBe(true);
              expect(project(declining)).toEqual(original);
            });
          }
        }
      });
    }
