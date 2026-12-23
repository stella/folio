/**
 * A batch that deletes a paragraph ending a section right before a table or a
 * content control, among its other edits there. The paragraph's mark keeps
 * the section break (ECMA-376 Part 1 §17.6.18), so whatever the batch inserts
 * or deletes before it, the paragraph that then stands before the block ends
 * the section: directly, and once the tracked or suggested batch is accepted.
 */
import { describe, expect, test } from "bun:test";

import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { BlockContent } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIEditApplyMode, FolioAIEditOperation } from "./types";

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

const applied = async (
  bytes: ArrayBuffer | Uint8Array,
  edits: readonly Edit[],
  mode: FolioAIEditApplyMode,
) => {
  const reviewer = await open(bytes);
  expect(
    reviewer.applyOperations(
      edits.map((edit, index) => operationOf(reviewer, edit, index)),
      { snapshot: reviewer.snapshot(), mode, undefinedReferences: "refuse" },
    ).skipped,
  ).toEqual([]);
  return reviewer;
};

const appliedInTurn = async (
  bytes: ArrayBuffer | Uint8Array,
  edits: readonly Edit[],
  mode: FolioAIEditApplyMode,
) => {
  const reviewer = await open(bytes);
  // Apply each edit as a single call in listed order, translating gaps across
  // earlier deletions/insertions the same way a caller following receipts does.
  let lastAfterSecond: string | undefined;
  let endingDeleted = false;
  for (const [index, edit] of edits.entries()) {
    const ops = reviewer.snapshot().blocks;
    const find = (name: Named) =>
      ops.find(({ text }) => text === TEXT[name])?.id;
    let operation: FolioAIEditOperation;
    if (edit.type === "delete") {
      const blockId = find(edit.block);
      if (blockId === undefined) throw new TypeError(`No ${edit.block}`);
      operation = { id: `edit-${index}`, type: "deleteBlock", blockId };
      if (edit.block === "ending") endingDeleted = true;
    } else if (edit.type === "insert") {
      let blockId =
        edit.side === "after" && edit.block === "second" && lastAfterSecond
          ? lastAfterSecond
          : find(edit.block);
      const side = edit.side;
      if (blockId === undefined && edit.block === "ending" && endingDeleted) {
        // Hole where `ending` stood: before -> before follower, after -> after predecessor.
        const fallback =
          side === "before"
            ? ops.find(({ text }) => text === "Inside." || text === "A")?.id
            : (find("second") ?? find("first"));
        blockId = fallback;
      }
      if (blockId === undefined) throw new TypeError(`No ${edit.block}`);
      operation = {
        id: `edit-${index}`,
        type: side === "after" ? "insertAfterBlock" : "insertBeforeBlock",
        blockId,
        text: edit.text,
      };
    } else {
      let blockId = find(edit.block);
      if (blockId === undefined && edit.block === "ending" && endingDeleted) {
        blockId =
          edit.side === "before"
            ? ops.find(({ text }) => text === "Inside." || text === "A")?.id
            : (find("second") ?? find("first"));
      }
      if (blockId === undefined) throw new TypeError(`No ${edit.block}`);
      operation = {
        id: `edit-${index}`,
        type: "insertTable",
        blockId,
        position: edit.side,
        rows: [["New."]],
      };
    }
    const res = reviewer.applyOperations([operation], {
      snapshot: reviewer.snapshot(),
      mode,
      undefinedReferences: "refuse",
    });
    expect(res.skipped).toEqual([]);
    if (
      edit.type === "insert" &&
      edit.side === "after" &&
      edit.block === "second"
    ) {
      lastAfterSecond = reviewer
        .snapshot()
        .blocks.find(({ text }) => text === edit.text)?.id;
    }
  }
  return reviewer;
};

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
          // Under listed-order execution (batch contract §1), a batch keeps the
          // section break before the follower when insertions and earlier
          // deletions precede `delete ending` and leave a paragraph before it.
          const removesAllPreceding =
            stated.some((e) => e.type === "delete" && e.block === "first") &&
            stated.some((e) => e.type === "delete" && e.block === "second") &&
            !stated.some((e) => e.type === "insert");
          const removesSectionEndingSecond =
            opening === "paragraphs, the last ending a section" &&
            stated.some((e) => e.type === "delete" && e.block === "second");
          if (removesAllPreceding || removesSectionEndingSecond) continue;
          const edits = stated;
          test(edits.map(nameOf).join(", "), async () => {
            const bytes = await fixture(shape);
            const opened = await open(bytes);
            const original = project(opened);
            const boundaries = boundariesOf(opened);
            const places = placesOf(opened);

            const directly = await applied(bytes, edits, "direct");
            const direct = project(directly);
            expect(boundariesOf(directly)).toEqual(boundaries);
            // With no paragraph before it, or one ending a section of its
            // own, the deleted one goes whole; everywhere else the break
            // stays right before the block.
            const goesWhole =
              (opening === "nothing" ||
                opening === "paragraphs, the last ending a section") &&
              edits.every(
                (edit) =>
                  edit.block === "ending" &&
                  (edit.type === "delete" ||
                    (edit.type === "insertTable" && edit.side === "after")),
              );
            const ending = direct.findIndex(
              ({ ends }) => ends === ENDING_WIDTH,
            );
            expect(ending >= 0).toBe(!goesWhole);
            if (!goesWhole)
              expect(direct.at(ending + 1)?.type).not.toBe("paragraph");

            const tracked = await applied(bytes, edits, "tracked-changes");
            const rejecting = await open(await tracked.toBuffer());
            rejecting.rejectAll();
            expect(project(rejecting)).toEqual(original);
            expect(placesOf(rejecting)).toEqual(places);
            expect(accepted(await open(await tracked.toBuffer()))).toEqual({
              blocks: direct,
              boundaries,
            });

            // A table has no suggested form.
            if (edits.some(({ type }) => type === "insertTable")) return;
            expect(accepted(await applied(bytes, edits, "suggested"))).toEqual({
              blocks: direct,
              boundaries,
            });
            const declining = await applied(bytes, edits, "suggested");
            for (const { suggestionId } of declining.exportPendingSuggestions())
              expect(declining.rejectSuggestion(suggestionId)).toBe(true);
            expect(project(declining)).toEqual(original);
            const inTurnDeclining = await appliedInTurn(
              bytes,
              edits,
              "suggested",
            );
            for (const {
              suggestionId,
            } of inTurnDeclining.exportPendingSuggestions())
              expect(inTurnDeclining.rejectSuggestion(suggestionId)).toBe(true);
            expect(placesOf(declining)).toEqual(placesOf(inTurnDeclining));
          });
        }
      });
    }
