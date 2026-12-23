import { panic } from "better-result";
/**
 * Two edits of three paragraphs, as one batch and one at a time in the order
 * listed. A batch must equal its edits one at a time: block ids name a block
 * as the edits before it left it, offsets taken before the batch follow their
 * text, and an edit that cannot be mapped refuses the whole batch. The one
 * exception: an insertion after a block goes after what earlier edits of the
 * batch inserted after it.
 */

import { ZipArchive } from "@stll/docx-core/zip";

import {
  coversMode,
  distanceOf,
  type ListedOrderDifference,
  type ListedOrderFamily,
  type ListedOrderKind,
} from "../../../../test/consumer-scenarios/support/listed-order-families";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { createFolioAITextRangeHandle } from "../ai-edits/snapshot";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
} from "../document-operations";
import { RELATIONSHIP_TYPES } from "../docx/relsParser";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";
const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NAMESPACES = `xmlns:w="${W}" xmlns:w14="${W14}" xmlns:r="${R}"`;
const STAMP = 'w:author="Author" w:date="2024-01-01T00:00:00Z"';

const paragraph = (paraId: string, text: string, inside = "") =>
  `<w:p w14:paraId="${paraId}">${text === "" ? "" : `<w:r><w:t>${text}</w:t></w:r>`}${inside}</w:p>`;
const aligned = (id: string, text: string, jc: string) =>
  `<w:p w14:paraId="${id}"><w:pPr><w:jc w:val="${jc}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const ENDING =
  aligned("1000000A", "Alpha one", "left") +
  aligned("1000000B", "Bravo two", "right") +
  aligned("1000000C", "Charlie three", "center");
const OPENING = `<w:p w14:paraId="10000003"><w:r><w:t>Opening</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:ins w:id="9" ${STAMP}><w:r><w:t> added</w:t></w:r></w:ins></w:p>`;
const PLAIN = paragraph("10000004", "Plain");

export const PAIR_CONTAINERS = ["body", "cell", "footnote"] as const;
export type PairContainer = (typeof PAIR_CONTAINERS)[number];

const bodyOf = (container: PairContainer): string => {
  switch (container) {
    case "body":
      return OPENING + ENDING;
    case "cell":
      return `${OPENING}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${ENDING}</w:tc></w:tr></w:tbl>${paragraph("10000005", "Closing")}`;
    case "footnote":
      return OPENING;
    default:
      return container satisfies never;
  }
};

export const createPairDocument = async (
  container: PairContainer,
): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  const part = (name: string, type: string) =>
    `<Override PartName="/word/${name}.xml" ContentType="${CONTENT_TYPE}.${type}+xml"/>`;
  zip.set(
    "[Content_Types].xml",
    `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      part("document", "document.main") +
      part("footnotes", "footnotes") +
      part("header1", "header") +
      `</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_DECLARATION}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">` +
      `<Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${XML_DECLARATION}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">` +
      `<Relationship Id="rId1" Type="${R}/footnotes" Target="footnotes.xml"/>` +
      `<Relationship Id="rId2" Type="${R}/header" Target="header1.xml"/></Relationships>`,
  );
  zip.set(
    "word/footnotes.xml",
    `${XML_DECLARATION}<w:footnotes ${NAMESPACES}><w:footnote w:id="1">${container === "footnote" ? ENDING : PLAIN}</w:footnote></w:footnotes>`,
  );
  zip.set(
    "word/header1.xml",
    `${XML_DECLARATION}<w:hdr ${NAMESPACES}>${paragraph("10000006", "Header")}</w:hdr>`,
  );
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}<w:document ${NAMESPACES}><w:body>${bodyOf(container)}` +
      `<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
  );
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

/** The three paragraphs, in document order; C closes its container. */
export const PAIR_BLOCKS = {
  A: { id: "1000000A", text: "Alpha one" },
  B: { id: "1000000B", text: "Bravo two" },
  C: { id: "1000000C", text: "Charlie three" },
} as const;
export type PairBlock = keyof typeof PAIR_BLOCKS;

type Place = { blockId: string; from: number; to: number };
type BlockEdit = { type: "block"; operation: FolioDocumentOperation };
/** An edit that names text by offsets, which follow the text. */
type PlacedEdit = {
  type: "placed";
  place: Place;
  operationAt: (place: Place, text: string) => FolioDocumentOperation;
};
export type PairEdit = {
  name: string;
  kind: ListedOrderKind;
  at: PairBlock;
} & (BlockEdit | PlacedEdit);

const rangeHandle = ({ blockId, from, to }: Place, text: string) => {
  const range = createFolioAITextRangeHandle({
    blockId,
    text,
    startOffset: from,
    endOffset: to,
  });
  if (range === null) throw new TypeError("The fixture names an empty range");
  return range;
};

/**
 * The edits of one paragraph. The second set says the same with other words, so
 * an edit repeated on its paragraph is told from the first.
 */
const editsOf = (at: PairBlock, set: "first" | "second"): PairEdit[] => {
  const second = set === "second";
  const { id: blockId, text } = PAIR_BLOCKS[at];
  const space = text.indexOf(" ");
  const word = { blockId, from: space + 1, to: text.length };
  const block = (
    kind: ListedOrderKind,
    operation: FolioDocumentOperation,
  ): PairEdit => ({
    name: `${kind}${at}`,
    kind,
    at,
    type: "block",
    operation,
  });
  const placed = (
    kind: ListedOrderKind,
    place: Place,
    operationAt: PlacedEdit["operationAt"],
  ): PairEdit => ({
    name: `${kind}${at}`,
    kind,
    at,
    type: "placed",
    place,
    operationAt,
  });
  const id = (kind: ListedOrderKind) =>
    `${kind}${at}${second ? "-second" : ""}`;
  const label = second ? `${at} again` : at;
  return [
    block("delete", { id: id("delete"), type: "deleteBlock", blockId }),
    ...(at === "C"
      ? []
      : [
          block("merge", {
            id: id("merge"),
            type: "mergeBlockWithNext",
            blockId,
          }),
          block("mergeSpaced", {
            id: id("mergeSpaced"),
            type: "mergeBlockWithNext",
            blockId,
            separator: " ",
          }),
          block("mergeAligned", {
            id: id("mergeAligned"),
            type: "mergeBlockWithNext",
            blockId,
            mergedParagraphProperties: { alignment: "both" },
          }),
        ]),
    block("properties", {
      id: id("properties"),
      type: "setBlockParagraphProperties",
      blockId,
      properties: second
        ? { spacing: { spaceBefore: 120, spaceAfter: 120 } }
        : { alignment: "distribute" },
    }),
    block("insertBefore", {
      id: id("insertBefore"),
      type: "insertBeforeBlock",
      blockId,
      text: `Before ${label}`,
    }),
    block("insertAfter", {
      id: id("insertAfter"),
      type: "insertAfterBlock",
      blockId,
      text: `After ${label}`,
    }),
    block("tableBefore", {
      id: id("tableBefore"),
      type: "insertTable",
      blockId,
      position: "before",
      rows: [[`Cell before ${label}`]],
    }),
    block("tableAfter", {
      id: id("tableAfter"),
      type: "insertTable",
      blockId,
      position: "after",
      rows: [[`Cell after ${label}`]],
    }),
    block("replace", {
      id: id("replace"),
      type: "replaceBlock",
      blockId,
      text: `Other ${label}`,
    }),
    block("empty", {
      id: id("empty"),
      type: "replaceBlock",
      blockId,
      text: "",
    }),
    block("find", {
      id: id("find"),
      type: "replaceInBlock",
      blockId,
      find: text.slice(space + 1),
      replace: "found",
    }),
    // Every paragraph holds this letter, so which one it finds depends on
    // the text its block carries by then.
    block("findRepeated", {
      id: id("findRepeated"),
      type: "replaceInBlock",
      blockId,
      find: "a",
      replace: second ? "u" : "o",
    }),
    block("comment", {
      id: id("comment"),
      type: "commentOnBlock",
      blockId,
      comment: { text: `Note ${label}` },
    }),
    placed("split", { blockId, from: space, to: space + 1 }, (place) => ({
      id: id("split"),
      type: "splitBlock",
      blockId: place.blockId,
      offset: place.from,
      separator: " ",
    })),
    placed("replaceRange", word, (place, now) => ({
      id: id("replaceRange"),
      type: "replaceRange",
      range: rangeHandle(place, now),
      replace: second ? "ranged again" : "ranged",
    })),
    placed("formatRange", word, (place, now) => ({
      id: id("formatRange"),
      type: "formatRange",
      range: rangeHandle(place, now),
      formatting: second ? { italic: true } : { bold: true },
    })),
    placed("commentRange", word, (place, now) => ({
      id: id("commentRange"),
      type: "commentOnRange",
      range: rangeHandle(place, now),
      comment: { text: `Range ${label}` },
    })),
  ];
};

const AT = ["A", "B", "C"] as const satisfies readonly PairBlock[];
export const PAIR_FIRST_EDITS = AT.flatMap((at) => editsOf(at, "first"));
export const PAIR_SECOND_EDITS = AT.flatMap((at) => editsOf(at, "second"));

export const operationBefore = (edit: PairEdit): FolioDocumentOperation =>
  edit.type === "block"
    ? edit.operation
    : edit.operationAt(edit.place, PAIR_BLOCKS[edit.at].text);

/** Where a place of `before` stands in `after`, or nothing once changed. */
const movedWithin = (
  before: string,
  after: string,
  { from, to }: Pick<Place, "from" | "to">,
): Pick<Place, "from" | "to"> | undefined => {
  const limit = Math.min(before.length, after.length);
  let prefix = 0;
  while (prefix < limit && before[prefix] === after[prefix]) prefix += 1;
  if (to <= prefix) return { from, to };
  let suffix = 0;
  while (
    suffix < limit - prefix &&
    before.at(-1 - suffix) === after.at(-1 - suffix)
  )
    suffix += 1;
  const shift = after.length - before.length;
  return from >= before.length - suffix
    ? { from: from + shift, to: to + shift }
    : undefined;
};

type Block = { id: string; text: string };
/**
 * The place an edit named before the batch, in the document the edit before
 * it left: in its own paragraph, or in the one that took its text over.
 */
const placeNow = (
  edit: PairEdit & PlacedEdit,
  blocks: readonly Block[],
): { place: Place; text: string } | undefined => {
  const { text: before } = PAIR_BLOCKS[edit.at];
  const own = blocks.find(({ id }) => id === edit.place.blockId);
  const within = own && movedWithin(before, own.text, edit.place);
  if (own && within)
    return { place: { blockId: own.id, ...within }, text: own.text };
  // No paragraph shares a word with another, so its words find the text.
  const words = before.slice(edit.place.from).trimStart();
  const other = blocks.find(
    ({ id, text }) => id !== edit.place.blockId && text.includes(words),
  );
  if (other === undefined) return undefined;
  const from = other.text.indexOf(before.slice(edit.place.from));
  return from < 0
    ? undefined
    : {
        place: {
          blockId: other.id,
          from,
          to: from + edit.place.to - edit.place.from,
        },
        text: other.text,
      };
};

/** One edit's answer, and the saved parts as they stand after both. */
export type PairOutcome = {
  answers: string[];
  live: string;
  accepted: string;
  rejected: string;
};
/** The second edit has nothing left to address. */
type Unmapped = { unmapped: true };

const savedParts = async (reviewer: FolioDocxReviewer): Promise<string> => {
  const zip = await ZipArchive.read(await reviewer.toBuffer());
  let parts = "";
  // Comments are numbered over all parts: a range names its comment by id.
  const comments = new Map<string, number>();
  for (const name of [
    "word/document.xml",
    "word/footnotes.xml",
    "word/comments.xml",
  ]) {
    const xml = (await zip.entry(name)?.text()) ?? "";
    // New ids are numbered in order of appearance: which number an edit drew
    // is no difference between the documents.
    const revisions = new Map<string, number>();
    const paragraphs = new Map<string, number>();
    const numbered = (seen: Map<string, number>, id: string) => {
      const known = seen.get(id) ?? seen.size;
      seen.set(id, known);
      return known;
    };
    parts += xml
      .replaceAll(/\sw:(?:date|rsid\w*)="[^"]*"/gu, "")
      .replaceAll(
        /(<w:comment(?:RangeStart|RangeEnd|Reference)?\s[^>]*?\bw:)id="(\d+)"/gu,
        (_, head: string, id: string) =>
          `${head}commentId="${numbered(comments, id)}"`,
      )
      .replaceAll(
        /\b(w:id="|resolvesWith="\{&quot;version&quot;:\d+,&quot;value&quot;:|takenOverMark&quot;:)(\d+)/gu,
        (_, head: string, id: string) => `${head}${numbered(revisions, id)}`,
      )
      .replaceAll(
        /\bw14:paraId="(?!100000)([0-9A-F]{8})"/gu,
        (_, id: string) => `w14:paraId="n${numbered(paragraphs, id)}"`,
      );
  }
  return parts;
};

const open = (bytes: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(bytes.slice(0), { author: "Reviewer" });

const STORY = { type: "footnote", noteId: 1 } as const;

export type PairRun = {
  bytes: ArrayBuffer;
  container: PairContainer;
  mode: FolioDocumentOperationMode;
  edits: readonly [PairEdit, PairEdit];
};

const send = (
  reviewer: FolioDocxReviewer,
  { container, mode }: PairRun,
  operations: FolioDocumentOperation[],
  order: number,
) => {
  const batch = {
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode,
    operations,
  };
  const options = {
    undefinedReferences: "refuse",
    revisionStamp: { date: "2026-01-02T03:04:05Z", idSeed: 100 * (order + 1) },
  } as const;
  const { skipped } =
    container === "footnote"
      ? reviewer.applyDocumentOperationsToStory({
          snapshot: reviewer.snapshotStory(STORY) ?? panic("The story exists."),
          ...options,
          story: STORY,
          batch,
        })
      : reviewer.applyDocumentOperations(batch, {
          ...options,
          snapshot: reviewer.snapshot(),
        });
  return operations.map(
    ({ id }) => skipped.find((skip) => skip.id === id)?.reason ?? "applied",
  );
};

const outcomeOf = async (
  reviewer: FolioDocxReviewer,
  { container, mode, edits }: PairRun,
  answers: string[],
): Promise<PairOutcome> => {
  let live = "";
  if (mode === "suggested") {
    // A save leaves suggestions out, so read them staged, then accept each.
    const snapshot =
      container === "footnote"
        ? reviewer.snapshotStory(STORY)
        : reviewer.snapshot();
    live = JSON.stringify(snapshot?.blocks.map(({ text }) => text));
    for (const [index, edit] of edits.entries())
      if (answers[index] === "applied")
        live += ` ${String(reviewer.acceptSuggestion(operationBefore(edit).id))}`;
  }
  live += await savedParts(reviewer);
  if (mode === "direct")
    return { answers, live, accepted: live, rejected: live };
  const rejecting = await open(await reviewer.toBuffer());
  reviewer.acceptAll();
  rejecting.rejectAll();
  return {
    answers,
    live,
    accepted: await savedParts(reviewer),
    rejected: await savedParts(rejecting),
  };
};

export const pairAsBatch = async (run: PairRun): Promise<PairOutcome> => {
  const reviewer = await open(run.bytes);
  const answers = send(reviewer, run, run.edits.map(operationBefore), 0);
  return outcomeOf(reviewer, run, answers);
};

/**
 * What an edit inserts after: its paragraph or, for a table put after a
 * paragraph in a cell, the table that cell is in. Nothing for other edits.
 */
const insertsAfter = (
  { kind, at }: PairEdit,
  container: PairContainer,
): string | null => {
  if (kind === "insertAfter") return at;
  if (kind !== "tableAfter") return null;
  return container === "cell" ? "table" : at;
};

export const pairInTurn = async (
  run: PairRun,
): Promise<PairOutcome | Unmapped> => {
  const [first, second] = run.edits;
  const anchor = insertsAfter(first, run.container);
  if (anchor === null || anchor !== insertsAfter(second, run.container))
    return sentInTurn(run);
  // A table inserted after the final paragraph creates a trailing empty
  // paragraph; inserting a paragraph after the table in listed order leaves
  // that trailing paragraph, whereas reversing to `[insertAfter, tableAfter]`
  // omits it. Replay `[tableAfter, insertAfter]` in listed order beside the
  // inserted table.
  if (
    first.kind === "tableAfter" &&
    second.kind === "insertAfter" &&
    run.container === "body"
  ) {
    const reviewer = await open(run.bytes);
    const firstAnswers = send(reviewer, run, [operationBefore(first)], 0);
    const tableCell = reviewer
      .snapshot()
      .blocks.find((block) => block.table !== undefined)?.id;
    if (tableCell === undefined) return { unmapped: true };
    const secondOp = operationBefore(second);
    if (secondOp.type !== "insertAfterBlock") return sentInTurn(run);
    const secondAnswers = send(
      reviewer,
      run,
      [{ ...secondOp, blockId: tableCell, tablePlacement: "besideTable" }],
      1,
    );
    return outcomeOf(reviewer, run, [...firstAnswers, ...secondAnswers]);
  }
  // Sent alone, each lands right after the anchor, before what stands there.
  // Neither reads the other, so the later one sent first leaves them in the
  // order listed.
  const turn = await sentInTurn({ ...run, edits: [second, first] });
  return "unmapped" in turn
    ? turn
    : { ...turn, answers: turn.answers.toReversed() };
};

const sentInTurn = async (run: PairRun): Promise<PairOutcome | Unmapped> => {
  const reviewer = await open(run.bytes);
  const [first, second] = run.edits;
  const answers = send(reviewer, run, [operationBefore(first)], 0);
  let operation = operationBefore(second);
  if (second.type === "placed") {
    const snapshot =
      run.container === "footnote"
        ? reviewer.snapshotStory(STORY)
        : reviewer.snapshot();
    const now = placeNow(second, snapshot?.blocks ?? []);
    if (now === undefined) return { unmapped: true };
    operation = second.operationAt(now.place, now.text);
  }
  const [answer = "applied"] = send(reviewer, run, [operation], 1);
  if (answer === "missingBlock") return { unmapped: true };
  return outcomeOf(reviewer, run, [...answers, answer]);
};

/** The message each way to differ fails with. */
export const PAIR_DIFFERENCES = {
  keepsUnmapped: "applies although an edit cannot be mapped",
  refuses: "refuses an edit that applies in turn",
  applies: "applies an edit that is refused in turn",
  reason: "refuses an edit for another reason than in turn",
  document: "leaves another document than its edits in turn",
} as const satisfies Record<ListedOrderDifference, string>;

const sameDocuments = (left: PairOutcome, right: PairOutcome): boolean =>
  left.live === right.live &&
  left.accepted === right.accepted &&
  left.rejected === right.rejected;

/**
 * Whether the batch refused its second edit as stale and left what its first
 * edit leaves alone.
 */
export const refusesSecondAsStale = async (run: PairRun): Promise<boolean> => {
  const batch = await pairAsBatch(run);
  if (batch.answers[1] !== "staleRange") return false;
  const reviewer = await open(run.bytes);
  const alone = await outcomeOf(
    reviewer,
    run,
    send(reviewer, run, [operationBefore(run.edits[0])], 0),
  );
  return batch.answers[0] === alone.answers[0] && sameDocuments(batch, alone);
};

export const pairDifference = async (
  run: PairRun,
): Promise<ListedOrderDifference | null> => {
  const batch = await pairAsBatch(run);
  const turn = await pairInTurn(run);
  if ("unmapped" in turn) {
    if (batch.answers.includes("applied")) return "keepsUnmapped";
    const untouched = await outcomeOf(await open(run.bytes), run, []);
    return sameDocuments(batch, untouched) ? null : "keepsUnmapped";
  }
  const differing = batch.answers.flatMap((answer, index) =>
    answer === turn.answers[index] ? [] : [[answer, turn.answers[index]]],
  );
  if (differing.some(([, inTurn]) => inTurn === "applied")) return "refuses";
  if (differing.some(([inBatch]) => inBatch === "applied")) return "applies";
  if (differing.length > 0) return "reason";
  return sameDocuments(batch, turn) ? null : "document";
};

/** The document's comments by their number, as their text. */
const commentTexts = (saved: string): Map<string, string> =>
  new Map(
    [
      ...saved.matchAll(
        /<w:comment\s[^>]*?\bw:commentId="(\d+)"[^>]*>(.*?)<\/w:comment>/gsu,
      ),
    ].map(([, id = "", inside = ""]) => [
      id,
      [...inside.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)]
        .map(([, text]) => text)
        .join(""),
    ]),
  );

/**
 * What one state of an outcome holds, whatever its order: every paragraph
 * with all its markup, and the markup around them. A number drawn in order of
 * appearance says only where its owner stands, so it is left out; a comment's
 * is replaced by the comment's text.
 */
const contentsOf = (saved: string): string => {
  const comments = commentTexts(saved);
  const start = saved.indexOf("<");
  const staged = [...saved.slice(0, start).matchAll(/"(?:[^"\\]|\\.)*"/gu)].map(
    ([text]) => text,
  );
  const xml = saved
    .slice(start)
    .replaceAll(
      /\bw:commentId="(\d+)"/gu,
      (_, id: string) => `comment="${comments.get(id) ?? "none"}"`,
    )
    .replaceAll(
      /\b(w:id="|resolvesWith="\{&quot;version&quot;:\d+,&quot;value&quot;:|takenOverMark&quot;:)\d+/gu,
      "$1",
    )
    .replaceAll(/\bw14:paraId="n\d+"/gu, 'w14:paraId="new"');
  const paragraphs: string[] = [];
  const around = xml.replaceAll(
    /<w:p[ >](?:(?!<w:p[ >]).)*?<\/w:p>/gsu,
    (paragraphXml) => {
      paragraphs.push(paragraphXml);
      return "";
    },
  );
  return JSON.stringify([
    staged.toSorted(),
    paragraphs.toSorted(),
    (around.match(/<[^>]*>/gu) ?? []).toSorted(),
  ]);
};

/** Whether two outcomes answer alike and hold the same, in whatever order. */
export const sameButOrder = (left: PairOutcome, right: PairOutcome): boolean =>
  left.answers.join() === right.answers.join() &&
  (["live", "accepted", "rejected"] as const).every(
    (state) => contentsOf(left[state]) === contentsOf(right[state]),
  );

export type Pair = [
  PairContainer,
  FolioDocumentOperationMode,
  readonly [PairEdit, PairEdit],
];

const BLOCK_ORDER = [PAIR_BLOCKS.A.id, PAIR_BLOCKS.B.id, PAIR_BLOCKS.C.id];

/**
 * Whether `family` lists this pair, its blocks standing as in `blockIds`:
 * a document with a paragraph between two of them puts them further apart.
 */
export const holdsPair = (
  family: ListedOrderFamily,
  [container, pairMode, [first, second]]: Pair,
  blockIds: readonly string[] = BLOCK_ORDER,
): boolean => {
  const positionOf = ({ at }: PairEdit) => {
    const position = blockIds.indexOf(PAIR_BLOCKS[at].id);
    if (position < 0) throw new TypeError(`Block ${at} is not in the document`);
    return position;
  };
  const distance = distanceOf(positionOf(first), positionOf(second));
  return (
    coversMode(family, pairMode) &&
    (family.containers?.includes(container) ?? true) &&
    (family.pairs[`${first.kind} ${distance}`]?.includes(second.kind) ?? false)
  );
};

type PendingStep = {
  mode: FolioDocumentOperationMode;
  operation: FolioDocumentOperation;
};
const tracked = (operation: FolioDocumentOperation): PendingStep => ({
  mode: "tracked-changes",
  operation,
});
const emptied = (at: PairBlock): PendingStep => ({
  mode: "direct",
  operation: {
    id: "emptied",
    type: "replaceBlock",
    blockId: PAIR_BLOCKS[at].id,
    text: "",
  },
});
const deleted = (at: PairBlock): PendingStep =>
  tracked({ id: "deleted", type: "deleteBlock", blockId: PAIR_BLOCKS[at].id });
const joined = (at: PairBlock): PendingStep =>
  tracked({
    id: "joined",
    type: "mergeBlockWithNext",
    blockId: PAIR_BLOCKS[at].id,
  });

/**
 * Bodies whose paragraphs were blank or had a mark pending before the batch,
 * by the edits that leave them so.
 */
export const PENDING_DOCUMENTS = {
  deletedA: [deleted("A")],
  deletedB: [deleted("B")],
  deletedC: [deleted("C")],
  joinedA: [joined("A")],
  joinedB: [joined("B")],
  splitB: [
    tracked({
      id: "split",
      type: "splitBlock",
      blockId: PAIR_BLOCKS.B.id,
      offset: PAIR_BLOCKS.B.text.indexOf(" "),
      separator: " ",
    }),
  ],
  insertedAfterA: [
    tracked({
      id: "inserted",
      type: "insertAfterBlock",
      blockId: PAIR_BLOCKS.A.id,
      text: "Pending",
    }),
  ],
  blankA: [emptied("A")],
  blankB: [emptied("B")],
  blankC: [emptied("C")],
  blankDeletedB: [emptied("B"), deleted("B")],
} as const satisfies Record<string, readonly PendingStep[]>;
export type PendingDocument = keyof typeof PENDING_DOCUMENTS;

const PAIR_IDS: ReadonlySet<string> = new Set(
  Object.values(PAIR_BLOCKS).map(({ id }) => id),
);

/**
 * A pending document, its body's paragraphs, and those blank or with a mark
 * pending: a struck mark, or a paragraph the pending edits put in.
 */
export const createPendingPairDocument = async (name: PendingDocument) => {
  const reviewer = await open(await createPairDocument("body"));
  for (const { mode, operation } of PENDING_DOCUMENTS[name]) {
    const { skipped } = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [operation],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    if (skipped.length > 0)
      throw new TypeError(`The document ${name} refuses its own edit`);
  }
  const rows = reviewer.snapshot().blocks;
  const markDeleted = new Set(
    reviewer
      .getChanges()
      .flatMap(({ type, blockId }) =>
        type === "paragraphMarkDeleted" && blockId !== null ? [blockId] : [],
      ),
  );
  const unsettled = new Set(
    rows.flatMap(({ id, text }) =>
      text === "" ||
      markDeleted.has(id) ||
      (id !== "10000003" && !PAIR_IDS.has(id))
        ? [id]
        : [],
    ),
  );
  return { bytes: await reviewer.toBuffer(), rows, unsettled };
};
