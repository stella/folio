/**
 * Range markers that stand together keep the order they were written in.
 *
 * An empty comment or move range travels as one atom, which holds only what
 * stands between its two markers when that is nothing but comments. Another
 * marker inside it, as where a move ends inside the range of another move
 * whose words are gone, keeps every marker a boundary of its own, so the
 * document reads and edits as it did.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { FolioDocxReviewer } from "../../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../../document-operations";
import { createDocx } from "../../docx/rezip";
import type {
  Document,
  InlineSdt,
  Insertion,
  Paragraph,
  ParagraphContent,
  Run,
} from "../../types/document";
import { createEmptyDocument } from "../../utils/createDocument";
import { fromProseDoc } from "./fromProseDoc";
import { toProseDoc } from "./toProseDoc";

const INFO = { author: "Reviewer", date: "2026-01-01T00:00:00Z" };

type Kind = "comment" | "moveFrom" | "moveTo";

const startOf = (kind: Kind, id: number): ParagraphContent =>
  kind === "comment"
    ? { type: "commentRangeStart", id }
    : { type: `${kind}RangeStart`, id, name: `move${id}`, ...INFO };
const endOf = (kind: Kind, id: number): ParagraphContent => ({
  type: `${kind}RangeEnd`,
  id,
});

const documentWith = (
  content: Paragraph["content"],
  comments: readonly number[],
): Document => {
  const template = createEmptyDocument();
  return {
    ...template,
    package: {
      ...template.package,
      document: {
        ...template.package.document,
        content: [
          { type: "paragraph", paraId: "C0000001", content },
          {
            type: "paragraph",
            paraId: "C0000002",
            content: [
              { type: "run", content: [{ type: "text", text: "End." }] },
            ],
          },
        ],
        ...(comments.length === 0
          ? {}
          : { comments: comments.map((id) => ({ id, ...INFO, content: [] })) }),
      },
    },
  };
};

const contentOf = (document: Document): ParagraphContent[] => {
  const [block] = document.package.document.content;
  if (block?.type !== "paragraph")
    throw new Error("The story lost its paragraph");
  return block.content;
};

/** Each range's start before its end, in any interleaving of the ranges. */
const markersArb = fc
  .array(fc.constantFrom<Kind>("comment", "moveFrom", "moveTo"), {
    minLength: 1,
    maxLength: 4,
  })
  .chain((kinds) => {
    const ids = kinds.flatMap((_, id) => [id, id]);
    return fc
      .shuffledSubarray(ids, { minLength: ids.length, maxLength: ids.length })
      .map((order) => {
        const open = new Set<number>();
        const markers = order.map((id) => {
          const kind = kinds[id] ?? "comment";
          if (open.has(id)) return endOf(kind, id + 1);
          open.add(id);
          return startOf(kind, id + 1);
        });
        const comments = kinds.flatMap((kind, id) =>
          kind === "comment" ? [id + 1] : [],
        );
        return { markers, comments };
      });
  });

const text = (words: string): Run => ({
  type: "run",
  content: [{ type: "text", text: words }],
});

const CARRIERS = {
  paragraph: (content: ParagraphContent[]): ParagraphContent[] => content,
  insertion: (content: ParagraphContent[]): ParagraphContent[] => [
    {
      type: "insertion",
      info: { id: 90, ...INFO },
      content: content as Insertion["content"],
    },
  ],
  control: (content: ParagraphContent[]): ParagraphContent[] => [
    {
      type: "inlineSdt",
      properties: { sdtType: "richText" },
      content: content as InlineSdt["content"],
    },
  ],
} as const;

const sourceArb = fc
  .record({
    ranges: markersArb,
    carrier: fc.constantFrom(
      ...(["paragraph", "insertion", "control"] as const),
    ),
    // A comment over the words around the markers travels as a mark.
    covered: fc.boolean(),
  })
  .map(({ ranges: { markers, comments }, carrier, covered }) => ({
    comments: covered ? [...comments, 9] : comments,
    content: [
      ...(covered ? [startOf("comment", 9)] : []),
      text("Before "),
      ...CARRIERS[carrier]([text("in "), ...markers, text("side ")]),
      ...(covered ? [endOf("comment", 9)] : []),
      ...[...comments, ...(covered ? [9] : [])].map((id): ParagraphContent => ({
        type: "commentReference",
        id,
      })),
      text("after."),
    ],
  }));

/** The markers and words in the order they are read, whatever carries them. */
const reading = (content: readonly ParagraphContent[]): string[] =>
  content.flatMap((item) => {
    if (item.type === "insertion" || item.type === "inlineSdt")
      return reading(item.content);
    if (item.type === "run")
      return item.content.flatMap((part) =>
        part.type === "text" ? [...part.text] : [],
      );
    return "id" in item ? [`${item.type} ${item.id}`] : [];
  });

test(
  "range markers that stand together keep their order, and the paragraph edits",
  async () => {
    await assertProperty(
      fc.property(sourceArb, async ({ content, comments }) => {
        const source = documentWith(content, comments);
        const back = fromProseDoc(toProseDoc(source), source, {
          stylesheetSource: { type: "package" },
        });
        expect(reading(contentOf(back))).toEqual(reading(content));
        for (const mode of ["direct", "tracked-changes"] as const) {
          const reviewer = await FolioDocxReviewer.fromBuffer(
            await createDocx(source),
            { author: "Reviewer" },
          );
          const block = reviewer.getContent()[0];
          if (block === undefined) throw new Error("Missing fixture");
          expect(
            reviewer.applyDocumentOperations(
              {
                version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                mode,
                operations: [
                  {
                    id: "insert",
                    type: "insertAfterBlock",
                    blockId: block.id,
                    text: "Written.",
                  },
                ],
              },
              { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
            ).skipped,
          ).toEqual([]);
          reviewer.acceptAll();
          expect(reviewer.getContent().map((read) => read.text)).toEqual([
            "Before in side after.",
            "Written.",
            "End.",
          ]);
        }
      }),
      {
        id: "range markers that stand together keep their order, and the paragraph edits",
        numRuns: 50,
      },
    );
  },
  propertyTestTimeout(60_000),
);

const acceptedOrRejected = async (
  source: Document,
  decision: "accept" | "reject",
) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await createDocx(source),
    { author: "Reviewer" },
  );
  if (decision === "accept") reviewer.acceptAll();
  else reviewer.rejectAll();
  expect(reviewer.getChanges()).toEqual([]);
  return reviewer.getContent().map((read) => read.text);
};

/** One move's words in two paragraphs; its first range ends in its second. */
const crossedMove = (): Document => {
  const source = documentWith(
    [
      { type: "moveFromRangeStart", id: 5, name: "move1", ...INFO },
      { type: "moveToRangeEnd", id: 2 },
      {
        type: "moveFrom",
        info: { id: 6, ...INFO },
        content: [text("Moved.")],
      },
      { type: "moveFromRangeEnd", id: 5 },
    ],
    [],
  );
  source.package.document.content.unshift({
    type: "paragraph",
    paraId: "C0000003",
    content: [
      { type: "moveToRangeStart", id: 2, name: "move1", ...INFO },
      { type: "moveTo", info: { id: 3, ...INFO }, content: [text("Moved.")] },
    ],
  });
  return source;
};

// Once the moved words are gone or restored, the end of the other range may
// stand inside an empty one.
for (const decision of ["accept", "reject"] as const)
  test(`${decision} all where one move's range ends inside another's`, async () => {
    expect(await acceptedOrRejected(crossedMove(), decision)).toEqual(
      decision === "accept" ? ["Moved.", "", "End."] : ["", "Moved.", "End."],
    );
  });

test("a paragraph before a crossed move range is deleted", async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await createDocx(crossedMove()),
    { author: "Reviewer" },
  );
  const [block] = reviewer.getContent();
  if (block === undefined) throw new Error("Missing fixture");
  const { applied, skipped } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "direct",
      operations: [{ id: "delete", type: "deleteBlock", blockId: block.id }],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect({ applied: applied.length, skipped }).toEqual({
    applied: 1,
    skipped: [],
  });
  reviewer.acceptAll();
  expect(reviewer.getContent().map((read) => read.text)).toEqual(["", "End."]);
});

test("comment points crossing between two smart tags keep their order", async () => {
  const tag = (content: ParagraphContent[]): ParagraphContent => ({
    type: "inlineWrapper",
    kind: "smartTag",
    element: "place",
    content,
  });
  const content = [
    tag([startOf("comment", 1), startOf("comment", 2)]),
    tag([endOf("comment", 1), endOf("comment", 2)]),
    { type: "commentReference", id: 1 },
    { type: "commentReference", id: 2 },
    { type: "run", content: [{ type: "text", text: "Words." }] },
  ] satisfies ParagraphContent[];
  expect(
    await acceptedOrRejected(documentWith(content, [1, 2]), "accept"),
  ).toEqual(["Words.", "End."]);
});
