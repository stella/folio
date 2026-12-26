/**
 * Deciding a tracked mark on the paragraph that ends a container comes out the
 * same in every container: the body, a block control, a note, a header and a
 * footer give what a table cell holding the same blocks gives. The decision is
 * undone and redone exactly. (A custom XML element holds no story's or cell's
 * last paragraph, so it only stands before one.)
 *
 * The laws in `review.property` leave these marks out: no tracked operation
 * makes one, but an opened file can hold it.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../test/arbitraryValue";
import { coverageSample } from "../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  ParagraphMarkChange,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { storyBody } from "../blocks";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  type OpStory,
  REVISION_DECISIONS,
} from "../types";

const FINAL = "20000001";
const FINAL_MARK_ID = 7;
const EARLIER_MARK_ID = 8;
const info = (id: number) => ({
  id,
  author: "Reviewer",
  date: "2026-10-19T00:00:00Z",
});
const textRun = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});
const paragraph = (
  paraId: string,
  content: ParagraphContent[] = [],
): Paragraph => ({ type: "paragraph", paraId, content });

const CONTAINERS = [
  "body",
  "control",
  "footnote",
  "header",
  "footer",
  "cell",
] as const;
type Container = (typeof CONTAINERS)[number];

const storyOf = (container: Container): OpStory => {
  switch (container) {
    case "footnote":
      return { kind: "footnote", id: 1 };
    case "header":
    case "footer":
      return { kind: container, rId: "rId1" };
    case "body":
    case "control":
    case "cell":
      return OP_STORIES.MAIN;
    default:
      return container satisfies never;
  }
};

const cellOf = (content: BlockContent[]): BlockContent => ({
  type: "table",
  rows: [{ type: "tableRow", cells: [{ type: "tableCell", content }] }],
});

const documentOf = (container: Container, blocks: BlockContent[]): Document => {
  const opening = paragraph("10000001", [textRun("Opening")]);
  const closing = paragraph("10000002", [textRun("Closing")]);
  const main = (content: BlockContent[]) => ({ document: { content } });
  switch (container) {
    case "body":
      return { package: main(blocks) };
    case "control":
      return {
        package: main([
          opening,
          {
            type: "blockSdt",
            properties: { sdtType: "richText", id: 70 },
            content: blocks,
          },
        ]),
      };
    case "footnote":
      return {
        package: {
          ...main([
            paragraph("10000001", [
              { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
            ]),
          ]),
          footnotes: [{ type: "footnote", id: 1, content: blocks }],
        },
      };
    case "header":
      return {
        package: {
          ...main([opening]),
          headers: new Map([
            [
              "rId1",
              { type: "header", hdrFtrType: "default", content: blocks },
            ],
          ]),
        },
      };
    case "footer":
      return {
        package: {
          ...main([opening]),
          footers: new Map([
            [
              "rId1",
              { type: "footer", hdrFtrType: "default", content: blocks },
            ],
          ]),
        },
      };
    case "cell":
      return { package: main([cellOf(blocks), closing]) };
    default:
      return container satisfies never;
  }
};

/** The blocks `documentOf` put in the container, as they stand now. */
const blocksIn = (
  container: Container,
  document: Document,
): readonly BlockContent[] => {
  const { content } = storyBody(document, storyOf(container));
  if (container === "control") {
    const control = content.at(1);
    return control?.type === "blockSdt"
      ? control.content
      : panic("The container's control is gone.");
  }
  if (container !== "cell") return content;
  const table = content.at(0);
  return (
    (table?.type === "table"
      ? table.rows.at(0)?.cells.at(0)?.content
      : undefined) ?? panic("The container's cell is gone.")
  );
};

const LEADS = [
  "text",
  "empty",
  "pendingText",
  "pendingEmpty",
  "table",
  "wrapper",
  "marker",
] as const;
const HOLDINGS = [
  "nothing",
  "text",
  "bookmark",
  "bookmarkEnd",
  "commentMarkers",
  "insertedText",
] as const;

const MARK_KINDS = [
  "ins",
  "del",
  "moveTo",
  "moveFrom",
] as const satisfies readonly ParagraphMarkChange["kind"][];
type MarkKind = (typeof MARK_KINDS)[number];

const scenario = fc.record({
  leads: fc.array(fc.constantFrom(...LEADS), { maxLength: 3 }),
  holding: fc.oneof(
    { arbitrary: fc.constant("nothing" as const), weight: 2 },
    { arbitrary: fc.constantFrom(...HOLDINGS), weight: 1 },
  ),
  kind: fc.constantFrom(...MARK_KINDS),
  decision: fc.constantFrom(
    REVISION_DECISIONS.ACCEPT,
    REVISION_DECISIONS.REJECT,
  ),
  /** Whether a mark pending before the last paragraph is decided with it. */
  together: fc.boolean(),
});
type Scenario = ArbitraryValue<typeof scenario>;

const leadBlocks = (
  lead: (typeof LEADS)[number],
  index: number,
  kind: MarkKind,
): BlockContent[] => {
  const paraId = `3000000${String(index)}`;
  const markId = EARLIER_MARK_ID + index;
  switch (lead) {
    case "text":
      return [paragraph(paraId, [textRun("Kept")])];
    case "empty":
      return [paragraph(paraId)];
    case "pendingText":
      return [
        {
          ...paragraph(paraId, [textRun("Pending")]),
          pPrMark: { kind, info: info(markId) },
        },
      ];
    case "pendingEmpty":
      return [{ ...paragraph(paraId), pPrMark: { kind, info: info(markId) } }];
    case "table":
      return [cellOf([paragraph(paraId, [textRun("Cell")])])];
    case "wrapper":
      return [
        {
          type: "blockCustomXml",
          openingXml: '<w:customXml w:element="part">',
          closingXml: "</w:customXml>",
          content: [paragraph(paraId, [textRun("Wrapped")])],
        },
      ];
    case "marker":
      return [
        { type: "bookmarkStart", id: 50 + index, name: `lead${String(index)}` },
        { type: "bookmarkEnd", id: 50 + index },
      ];
    default:
      return lead satisfies never;
  }
};

const heldContent = (
  holding: (typeof HOLDINGS)[number],
): ParagraphContent[] => {
  switch (holding) {
    case "nothing":
      return [];
    case "text":
      return [textRun("Last")];
    case "bookmark":
      return [
        { type: "bookmarkStart", id: 60, name: "held" },
        { type: "bookmarkEnd", id: 60 },
      ];
    case "bookmarkEnd":
      return [{ type: "bookmarkEnd", id: 60 }];
    case "commentMarkers":
      return [
        { type: "commentRangeStart", id: 61 },
        { type: "commentRangeEnd", id: 61 },
      ];
    case "insertedText":
      return [
        { type: "insertion", info: info(30), content: [textRun("Added")] },
      ];
    default:
      return holding satisfies never;
  }
};

const blocksOf = ({ leads, holding, kind }: Scenario): BlockContent[] => [
  ...leads.flatMap((lead, index) => leadBlocks(lead, index, kind)),
  {
    ...paragraph(FINAL, heldContent(holding)),
    pPrMark: { kind, info: info(FINAL_MARK_ID) },
  },
];

const decide = (container: Container, picked: Scenario) => {
  const document = documentOf(container, blocksOf(picked));
  const earlier = picked.leads.flatMap((lead, index) =>
    lead === "pendingText" || lead === "pendingEmpty"
      ? [EARLIER_MARK_ID + index]
      : [],
  );
  const decided = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: storyOf(container),
    revisionIds: [FINAL_MARK_ID, ...(picked.together ? earlier : [])],
    decision: picked.decision,
  });
  if (decided.isErr()) return { refused: decided.error.reason };
  const { document: resolved, inverse } = decided.value;
  const undone = applyDocumentOps(resolved, inverse).unwrap();
  expect(undone.document).toStrictEqual(document);
  expect(
    applyDocumentOps(undone.document, undone.inverse).unwrap().document,
  ).toStrictEqual(resolved);
  return { blocks: blocksIn(container, resolved) };
};

describe("a decided mark on a container's last paragraph", () => {
  test(
    "comes out as it does in a cell",
    async () => {
      await assertProperty(
        fc.property(
          fc.constantFrom(...CONTAINERS),
          scenario,
          (container, picked) => {
            expect(decide(container, picked)).toStrictEqual(
              decide("cell", picked),
            );
          },
        ),
        {
          numRuns: 600,
          id: "a decided container-final mark comes out as in a cell",
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("is drawn after every kind of block, and an empty one often goes", async () => {
    const sample = await coverageSample(scenario, 300);
    expect(new Set(sample.map(({ leads }) => leads.at(-1))).size).toBe(
      LEADS.length + 1,
    );
    expect(new Set(sample.map(({ holding }) => holding)).size).toBe(
      HOLDINGS.length,
    );
    const goes = sample.filter((picked) => {
      const { blocks } = decide("cell", picked);
      return (
        blocks !== undefined &&
        !blocks.some(
          (block) => block.type === "paragraph" && block.paraId === FINAL,
        )
      );
    });
    expect(goes.length).toBeGreaterThan(sample.length / 20);
  });

  const empty: Scenario = {
    leads: [],
    holding: "nothing",
    kind: "ins",
    decision: REVISION_DECISIONS.REJECT,
    together: false,
  };
  test.each(CONTAINERS)(
    "goes with its rejected empty paragraph, added or moved there: %s",
    (container) => {
      for (const kind of ["ins", "moveTo"] as const)
        expect(
          decide(container, { ...empty, kind, leads: ["text"] }),
        ).toStrictEqual({
          blocks: [paragraph("30000000", [textRun("Kept")])],
        });
    },
  );
  test.each(CONTAINERS)(
    "leaves the empty paragraph the container needs to end with: %s",
    (container) => {
      expect(decide(container, empty)).toStrictEqual({
        blocks: [paragraph(FINAL)],
      });
      expect(decide(container, { ...empty, leads: ["table"] })).toStrictEqual({
        blocks: [
          cellOf([paragraph("30000000", [textRun("Cell")])]),
          paragraph(FINAL),
        ],
      });
    },
  );

  const rejectedInBody = (content: BlockContent[]) => {
    const document = documentOf("body", content);
    const decided = applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [FINAL_MARK_ID],
      decision: REVISION_DECISIONS.REJECT,
    }).unwrap();
    expect(
      applyDocumentOps(decided.document, decided.inverse).unwrap().document,
    ).toStrictEqual(document);
    return blocksIn("body", decided.document);
  };
  const inserted = (content: ParagraphContent[] = []): Paragraph => ({
    ...paragraph(FINAL, content),
    pPrMark: { kind: "ins", info: info(FINAL_MARK_ID) },
  });
  const kept = paragraph("30000000", [textRun("Kept")]);
  const ending = { ...kept, sectionProperties: { pageWidth: 9000 } };

  test("leaves the section break before it where it was", () => {
    expect(rejectedInBody([ending, inserted()])).toStrictEqual([ending]);
  });

  test("takes the section break it carries with it", () => {
    expect(
      rejectedInBody([
        kept,
        { ...inserted(), sectionProperties: { pageWidth: 9000 } },
      ]),
    ).toStrictEqual([kept]);
  });

  test("stays on a paragraph a note reference keeps", () => {
    const reference: ParagraphContent = {
      type: "run",
      content: [{ type: "footnoteRef", id: 1 }],
    };
    expect(rejectedInBody([kept, inserted([reference])])).toStrictEqual([
      kept,
      paragraph(FINAL, [reference]),
    ]);
  });
});
