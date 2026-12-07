import { expect, test } from "bun:test";

import { projectReview } from "../../../../../test/reviewProjection";
import type {
  BlockContent,
  Document,
  Hyperlink,
  InlineSdt,
  Paragraph,
  ParagraphContent,
} from "../../model/document";
import { applyDocumentOp } from "../apply";
import { childNodes, type InlineNode } from "../leaves";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const { ACCEPT, REJECT } = REVISION_DECISIONS;

const resolve = (
  document: Document,
  ids: number[],
  decision: RevisionDecision,
): Document => {
  if (ids.length === 0) return document;
  const applied = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: ids,
    decision,
  });
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

const link = (children: Hyperlink["children"]): Hyperlink => ({
  type: "hyperlink",
  rId: "rId9",
  href: "https://example.org",
  children,
});

const control = (id: number): InlineSdt => ({
  type: "inlineSdt",
  properties: { sdtType: "richText", id, tag: "clause" },
  content: [{ type: "run", content: [{ type: "tab" }] }],
});

const stamp = (id: number, second: number) => ({
  id,
  author: "C",
  date: `2026-03-04T05:00:0${String(second)}Z`,
});

// Insertion 1 split one control in two with a link holding `_Link`; a later
// paragraph split (2) put the first control in a paragraph of its own, and
// insertions 3 and 4 were typed before insertion 1.
const tracked = (): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "10000000",
          content: [control(1)],
          pPrMark: { kind: "ins", info: stamp(2, 1), resolutionJoin: 0 },
        },
        {
          type: "paragraph",
          paraId: "00000001",
          content: [
            {
              type: "insertion",
              info: stamp(3, 2),
              content: [
                { type: "run", content: [{ type: "text", text: "x" }] },
              ],
              resolutionJoins: { before: 0, after: 0, remove: 0 },
            },
            {
              type: "insertion",
              info: stamp(4, 3),
              content: [
                { type: "bookmarkStart", id: 2, name: "_Ref2" },
                link([]),
              ],
              resolutionJoins: { before: 0, after: 0, remove: 0 },
            },
            {
              type: "insertion",
              info: stamp(1, 0),
              content: [
                link([
                  {
                    type: "inlineWrapper",
                    kind: "bidi",
                    control: "embedding",
                    content: [{ type: "commentReference", id: 7 }],
                  },
                ]),
                link([{ type: "bookmarkStart", id: 1, name: "_Link" }]),
              ],
              resolutionJoins: { before: 0, after: 0, remove: 1 },
            },
            control(293648),
          ],
        },
      ],
    },
  },
});

const IDS = [1, 2, 3, 4] as const;
type Id = (typeof IDS)[number];

const keptMarkers = (nodes: readonly InlineNode[]): ParagraphContent[] =>
  nodes.flatMap((node): ParagraphContent[] =>
    node.type === "bookmarkStart" || node.type === "bookmarkEnd"
      ? [node]
      : keptMarkers(childNodes(node) ?? []),
  );

type Split = { type: "split"; markers: ParagraphContent[] };
type SourceItem = ParagraphContent | Split;

/**
 * The paragraphs the source markup gives under `decisions`. An accepted
 * insertion unwraps. A rejected one leaves the bookmarks it holds where it
 * stood, except one that split a control: what it held was made inside that
 * control, so its bookmarks go where the control's pieces meet again, or
 * into the piece after the split when nothing but bookmarks stands between
 * it and the paragraph's start. Content standing there keeps them beside it.
 * A rejected paragraph mark joins its paragraph to the next.
 */
const fromSource = (
  document: Document,
  decisions: ReadonlyMap<number, RevisionDecision>,
): BlockContent[] => {
  const decided = (id: number): RevisionDecision =>
    decisions.get(id) ??
    expect.unreachable(`No decision for change ${String(id)}.`);
  const items = (paragraph: Paragraph): SourceItem[] =>
    paragraph.content.flatMap((node): SourceItem[] => {
      if (node.type !== "insertion") return [node];
      if (decided(node.info.id) === ACCEPT) return node.content;
      const markers = keptMarkers(node.content);
      return (node.resolutionJoins?.remove ?? 0) > 0
        ? [{ type: "split", markers }]
        : markers;
    });
  const rejoined = (source: readonly SourceItem[]): ParagraphContent[] => {
    const out: ParagraphContent[] = [];
    for (let index = 0; index < source.length; index += 1) {
      const item = source[index];
      if (item === undefined) continue;
      if (item.type !== "split") {
        out.push(item);
        continue;
      }
      // What stands before the split, past the bookmarks standing there.
      let before = out.length - 1;
      while (out[before]?.type === "bookmarkStart") before -= 1;
      const piece = out[before];
      const next = source[index + 1];
      if (
        next?.type !== "inlineSdt" ||
        (piece !== undefined && piece.type !== "inlineSdt")
      ) {
        out.push(...item.markers);
        continue;
      }
      index += 1;
      if (piece === undefined) {
        out.push({ ...next, content: [...item.markers, ...next.content] });
        continue;
      }
      const between = out.splice(before);
      out.push({
        ...piece,
        content: [
          ...piece.content,
          ...between.slice(1),
          ...item.markers,
          ...next.content,
        ],
      });
    }
    return out;
  };
  const paragraphs: Paragraph[] = [];
  let pending: SourceItem[] = [];
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph")
      return expect.unreachable("The fixture holds paragraphs only.");
    pending.push(...items(block));
    const { pPrMark, content: _content, ...rest } = block;
    if (pPrMark !== undefined && decided(pPrMark.info.id) === REJECT) continue;
    paragraphs.push({ ...rest, content: rejoined(pending) });
    pending = [];
  }
  return paragraphs;
};

const permutations = <T>(items: readonly T[]): T[][] => {
  if (items.length <= 1) return [[...items]];
  const orders: T[][] = [];
  for (const [index, item] of items.entries())
    for (const rest of permutations(items.filter((_, at) => at !== index)))
      orders.push([item, ...rest]);
  return orders;
};

const projected = (content: BlockContent[]) =>
  projectReview({
    document: { package: { document: { content } } },
    projection: "π′",
  });

test("a marker kept from an insertion that split a control goes into the control whatever the review order", () => {
  const mismatches: string[] = [];
  for (let mask = 0; mask < 1 << IDS.length; mask += 1) {
    const decisions = new Map(
      IDS.map((id, index) => [id, (mask >> index) & 1 ? REJECT : ACCEPT]),
    );
    const label = IDS.map((id) => decisions.get(id)?.[0]).join("");
    const expected = projected(fromSource(tracked(), decisions));
    const of = (decision: RevisionDecision) =>
      IDS.filter((id) => decisions.get(id) === decision);
    const inTurn = (order: readonly Id[]): Document => {
      let document = tracked();
      for (const id of order)
        document = resolve(
          document,
          [id],
          decisions.get(id) ?? expect.unreachable("Every id is decided."),
        );
      return document;
    };
    const runs: [string, Document][] = [
      ...permutations(IDS).map((order): [string, Document] => [
        order.join(""),
        inTurn(order),
      ]),
      [
        "accepted, then rejected",
        resolve(resolve(tracked(), of(ACCEPT), ACCEPT), of(REJECT), REJECT),
      ],
      [
        "rejected, then accepted",
        resolve(resolve(tracked(), of(REJECT), REJECT), of(ACCEPT), ACCEPT),
      ],
    ];
    for (const [name, document] of runs) {
      const actual = projected(document.package.document.content);
      if (!Bun.deepEquals(actual, expected))
        mismatches.push(
          `${label} ${name}: ${JSON.stringify(actual)} != ${JSON.stringify(expected)}`,
        );
    }
  }
  expect(mismatches).toEqual([]);
});
