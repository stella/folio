/**
 * A direct replacement that retires comments removes their anchors wherever
 * they stand, past the replaced range too. Its text still goes where the
 * range stood, among the anchors that stay: where accepting the same
 * suggestion puts it, when the two remove the same anchors.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  CommentRangeEnd,
  Document,
  ParagraphContent,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { storyParagraphs } from "../blocks";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  type EditorIntent,
} from "../editorIntent";
import { type InlineNode, isCommentAnchor, leafSpans } from "../leaves";
import { paragraphLength } from "../offsets";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type TextPosition,
} from "../types";

/** A character the generated documents never hold. */
const MARK = "\u2603";

type Mode = "direct" | "accepted";

const leafText = (node: InlineNode): string => {
  if (isCommentAnchor(node)) return `<${node.type}:${node.id}>`;
  return node.type === "text" ? node.text : `<${node.type}>`;
};

/** Each paragraph's units and comment anchors in order. */
const anchoredText = (document: Document): string =>
  storyParagraphs(document.package.document)
    .map(({ paragraph }) =>
      leafSpans(paragraph.content)
        .map(({ node }) => leafText(node))
        .join(""),
    )
    .join("\n");

/** The edit applied directly, or suggested and then accepted. */
const replaced = (document: Document, intent: EditorIntent, mode: Mode) => {
  const allocation = allocateEditorIntentIds(document, intent).unwrap();
  const compiled = compileEditorIntent(document, {
    intent,
    mode:
      mode === "accepted"
        ? {
            type: "suggesting",
            revision: {
              id: allocation.revisionId,
              author: "A",
              date: "2026-12-20T00:00:00Z",
            },
            newIds: allocation.newIds,
          }
        : { type: "editing", newIds: allocation.newIds },
  });
  if (compiled.isErr()) return { refused: compiled.error.reason };
  const applied = applyDocumentOps(document, compiled.value.ops);
  if (applied.isErr()) throw applied.error;
  let result = applied.value.document;
  if (mode === "accepted" && applied.value.revisions.length > 0) {
    const accepted = applyDocumentOp(result, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: applied.value.revisions,
      decision: REVISION_DECISIONS.ACCEPT,
    });
    if (accepted.isErr()) throw accepted.error;
    result = accepted.value.document;
  }
  return { text: anchoredText(result) };
};

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

const PARA_ID = "00000001";

const WRAPPERS = ["none", "hyperlink", "control"] as const;

/** Which comments a generated replacement retires: ones it holds whole, or any. */
const RETIREMENTS = ["whole", "any"] as const;

const anchorOf = (node: InlineNode) =>
  isCommentAnchor(node) ? node.id : undefined;

type CommentSeed = {
  start: number;
  end: number;
  reference: boolean;
  wrapper: (typeof WRAPPERS)[number];
};

/** A comment's end mark, alone in a link or in a suggestion inside a control. */
const endMark = (
  id: number,
  wrapper: CommentSeed["wrapper"],
): ParagraphContent => {
  const mark: CommentRangeEnd = { type: "commentRangeEnd", id };
  switch (wrapper) {
    case "none":
      return mark;
    case "hyperlink":
      return {
        type: "hyperlink",
        rId: "rId9",
        href: "https://example.org",
        children: [mark],
      };
    case "control":
      return {
        type: "inlineSdt",
        properties: { sdtType: "richText", id: 100 + id, tag: "clause" },
        content: [
          {
            type: "insertion",
            info: { id: 200 + id, author: "B", date: "2026-12-20T00:00:00Z" },
            content: [mark],
          },
        ],
      };
    default:
      wrapper satisfies never;
      throw new TypeError(`Unknown wrapper ${String(wrapper)}`);
  }
};

/** One paragraph of runs with up to three comments anchored across them. */
const commentedDocument = (
  texts: readonly string[],
  comments: readonly CommentSeed[],
): Document => {
  const slots = texts.length + 1;
  const spans = comments.map(({ start, end, reference, wrapper }, index) => {
    const from = start % slots;
    return {
      id: index + 1,
      from,
      to: from + (end % (slots - from)),
      reference,
      wrapper,
    };
  });
  const ends = (slot: number, empty: boolean): ParagraphContent[] =>
    spans
      .filter(({ from, to }) => to === slot && (from === slot) === empty)
      .flatMap(({ id, reference, wrapper }): ParagraphContent[] =>
        reference
          ? [endMark(id, wrapper), { type: "commentReference", id }]
          : [endMark(id, wrapper)],
      );
  // At each slot, the ranges closing there come before those opening, and
  // a range that opens and closes there holds nothing between its ends.
  const content = Array.from({ length: slots }, (_, slot) => [
    ...ends(slot, false),
    ...spans
      .filter(({ from }) => from === slot)
      .map(({ id }): ParagraphContent => ({ type: "commentRangeStart", id })),
    ...ends(slot, true),
    ...texts.slice(slot, slot + 1).map(run),
  ]).flat();
  return {
    package: {
      document: {
        content: [{ type: "paragraph", paraId: PARA_ID, content }],
        comments: comments.map((_, index) => ({
          id: index + 1,
          author: "A",
          anchorKind: "range",
          content: [],
        })),
      },
    },
  };
};

const at = (offset: number): TextPosition => ({
  story: OP_STORIES.MAIN,
  blockId: PARA_ID,
  offset,
});

test(
  "a direct replacement retiring comments gives the accepted suggestion",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(fc.stringMatching(/^[a-e]{1,3}$/u), {
          minLength: 1,
          maxLength: 5,
        }),
        fc.array(
          fc.record({
            start: fc.nat(),
            end: fc.nat(),
            reference: fc.boolean(),
            wrapper: fc.constantFrom(...WRAPPERS),
          }),
          { minLength: 1, maxLength: 3 },
        ),
        fc.nat(),
        fc.nat(),
        fc.nat(),
        fc.constantFrom(...RETIREMENTS),
        (texts, comments, start, end, retiring, retirement) => {
          const document = commentedDocument(texts, comments);
          const paragraph = storyParagraphs(document.package.document).at(
            0,
          )?.paragraph;
          if (paragraph === undefined) return;
          const length = paragraphLength(paragraph);
          const spans = leafSpans(paragraph.content);
          // Where comment `id`'s anchors begin and end.
          const extent = (id: number) => {
            const own = spans.filter(({ node }) => anchorOf(node) === id);
            return {
              opening: own.at(0)?.before.offset ?? 0,
              closing: own.at(-1)?.after.offset ?? length,
            };
          };
          // The "whole" range holds one chosen comment and retires a subset
          // of those it holds whole; the "any" range retires any comments,
          // holding part of some.
          const chosen = extent(1 + (retiring % comments.length));
          const from =
            retirement === "whole"
              ? start % (chosen.opening + 1)
              : start % length;
          const to =
            retirement === "whole"
              ? chosen.closing + (end % (length - chosen.closing + 1))
              : from + 1 + (end % (length - from));
          fc.pre(from < to);
          const candidates = comments
            .map((_, index) => index + 1)
            .filter((id) => {
              if (retirement === "any") return true;
              const { opening, closing } = extent(id);
              return opening >= from && closing <= to;
            });
          const retireCommentIds = candidates.filter(
            (_, index) =>
              ((retiring % (2 ** candidates.length - 1)) + 1) & (1 << index),
          );
          const intent = (text: string): EditorIntent => ({
            type: "replaceText",
            from: at(from),
            to: at(to),
            text,
            retireCommentIds,
          });
          // Where the two modes remove the same anchors, the text goes to
          // the same place among those that stay.
          const deleted = replaced(document, intent(""), "direct");
          const suggestedDeletion = replaced(document, intent(""), "accepted");
          fc.pre(
            "text" in deleted &&
              "text" in suggestedDeletion &&
              deleted.text === suggestedDeletion.text,
          );
          const direct = replaced(document, intent(MARK), "direct");
          expect(direct).not.toHaveProperty("refused");
          expect(direct).toEqual(replaced(document, intent(MARK), "accepted"));
        },
      ),
      {
        id: "a direct replacement retiring comments gives the accepted suggestion",
        numRuns: 300,
      },
    );
  },
  propertyTestTimeout(60_000),
);

test("text replacing a commented stretch while retiring its comment goes where the stretch stood", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              run("pq"),
              { type: "commentRangeStart", id: 1 },
              run("abc"),
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
              run("z"),
            ],
          },
        ],
        comments: [{ id: 1, author: "A", anchorKind: "range", content: [] }],
      },
    },
  };
  expect(
    replaced(
      document,
      {
        type: "replaceText",
        from: at(2),
        to: at(5),
        text: "x",
        retireCommentIds: [1],
      },
      "direct",
    ),
  ).toEqual({ text: "pqxz" });
});

test("text replacing a commented stretch while retiring its comment stays out of the next comment", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              run("pq"),
              { type: "commentRangeStart", id: 1 },
              run("abc"),
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
              { type: "commentRangeStart", id: 2 },
              run("z"),
              { type: "commentRangeEnd", id: 2 },
            ],
          },
        ],
        comments: [1, 2].map((id) => ({
          id,
          author: "A",
          anchorKind: "range" as const,
          content: [],
        })),
      },
    },
  };
  expect(
    replaced(
      document,
      {
        type: "replaceText",
        from: at(2),
        to: at(5),
        text: "x",
        retireCommentIds: [1],
      },
      "direct",
    ),
  ).toEqual({
    text: "pqx<commentRangeStart:2>z<commentRangeEnd:2>",
  });
});

test("text replacing words while retiring a comment that ends past them follows the ends there", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              { type: "commentRangeStart", id: 1 },
              run("pq"),
              { type: "commentRangeStart", id: 2 },
              run("abc"),
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
              { type: "commentRangeEnd", id: 2 },
            ],
          },
        ],
        comments: [1, 2].map((id) => ({
          id,
          author: "A",
          anchorKind: "range" as const,
          content: [],
        })),
      },
    },
  };
  const intent: EditorIntent = {
    type: "replaceText",
    from: at(2),
    to: at(5),
    text: "x",
    retireCommentIds: [2],
  };
  const expected = {
    text: "<commentRangeStart:1>pq<commentRangeEnd:1><commentReference:1>x",
  };
  expect(replaced(document, intent, "accepted")).toEqual(expected);
  expect(replaced(document, intent, "direct")).toEqual(expected);
});

test("text replacing a comment's reference while retiring it, when the comment keeps words, stays out of the next comment", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              { type: "commentRangeStart", id: 1 },
              run("b"),
              run("a"),
              { type: "commentReference", id: 1 },
              { type: "commentRangeStart", id: 2 },
              { type: "commentRangeEnd", id: 1 },
              run("c"),
              { type: "commentRangeEnd", id: 2 },
            ],
          },
        ],
        comments: [1, 2].map((id) => ({
          id,
          author: "A",
          anchorKind: "range" as const,
          content: [],
        })),
      },
    },
  };
  const intent: EditorIntent = {
    type: "replaceText",
    from: at(1),
    to: at(3),
    text: "X",
    retireCommentIds: [1],
  };
  const expected = {
    text: "<commentRangeStart:1>bX<commentRangeStart:2><commentRangeEnd:1>c<commentRangeEnd:2>",
  };
  expect(replaced(document, intent, "accepted")).toEqual(expected);
  expect(replaced(document, intent, "direct")).toEqual(expected);
});

test("text replacing words into a tracked deletion while retiring a comment goes past the deletion", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              { type: "commentRangeStart", id: 2 },
              run("z"),
              { type: "commentRangeStart", id: 1 },
              run("a"),
              { type: "commentRangeEnd", id: 1 },
              {
                type: "deletion",
                info: { id: 10, author: "B", date: "2026-12-20T00:00:00Z" },
                content: [run("bc")],
              },
              { type: "commentReference", id: 1 },
              { type: "commentRangeEnd", id: 2 },
            ],
          },
        ],
        comments: [1, 2].map((id) => ({
          id,
          author: "A",
          anchorKind: "range" as const,
          content: [],
        })),
      },
    },
  };
  const intent = (text: string): EditorIntent => ({
    type: "replaceText",
    from: at(1),
    to: at(3),
    text,
    retireCommentIds: [1],
  });
  expect(replaced(document, intent("X"), "accepted")).toEqual({
    text: "<commentRangeStart:2>zbc<commentRangeEnd:2>X",
  });
  const deleted = replaced(document, intent(""), "direct");
  if (!("text" in deleted)) throw new TypeError("The deletion was refused.");
  expect(replaced(document, intent("X"), "direct")).toEqual({
    text: `${deleted.text}X`,
  });
});
