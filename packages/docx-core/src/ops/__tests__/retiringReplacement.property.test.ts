/**
 * A direct replacement that retires comments removes their anchors wherever
 * they stand, past the replaced range too. Its text still goes where the
 * range stood, among the anchors that stay: where accepting the same
 * suggestion puts it, when the two remove the same anchors.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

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
  return {
    text: anchoredText(result),
    comments: (result.package.document.comments ?? []).map(({ id }) => id),
  };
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
          // A replacement names only comments whose reference mark it
          // takes; naming any other is refused.
          const referenceTaken = (id: number) =>
            spans.some(
              ({ node, before, after }) =>
                node.type === "commentReference" &&
                node.id === id &&
                before.offset >= from &&
                after.offset <= to,
            );
          const candidates = comments
            .map((_, index) => index + 1)
            .filter((id) => {
              if (!referenceTaken(id)) return false;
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
          for (const text of ["", MARK])
            expect(replaced(document, intent(text), "direct")).toEqual(
              replaced(document, intent(text), "accepted"),
            );
          const kept = comments
            .map((_, index) => index + 1)
            .find((id) => !referenceTaken(id));
          if (kept !== undefined)
            for (const mode of ["direct", "accepted"] as const)
              expect(
                replaced(
                  document,
                  {
                    type: "replaceText",
                    from: at(from),
                    to: at(to),
                    text: MARK,
                    retireCommentIds: [...retireCommentIds, kept],
                  },
                  mode,
                ),
              ).toEqual({ refused: "invalidOperation" });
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

/** `document` with comment `ids`' reference marks each in another author's pending insertion. */
const withInsertedReferences = (
  document: Document,
  ids: ReadonlySet<number>,
): Document => ({
  package: {
    ...document.package,
    document: {
      ...document.package.document,
      content: document.package.document.content.map((block) =>
        block.type === "paragraph"
          ? {
              ...block,
              content: block.content.map((node): ParagraphContent =>
                node.type === "commentReference" && ids.has(node.id)
                  ? {
                      type: "insertion",
                      info: {
                        id: 400 + node.id,
                        author: "B",
                        date: "2026-12-20T00:00:00Z",
                      },
                      content: [node],
                    }
                  : node,
              ),
            }
          : block,
      ),
    },
  },
});

test(
  "a replacement taking reference marks another author inserted gives the accepted suggestion",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(fc.stringMatching(/^[a-e]{1,3}$/u), {
          minLength: 1,
          maxLength: 4,
        }),
        fc.array(
          fc.record({
            start: fc.nat(),
            end: fc.nat(),
            inserted: fc.boolean(),
            wrapper: fc.constantFrom(...WRAPPERS),
          }),
          { minLength: 1, maxLength: 3 },
        ),
        fc.nat(),
        fc.nat(),
        fc.nat(),
        (texts, comments, start, end, retiring) => {
          const document = withInsertedReferences(
            commentedDocument(
              texts,
              comments.map((seed) => ({
                start: seed.start,
                end: seed.end,
                reference: true,
                wrapper: seed.wrapper,
              })),
            ),
            new Set(
              comments.flatMap(({ inserted }, index) =>
                inserted ? [index + 1] : [],
              ),
            ),
          );
          const paragraph = storyParagraphs(document.package.document).at(
            0,
          )?.paragraph;
          if (paragraph === undefined) return;
          const length = paragraphLength(paragraph);
          const from = start % length;
          const to = from + 1 + (end % (length - from));
          const spans = leafSpans(paragraph.content);
          const taken = comments
            .map((_, index) => index + 1)
            .filter((id) =>
              spans.some(
                ({ node, before, after }) =>
                  node.type === "commentReference" &&
                  node.id === id &&
                  before.offset >= from &&
                  after.offset <= to,
              ),
            );
          const retireCommentIds = taken.filter(
            (_, index) => (retiring >> index) & 1,
          );
          for (const text of ["", MARK]) {
            const intent: EditorIntent = {
              type: "replaceText",
              from: at(from),
              to: at(to),
              text,
              retireCommentIds,
            };
            expect(replaced(document, intent, "direct")).toEqual(
              replaced(document, intent, "accepted"),
            );
          }
        },
      ),
      {
        id: "a replacement taking reference marks another author inserted gives the accepted suggestion",
        numRuns: 200,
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
        to: at(6),
        text: "x",
        retireCommentIds: [1],
      },
      "direct",
    ),
  ).toEqual({ text: "pqxz", comments: [] });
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
        to: at(6),
        text: "x",
        retireCommentIds: [1],
      },
      "direct",
    ),
  ).toEqual({
    text: "pqx<commentRangeStart:2>z<commentRangeEnd:2>",
    comments: [2],
  });
});

test("text replacing a comment's reference while retiring it stays out of the next comment, and the comment goes whole", () => {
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
    text: "bX<commentRangeStart:2>c<commentRangeEnd:2>",
    comments: [2],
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
    to: at(5),
    text,
    retireCommentIds: [1],
  });
  const expected = {
    text: "<commentRangeStart:2>zbc<commentRangeEnd:2>X",
    comments: [2],
  };
  expect(replaced(document, intent("X"), "accepted")).toEqual(expected);
  expect(replaced(document, intent("X"), "direct")).toEqual(expected);
});

test("a direct replacement retiring a comment drops a link the retirement empties", () => {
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
              run("ab"),
              {
                type: "hyperlink",
                rId: "rId9",
                href: "https://example.org",
                children: [
                  { type: "commentRangeEnd", id: 1 },
                  { type: "commentReference", id: 1 },
                ],
              },
              run("z"),
            ],
          },
        ],
        comments: [{ id: 1, author: "A", anchorKind: "range", content: [] }],
      },
    },
  };
  for (const text of ["", "x"]) {
    const intent: EditorIntent = {
      type: "replaceText",
      from: at(2),
      to: at(5),
      text,
      retireCommentIds: [1],
    };
    const expected = { text: `pq${text}z`, comments: [] };
    expect(replaced(document, intent, "accepted")).toEqual(expected);
    expect(replaced(document, intent, "direct")).toEqual(expected);
  }
});

test("a direct deletion retiring a thread drops a link its reply's markers leave empty", () => {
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
              { type: "commentRangeStart", id: 2 },
              run("ab"),
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
              {
                type: "hyperlink",
                rId: "rId9",
                href: "https://example.org",
                children: [
                  { type: "commentRangeEnd", id: 2 },
                  { type: "commentReference", id: 2 },
                ],
              },
              run("z"),
            ],
          },
        ],
        comments: [
          { id: 1, author: "A", anchorKind: "range", content: [] },
          { id: 2, author: "B", anchorKind: "range", parentId: 1, content: [] },
        ],
      },
    },
  };
  const intent: EditorIntent = {
    type: "replaceText",
    from: at(2),
    to: at(6),
    text: "",
    retireCommentIds: [1, 2],
  };
  expect(replaced(document, intent, "direct")).toEqual({
    text: "pqz",
    comments: [],
  });
});

test("a direct deletion retiring a comment it holds part of removes the whole comment", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              run("bd"),
              { type: "commentRangeStart", id: 1 },
              run("acd"),
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
              run("bb"),
            ],
          },
        ],
        comments: [{ id: 1, author: "A", anchorKind: "range", content: [] }],
      },
    },
  };
  const intent: EditorIntent = {
    type: "replaceText",
    from: at(3),
    to: at(7),
    text: "",
    retireCommentIds: [1],
  };
  const expected = { text: "bdab", comments: [] };
  expect(replaced(document, intent, "accepted")).toEqual(expected);
  expect(replaced(document, intent, "direct")).toEqual(expected);
});

test("a replacement retiring a comment that held nothing removes its entry in both modes", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              { type: "commentRangeStart", id: 3 },
              { type: "commentRangeEnd", id: 3 },
              run("a"),
              run("a"),
              { type: "commentRangeStart", id: 1 },
              { type: "commentRangeStart", id: 2 },
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
              { type: "commentRangeEnd", id: 2 },
              run("a"),
            ],
          },
        ],
        comments: [1, 2, 3].map((id) => ({
          id,
          author: "A",
          anchorKind: "range" as const,
          content: [],
        })),
      },
    },
  };
  for (const text of ["", "X"]) {
    const intent: EditorIntent = {
      type: "replaceText",
      from: at(0),
      to: at(3),
      text,
      retireCommentIds: [1],
    };
    const expected = {
      text: `<commentRangeStart:3><commentRangeEnd:3><commentRangeStart:2><commentRangeEnd:2>${text}a`,
      comments: [2, 3],
    };
    expect(replaced(document, intent, "accepted")).toEqual(expected);
    expect(replaced(document, intent, "direct")).toEqual(expected);
  }
});

test("a replacement naming a comment whose reference mark it does not take refuses in both modes", () => {
  const paragraphOf = (content: ParagraphContent[]): Document => ({
    package: {
      document: {
        content: [{ type: "paragraph", paraId: PARA_ID, content }],
        comments: [1, 2].map((id) => ({
          id,
          author: "A",
          anchorKind: "range" as const,
          content: [],
        })),
      },
    },
  });
  const cases = [
    // No reference mark at all.
    {
      document: paragraphOf([
        run("ab"),
        { type: "commentRangeStart", id: 1 },
        run("cd"),
        { type: "commentRangeEnd", id: 1 },
        run("ef"),
      ]),
      from: 2,
      to: 4,
    },
    // The mark stands past the words the range takes.
    {
      document: paragraphOf([
        run("pq"),
        { type: "commentRangeStart", id: 1 },
        run("abc"),
        { type: "commentRangeEnd", id: 1 },
        { type: "commentReference", id: 1 },
      ]),
      from: 2,
      to: 5,
    },
    // A pending deletion holds the mark: neither edit nor accepting takes it.
    {
      document: paragraphOf([
        run("pq"),
        { type: "commentRangeStart", id: 1 },
        run("abc"),
        { type: "commentRangeEnd", id: 1 },
        {
          type: "deletion",
          info: { id: 300, author: "B", date: "2026-12-20T00:00:00Z" },
          content: [{ type: "commentReference", id: 1 }],
        },
      ]),
      from: 2,
      to: 6,
    },
  ];
  for (const { document, from, to } of cases)
    for (const mode of ["direct", "accepted"] as const)
      expect(
        replaced(
          document,
          {
            type: "replaceText",
            from: at(from),
            to: at(to),
            text: "x",
            retireCommentIds: [1],
          },
          mode,
        ),
      ).toEqual({ refused: "invalidOperation" });
});

test("a replacement retiring some of the comments it reaches keeps the markers of the others", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              run("a"),
              { type: "commentRangeStart", id: 1 },
              { type: "commentRangeStart", id: 2 },
              { type: "commentRangeStart", id: 3 },
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
              { type: "commentRangeEnd", id: 2 },
              { type: "commentReference", id: 2 },
              { type: "commentRangeEnd", id: 3 },
              { type: "commentReference", id: 3 },
            ],
          },
        ],
        comments: [1, 2, 3].map((id) => ({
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
    from: at(0),
    to: at(3),
    text: "",
    retireCommentIds: [1, 2],
  };
  const expected = {
    text: "<commentRangeStart:3><commentRangeEnd:3><commentReference:3>",
    comments: [3],
  };
  expect(replaced(document, intent, "direct")).toEqual(expected);
  expect(replaced(document, intent, "accepted")).toEqual(expected);
});

/** One paragraph holding `content`, and comment 1. */
const withComment = (content: ParagraphContent[]): Document => ({
  package: {
    document: {
      content: [{ type: "paragraph", paraId: PARA_ID, content }],
      comments: [{ id: 1, author: "A", anchorKind: "range", content: [] }],
    },
  },
});

test("a replacement retires a comment it names whose reference mark was added content, in both modes", () => {
  const document = withComment([
    { type: "commentRangeStart", id: 1 },
    run("keep"),
    { type: "commentRangeEnd", id: 1 },
    {
      type: "insertion",
      info: { id: 300, author: "B", date: "2026-12-20T00:00:00Z" },
      content: [run("abc"), { type: "commentReference", id: 1 }],
    },
  ]);
  for (const mode of ["direct", "accepted"] as const)
    expect(
      replaced(
        document,
        {
          type: "replaceText",
          from: at(4),
          to: at(8),
          text: "X",
          retireCommentIds: [1],
        },
        mode,
      ),
    ).toEqual({ text: "keepX", comments: [] });
});

test("rejecting an insertion takes back the reference mark it added without the comment", () => {
  const document = withComment([
    { type: "commentRangeStart", id: 1 },
    run("keep"),
    { type: "commentRangeEnd", id: 1 },
    {
      type: "insertion",
      info: { id: 300, author: "B", date: "2026-12-20T00:00:00Z" },
      content: [
        {
          type: "simpleField",
          instruction: " REF target ",
          fieldType: "REF",
          content: [run("f"), { type: "commentReference", id: 1 }],
        },
      ],
    },
  ]);
  const rejected = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [300],
    decision: REVISION_DECISIONS.REJECT,
  }).unwrap().document;
  expect(anchoredText(rejected)).toBe(
    "<commentRangeStart:1>keep<commentRangeEnd:1>",
  );
  expect(
    (rejected.package.document.comments ?? []).map(({ id }) => id),
  ).toEqual([1]);
});

test("accepting a row deletion retires the comment whose reference an insertion in the row held", () => {
  const INFO = { author: "B", date: "2026-12-20T00:00:00Z" };
  const row = (paraId: string, content: ParagraphContent[]) => ({
    type: "tableRow" as const,
    cells: [
      {
        type: "tableCell" as const,
        content: [{ type: "paragraph" as const, paraId, content }],
      },
    ],
  });
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              { type: "commentRangeStart", id: 1 },
              run("keep"),
              { type: "commentRangeEnd", id: 1 },
            ],
          },
          {
            type: "table",
            rows: [
              row("00000002", [run("stays")]),
              {
                ...row("00000003", [
                  {
                    type: "insertion",
                    info: { id: 61, ...INFO },
                    content: [run("x"), { type: "commentReference", id: 1 }],
                  },
                ]),
                structuralChange: {
                  type: "tableRowDeletion",
                  info: { id: 60, ...INFO },
                },
              },
            ],
          },
        ],
        comments: [{ id: 1, author: "A", anchorKind: "range", content: [] }],
      },
    },
  };
  const accepted = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [60],
    decision: REVISION_DECISIONS.ACCEPT,
  }).unwrap().document;
  expect(anchoredText(accepted)).toBe("keep\nstays");
  expect(accepted.package.document.comments ?? []).toEqual([]);
});

test("a replacement taking a comment's reference mark in a field result retires the comment, named or not", () => {
  const content: ParagraphContent[] = [
    { type: "commentRangeStart", id: 1 },
    run("keep"),
    { type: "commentRangeEnd", id: 1 },
    {
      type: "simpleField",
      instruction: " REF target ",
      fieldType: "REF",
      content: [run("f"), { type: "commentReference", id: 1 }],
    },
    run("z"),
  ];
  const document = withComment(content);
  const end = paragraphLength({ type: "paragraph", paraId: PARA_ID, content });
  for (const retire of [{}, { retireCommentIds: [1] }])
    for (const mode of ["direct", "accepted"] as const)
      expect(
        replaced(
          document,
          {
            type: "replaceText",
            from: at(4),
            to: at(end),
            text: "X",
            ...retire,
          },
          mode,
        ),
      ).toEqual({ text: "keepX", comments: [] });
});

test("a replacement naming a comment refuses for its range when the range does not resolve, and a reversed one takes no mark", () => {
  const document = withComment([
    { type: "commentRangeStart", id: 1 },
    run("keep"),
    { type: "commentRangeEnd", id: 1 },
    { type: "commentReference", id: 1 },
  ]);
  const naming = (from: TextPosition, to: TextPosition): EditorIntent => ({
    type: "replaceText",
    from,
    to,
    text: "X",
    retireCommentIds: [1],
  });
  for (const mode of ["direct", "accepted"] as const) {
    expect(
      replaced(
        document,
        naming({ ...at(0), blockId: "0000FFFF" }, at(5)),
        mode,
      ),
    ).toEqual({ refused: "blockNotFound" });
    expect(replaced(document, naming(at(5), at(0)), mode)).toEqual({
      refused: "invalidOperation",
    });
  }
});

test("a tracked replacement taking back its own insertion still marks the retired comment's anchors past it", () => {
  const document = withComment([
    {
      type: "insertion",
      info: { id: 300, author: "A", date: "2026-12-20T00:00:00Z" },
      content: [run("abc")],
    },
    { type: "commentRangeStart", id: 1 },
    run("def"),
    { type: "commentReference", id: 1 },
    run("ghi"),
    { type: "commentRangeEnd", id: 1 },
    run("jkl"),
  ]);
  const intent: EditorIntent = {
    type: "replaceText",
    from: at(0),
    to: at(7),
    text: "X",
    retireCommentIds: [1],
  };
  for (const mode of ["direct", "accepted"] as const)
    expect(replaced(document, intent, mode)).toEqual({
      text: "Xghijkl",
      comments: [],
    });
});

test("accepting a row deletion retires the comment whose reference an insertion in the row's footnote held", () => {
  const INFO = { author: "B", date: "2026-12-20T00:00:00Z" };
  const row = (paraId: string, content: ParagraphContent[]) => ({
    type: "tableRow" as const,
    cells: [
      {
        type: "tableCell" as const,
        content: [{ type: "paragraph" as const, paraId, content }],
      },
    ],
  });
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA_ID,
            content: [
              { type: "commentRangeStart", id: 1 },
              run("keep"),
              { type: "commentRangeEnd", id: 1 },
            ],
          },
          {
            type: "table",
            rows: [
              row("00000002", [run("stays")]),
              {
                ...row("00000003", [
                  {
                    type: "run",
                    content: [{ type: "footnoteRef", id: 5 }],
                  },
                ]),
                structuralChange: {
                  type: "tableRowDeletion",
                  info: { id: 60, ...INFO },
                },
              },
            ],
          },
        ],
        comments: [{ id: 1, author: "A", anchorKind: "range", content: [] }],
      },
      footnotes: [
        {
          type: "footnote",
          id: 5,
          content: [
            {
              type: "paragraph",
              paraId: "00000004",
              content: [
                {
                  type: "insertion",
                  info: { id: 61, ...INFO },
                  content: [run("x"), { type: "commentReference", id: 1 }],
                },
              ],
            },
          ],
        },
      ],
    },
  };
  const accepted = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [60],
    decision: REVISION_DECISIONS.ACCEPT,
  }).unwrap().document;
  expect(accepted.package.footnotes ?? []).toEqual([]);
  expect(anchoredText(accepted)).toBe("keep\nstays");
  expect(accepted.package.document.comments ?? []).toEqual([]);
});
