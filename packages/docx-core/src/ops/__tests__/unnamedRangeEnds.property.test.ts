/**
 * A range end that names no gap stands where `ZERO_WIDTH_DEFAULTS` says: a
 * start after every zero-width leaf at its offset, an end before them all.
 * Each check an intent makes about the range reads that same gap, so naming
 * the default gap compiles to the same operations as leaving it unnamed.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  Document,
  InlineSdt,
  Paragraph,
  ParagraphContent,
  Run,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { storyParagraphs } from "../blocks";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  type EditorIntent,
} from "../editorIntent";
import { gapOf, ZERO_WIDTH_DEFAULTS } from "../gaps";
import {
  type InlineNode,
  isCommentAnchor,
  leafSpans,
  textsIn,
  zeroWidthLeavesAt,
} from "../leaves";
import { paragraphLength } from "../offsets";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import { isRemovedRevisionNode } from "../review";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type TextPosition,
} from "../types";
import { documentArbitrary } from "./documentArbitraries";

const DATE = "2026-12-19T00:00:00Z";

type Mode = "direct" | "suggesting";

const compiled = (document: Document, intent: EditorIntent, mode: Mode) => {
  const allocation = allocateEditorIntentIds(document, intent).unwrap();
  const result = compileEditorIntent(document, {
    intent,
    mode:
      mode === "suggesting"
        ? {
            type: "suggesting",
            revision: { id: allocation.revisionId, author: "A", date: DATE },
            newIds: allocation.newIds,
          }
        : { type: "editing", newIds: allocation.newIds },
  });
  return result.isOk()
    ? { ops: result.value.ops, selection: result.value.selection }
    : { refused: result.error.reason };
};

type RangeIntent = "replaceText" | "splitParagraph";

const intentOf = (
  kind: RangeIntent,
  from: TextPosition,
  to: TextPosition,
  retire: readonly number[],
): EditorIntent =>
  kind === "replaceText"
    ? { type: "replaceText", from, to, text: "x", retireCommentIds: retire }
    : { type: "splitParagraph", at: from, to, newBlockId: "7FFFFFFA" };

/** The same document with every inline content control showing its prompt. */
const prompting = (document: Document): Document =>
  JSON.parse(JSON.stringify(document), (key, value: unknown) =>
    key === "properties" &&
    typeof value === "object" &&
    value !== null &&
    "sdtType" in value
      ? { ...value, showingPlaceholder: true }
      : value,
  );

const expectNamedDefault = ({
  document,
  paragraph,
  kind,
  from,
  to,
  mode,
}: {
  document: Document;
  paragraph: Paragraph;
  kind: RangeIntent;
  from: number;
  to: number;
  mode: Mode;
}) => {
  const blockId = paragraph.paraId ?? "";
  const position = (offset: number): TextPosition => ({
    story: OP_STORIES.MAIN,
    blockId,
    offset,
  });
  const retire = [
    ...new Set(
      leafSpans(paragraph.content).flatMap(({ node }) =>
        isCommentAnchor(node) ? [node.id] : [],
      ),
    ),
  ];
  const named = intentOf(
    kind,
    {
      ...position(from),
      ...gapOf(
        paragraph.content,
        { offset: from },
        ZERO_WIDTH_DEFAULTS.AFTER_ALL,
      ),
    },
    { ...position(to), zeroWidthBefore: 0 },
    retire,
  );
  const unnamed = intentOf(kind, position(from), position(to), retire);
  expect(compiled(document, unnamed, mode)).toEqual(
    compiled(document, named, mode),
  );
};

test(
  "an unnamed range end compiles as the gap it defaults to",
  async () => {
    await assertProperty(
      fc.property(
        documentArbitrary,
        fc.boolean(),
        fc.nat(),
        fc.nat(),
        fc.nat(),
        fc.constantFrom("replaceText" as const, "splitParagraph" as const),
        fc.constantFrom("direct" as const, "suggesting" as const),
        (generated, prompts, which, start, end, kind, mode) => {
          const document = prompts ? prompting(generated) : generated;
          const paragraphs = storyParagraphs(document.package.document);
          const paragraph = paragraphs.at(which % paragraphs.length)?.paragraph;
          if (paragraph === undefined) return;
          const length = paragraphLength(paragraph);
          // Starts where zero-width leaves stand, the case the default decides.
          const edged = Array.from(
            { length: length + 1 },
            (_, offset) => offset,
          ).filter(
            (offset) => zeroWidthLeavesAt(paragraph.content, offset).length > 0,
          );
          const from =
            edged.at(start % (edged.length + 1)) ?? start % (length + 1);
          const to = from + (end % (length - from + 1));
          if (from === to) return;
          expectNamedDefault({ document, paragraph, kind, from, to, mode });
        },
      ),
      {
        id: "an unnamed range end compiles as the gap it defaults to",
        numRuns: 300,
      },
    );
  },
  propertyTestTimeout(60_000),
);

const PARA_ID = "00000001";

const at = (offset: number, zeroWidthBefore?: number): TextPosition => ({
  story: OP_STORIES.MAIN,
  blockId: PARA_ID,
  offset,
  ...(zeroWidthBefore === undefined ? {} : { zeroWidthBefore }),
});

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const documentOf = (content: ParagraphContent[]): Document => ({
  package: {
    document: {
      content: [
        { type: "paragraph", paraId: PARA_ID, content },
        { type: "paragraph", paraId: "00000002", content: [] },
      ],
      comments: [{ id: 1, author: "A", anchorKind: "range", content: [] }],
    },
  },
});

for (const mode of ["direct", "suggesting"] as const)
  test(`a replacement retiring a comment whose start stands at its unnamed start retires it as the named start does, ${mode}`, () => {
    const document = documentOf([
      run("pq"),
      { type: "commentRangeStart", id: 1 },
      run("abc"),
      { type: "commentRangeEnd", id: 1 },
      { type: "commentReference", id: 1 },
      run("z"),
    ]);
    // The range takes the reference mark, as a replacement naming the
    // comment must (`commentsKeepingReferences`).
    const replace = (from: TextPosition): EditorIntent => ({
      type: "replaceText",
      from,
      to: at(6),
      text: "x",
      retireCommentIds: [1],
    });
    const named = compiled(document, replace(at(2, 1)), mode);
    expect(named).not.toHaveProperty("refused");
    expect(compiled(document, replace(at(2)), mode)).toEqual(named);
  });

for (const mode of ["direct", "suggesting"] as const)
  test(`a paragraph break over a prompt opening with a zero-width leaf reads its unnamed start as the named one, past that leaf, ${mode}`, () => {
    const prompt: InlineSdt = {
      type: "inlineSdt",
      properties: {
        sdtType: "richText",
        id: 1,
        tag: "clause",
        showingPlaceholder: true,
      },
      // A gap before the bookmark opening as the control closes is inside it.
      content: [
        { type: "run", content: [{ type: "renderedPageBreak" }] },
        run("abc"),
        { type: "bookmarkStart", id: 9, name: "_Ref9" },
      ],
    };
    const document = documentOf([
      run("p"),
      prompt,
      run("q"),
      { type: "bookmarkEnd", id: 9 },
    ]);
    const split = (from: TextPosition): EditorIntent => ({
      type: "splitParagraph",
      at: from,
      to: at(4, 0),
      newBlockId: "0000000A",
    });
    const unnamed = compiled(document, split(at(1)), mode);
    expect(unnamed).toEqual(compiled(document, split(at(1, 1)), mode));
    expect(unnamed).toEqual({
      refused: DOCUMENT_OP_REFUSAL_REASONS.INSIDE_INLINE_CONTROL,
    });
  });

for (const mode of ["direct", "suggesting"] as const)
  test(`a paragraph break over a control's last words, to an unnamed end before a range end, splits past the control where the range end takes it, ${mode}`, () => {
    const control: InlineSdt = {
      type: "inlineSdt",
      properties: { sdtType: "richText", id: 42 },
      content: [
        { type: "commentRangeStart", id: 1 },
        run("ab"),
        { type: "commentRangeEnd", id: 1 },
      ],
    };
    const document = documentOf([control, run("z")]);
    const split = (to: TextPosition): EditorIntent => ({
      type: "splitParagraph",
      at: at(1),
      to,
      newBlockId: "0000000A",
    });
    const unnamed = compiled(document, split(at(2)), mode);
    expect(unnamed).not.toHaveProperty("refused");
    expect(unnamed).toEqual(compiled(document, split(at(2, 1)), mode));
    if (mode === "direct" && "ops" in unnamed)
      expect(
        applyDocumentOps(document, unnamed.ops)
          .unwrap()
          .document.package.document.content.slice(0, 2),
      ).toEqual([
        {
          type: "paragraph",
          paraId: "0000000A",
          content: [
            {
              type: "inlineSdt",
              properties: control.properties,
              content: [
                { type: "commentRangeStart", id: 1 },
                run("a"),
                { type: "commentRangeEnd", id: 1 },
              ],
            },
          ],
        },
        { type: "paragraph", paraId: PARA_ID, content: [run("z")] },
      ]);
  });

test("a paragraph break over a whole prompt and part of another sharing its properties refuses inside the other, suggesting", () => {
  const properties = { sdtType: "richText", showingPlaceholder: true } as const;
  const document = documentOf([
    { type: "inlineSdt", properties, content: [run("ab")] },
    run(" "),
    { type: "inlineSdt", properties, content: [run("cd")] },
  ]);
  expect(
    compiled(
      document,
      {
        type: "splitParagraph",
        at: at(0),
        to: at(4),
        newBlockId: "0000000A",
      },
      "suggesting",
    ),
  ).toEqual({ refused: DOCUMENT_OP_REFUSAL_REASONS.INSIDE_INLINE_CONTROL });
});

for (const mode of ["direct", "suggesting"] as const)
  test(`a paragraph break over a caret a named end puts inside a control refuses, ${mode}`, () => {
    const document = documentOf([
      {
        type: "inlineSdt",
        properties: { sdtType: "richText", id: 42 },
        content: [
          { type: "commentRangeStart", id: 1 },
          run("a"),
          { type: "commentRangeEnd", id: 1 },
        ],
      },
      run("b"),
    ]);
    expect(
      compiled(
        document,
        {
          type: "splitParagraph",
          at: at(1),
          to: at(1, 0),
          newBlockId: "0000000A",
        },
        mode,
      ),
    ).toEqual({ refused: DOCUMENT_OP_REFUSAL_REASONS.INSIDE_INLINE_CONTROL });
  });

for (const mode of ["direct", "suggesting"] as const)
  test(`an intent whose ends name two stories refuses as a range across them, ${mode}`, () => {
    const document = documentOf([run("ab")]);
    const elsewhere: TextPosition = {
      ...at(1),
      story: { kind: "footnote", id: 99 },
    };
    const intents: EditorIntent[] = [
      {
        type: "splitParagraph",
        at: at(1),
        to: elsewhere,
        newBlockId: "0000000A",
      },
      { type: "replaceText", from: at(1), to: elsewhere, text: "x" },
      { type: "replaceText", from: at(0), to: elsewhere, text: "" },
    ];
    for (const intent of intents)
      expect(compiled(document, intent, mode)).toEqual({
        refused: DOCUMENT_OP_REFUSAL_REASONS.CROSS_BLOCK_RANGE,
      });
  });

for (const mode of ["direct", "suggesting"] as const)
  test(`a paragraph break over a whole prompt holding a comment reference and closing a bookmark replaces the prompt, ${mode}`, () => {
    const document = documentOf([
      { type: "bookmarkStart", id: 3, name: "_Ref3" },
      run("a"),
      {
        type: "inlineSdt",
        properties: { sdtType: "richText", id: 7, showingPlaceholder: true },
        content: [
          { type: "commentReference", id: 1 },
          run("Enter"),
          { type: "bookmarkEnd", id: 3 },
        ],
      },
      run("b"),
    ]);
    expect(
      compiled(
        document,
        {
          type: "splitParagraph",
          at: at(1),
          to: at(7),
          newBlockId: "0000000A",
        },
        mode,
      ),
    ).not.toHaveProperty("refused");
  });

for (const mode of ["direct", "suggesting"] as const)
  test(`text replacing a whole paragraph from its unnamed start replaces it as from the named start, ${mode}`, () => {
    const document = documentOf([
      { type: "commentRangeStart", id: 1 },
      run("abc"),
      { type: "commentRangeEnd", id: 1 },
    ]);
    const replace = (from: TextPosition): EditorIntent => ({
      type: "replaceText",
      from,
      to: at(3),
      text: "xy",
    });
    expect(compiled(document, replace(at(0)), mode)).toEqual(
      compiled(document, replace(at(0, 1)), mode),
    );
  });

for (const mode of ["direct", "suggesting"] as const)
  test(`a paragraph break over an empty unnamed range at a control's end goes where the caret stands, outside it, ${mode}`, () => {
    const control: InlineSdt = {
      type: "inlineSdt",
      properties: { sdtType: "richText", id: 1, tag: "clause" },
      content: [run("abc"), { type: "bookmarkStart", id: 9, name: "_Ref9" }],
    };
    const document = documentOf([
      control,
      run("q"),
      { type: "bookmarkEnd", id: 9 },
    ]);
    const split = compiled(
      document,
      { type: "splitParagraph", at: at(3), to: at(3), newBlockId: "0000000A" },
      mode,
    );
    expect(split).not.toHaveProperty("refused");
  });

for (const mode of ["direct", "suggesting"] as const)
  test(`text replacing a whole paragraph and retiring comments does not rewrite the paragraph, from an unnamed or a named start, ${mode}`, () => {
    const document = documentOf([
      { type: "commentRangeStart", id: 1 },
      run("a"),
      { type: "commentRangeEnd", id: 1 },
      run("bc"),
    ]);
    const replace = (from: TextPosition): EditorIntent => ({
      type: "replaceText",
      from,
      to: at(3),
      text: "xy",
      retireCommentIds: [1],
    });
    const unnamed = compiled(document, replace(at(0)), mode);
    expect(unnamed).toEqual(compiled(document, replace(at(0, 1)), mode));
    // Rewriting the paragraph would keep the comment's boundaries.
    expect(JSON.stringify(unnamed)).not.toContain(
      DOCUMENT_OP_TYPES.REPLACE_INLINE,
    );
  });

/**
 * What a whole-paragraph replacement keeps of a paragraph, in order: each
 * pending removed record's kind, id, author, date and words, and whether
 * those words are a link's, and each range boundary standing inside a link.
 */
const keptThroughReplacement = (content: readonly InlineNode[]): string[] =>
  leafSpans(content).flatMap(({ node, ancestors }) =>
    ancestors
      .flatMap((record) =>
        isRemovedRevisionNode(record)
          ? [
              JSON.stringify([
                record.type,
                record.info.id,
                record.info.author,
                record.info.date,
                ancestors.some(({ type }) => type === "hyperlink"),
                textsIn([node]).join(""),
              ]),
            ]
          : [],
      )
      .concat(
        ancestors.some(({ type }) => type === "hyperlink") &&
          (node.type === "bookmarkStart" || node.type === "bookmarkEnd")
          ? [`${node.type}:${String(node.id)}`]
          : [],
      ),
  );

const PIECES = [
  "run",
  "insertion",
  "deletion",
  "moveFrom",
  "moveTo",
  "formatted",
  "linkedBookmark",
  "deletedLink",
] as const;
const PIECE_AUTHORS = ["B", "C"] as const;
const PIECE_DATES = [DATE, "2026-11-02T08:30:00Z"] as const;

type BookmarkedPieceArgs = {
  text: string;
  piece: (typeof PIECES)[number];
  index: number;
  author: (typeof PIECE_AUTHORS)[number];
  date: (typeof PIECE_DATES)[number];
};

const bookmarkedPiece = ({
  text,
  piece,
  index,
  author,
  date,
}: BookmarkedPieceArgs): ParagraphContent => {
  const info = { id: 10 + index, author, date };
  switch (piece) {
    case "run":
      return run(text);
    case "insertion":
    case "deletion":
    case "moveFrom":
    case "moveTo":
      return { type: piece, info, content: [run(text)] };
    case "formatted":
      return {
        type: "run",
        content: [{ type: "text", text }],
        formatting: { bold: true },
        propertyChanges: [
          { type: "runPropertyChange", info, previousFormatting: {} },
        ],
      };
    case "linkedBookmark":
      return {
        type: "hyperlink",
        rId: "rId9",
        href: "https://example.org",
        children: [
          run(text),
          {
            type: "bookmarkStart",
            id: 10 + index,
            name: `_Ref${String(10 + index)}`,
          },
          run(text),
          { type: "bookmarkEnd", id: 10 + index },
        ],
      };
    case "deletedLink":
      return {
        type: "deletion",
        info,
        content: [
          {
            type: "hyperlink",
            rId: "rId9",
            href: "https://example.org",
            children: [run(text)],
          },
        ],
      };
    default:
      piece satisfies never;
      throw new TypeError(`Unknown piece ${String(piece)}`);
  }
};

/**
 * A paragraph opening with a bookmark, which an unnamed start stands after,
 * then runs: some in pending records of every kind, by either author and on
 * either date, some with a pending property change, some in a link holding
 * a bookmark, some a link pending deletion.
 */
const bookmarkedParagraphArbitrary = fc
  .array(
    fc.record({
      text: fc.stringMatching(/^[a-e]{1,3}$/u),
      piece: fc.constantFrom(...PIECES),
      author: fc.constantFrom(...PIECE_AUTHORS),
      date: fc.constantFrom(...PIECE_DATES),
    }),
    { minLength: 1, maxLength: 5 },
  )
  .map((pieces) => {
    const content: ParagraphContent[] = [
      { type: "bookmarkStart", id: 1, name: "_Ref1" },
    ];
    for (const [index, piece] of pieces.entries())
      content.push(bookmarkedPiece({ ...piece, index }));
    content.push({ type: "bookmarkEnd", id: 1 });
    return content;
  });

test(
  "text replacing a whole paragraph from an unnamed start keeps the pending deletions and nested boundaries it holds",
  async () => {
    await assertProperty(
      fc.property(bookmarkedParagraphArbitrary, (content) => {
        const document = documentOf(content);
        const paragraph = storyParagraphs(document.package.document).at(
          0,
        )?.paragraph;
        if (paragraph === undefined) return;
        const result = compiled(
          document,
          {
            type: "replaceText",
            from: at(0),
            to: at(paragraphLength(paragraph)),
            text: "x",
          },
          "direct",
        );
        if (!("ops" in result))
          throw new TypeError("The replacement was refused.");
        const applied = applyDocumentOps(document, result.ops);
        if (applied.isErr()) throw applied.error;
        const after =
          storyParagraphs(applied.value.document.package.document).at(0)
            ?.paragraph.content ?? [];
        expect(keptThroughReplacement(after)).toEqual(
          keptThroughReplacement(content),
        );
        expect(textsIn(after).join("")).toContain("x");
      }),
      {
        id: "text replacing a whole paragraph from an unnamed start keeps the pending deletions and nested boundaries it holds",
        numRuns: 200,
      },
    );
  },
  propertyTestTimeout(60_000),
);

/** The paragraph a direct replacement gives, or the accepted suggestion. */
const replacedParagraph = (
  document: Document,
  intent: EditorIntent,
  mode: "direct" | "accepted",
) => {
  const allocation = allocateEditorIntentIds(document, intent).unwrap();
  const result = compileEditorIntent(document, {
    intent,
    mode:
      mode === "accepted"
        ? {
            type: "suggesting",
            revision: { id: allocation.revisionId, author: "A", date: DATE },
            newIds: allocation.newIds,
          }
        : { type: "editing", newIds: allocation.newIds },
  });
  if (result.isErr()) throw result.error;
  const applied = applyDocumentOps(document, result.value.ops);
  if (applied.isErr()) throw applied.error;
  let current = applied.value.document;
  if (mode === "accepted" && applied.value.revisions.length > 0) {
    const accepted = applyDocumentOp(current, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: applied.value.revisions,
      decision: REVISION_DECISIONS.ACCEPT,
    });
    if (accepted.isErr()) throw accepted.error;
    current = accepted.value.document;
  }
  return storyParagraphs(current.package.document).at(0)?.paragraph.content;
};

const WORDS = ["run", "link", "wrappedLink"] as const;
const BOOKMARK_CLOSES = ["afterFirst", "end", "none"] as const;

const markedWord = (
  word: (typeof WORDS)[number],
  text: string,
): ParagraphContent => {
  switch (word) {
    case "run":
      return run(text);
    case "link":
      return {
        type: "hyperlink",
        rId: "rId9",
        href: "https://example.org",
        children: [run(text)],
      };
    case "wrappedLink":
      return {
        type: "hyperlink",
        rId: "rId9",
        href: "https://example.org",
        children: [
          {
            type: "inlineWrapper",
            kind: "smartTag",
            element: "date",
            content: [run(text)],
          },
        ],
      };
    default:
      word satisfies never;
      throw new TypeError(`Unknown word ${String(word)}`);
  }
};

/**
 * A paragraph opening with a bookmark, then words: runs, a link of runs or a
 * link holding a wrapper; the bookmark closes after the first word, at the
 * end, or in no paragraph here, and another may open and a comment reference
 * may stand at the end.
 */
const markedWordsArbitrary = fc
  .record({
    words: fc.array(fc.constantFrom(...WORDS), { minLength: 1, maxLength: 3 }),
    close: fc.constantFrom(...BOOKMARK_CLOSES),
    opens: fc.boolean(),
    referenced: fc.boolean(),
  })
  .map(({ words, close, opens, referenced }) => {
    const end: ParagraphContent = { type: "bookmarkEnd", id: 1 };
    const content: ParagraphContent[] = [
      { type: "bookmarkStart", id: 1, name: "_Ref1" },
    ];
    for (const [index, word] of words.entries()) {
      content.push(markedWord(word, "abc".slice(index, index + 1)));
      if (index === 0 && close === "afterFirst") content.push(end);
    }
    if (close === "end") content.push(end);
    if (opens) content.push({ type: "bookmarkStart", id: 2, name: "_Ref2" });
    if (referenced) content.push({ type: "commentReference", id: 1 });
    return content;
  });

test(
  "text replacing a whole paragraph from an unnamed start gives the accepted suggestion",
  async () => {
    await assertProperty(
      fc.property(markedWordsArbitrary, (content) => {
        const document = documentOf(content);
        const paragraph = storyParagraphs(document.package.document).at(
          0,
        )?.paragraph;
        if (paragraph === undefined) return;
        const intent: EditorIntent = {
          type: "replaceText",
          from: at(0),
          to: at(paragraphLength(paragraph)),
          text: "x",
        };
        expect(replacedParagraph(document, intent, "direct")).toEqual(
          replacedParagraph(document, intent, "accepted"),
        );
      }),
      {
        id: "text replacing a whole paragraph from an unnamed start gives the accepted suggestion",
        numRuns: 100,
      },
    );
  },
  propertyTestTimeout(60_000),
);

for (const from of [at(0), at(0, 1)])
  test(`text replacing a whole paragraph that opens with a bookmark keeps a pending deletion in it, from ${from.zeroWidthBefore === undefined ? "an unnamed" : "a named"} start`, () => {
    const deletion: ParagraphContent = {
      type: "deletion",
      info: { id: 9, author: "B", date: DATE },
      content: [run("old")],
    };
    const document = documentOf([
      { type: "bookmarkStart", id: 1, name: "_Ref1" },
      deletion,
      run("abc"),
      { type: "bookmarkEnd", id: 1 },
    ]);
    const result = compiled(
      document,
      { type: "replaceText", from, to: at(6), text: "x" },
      "direct",
    );
    if (!("ops" in result)) throw new TypeError("The replacement was refused.");
    const applied = applyDocumentOps(document, result.ops);
    if (applied.isErr()) throw applied.error;
    expect(
      storyParagraphs(applied.value.document.package.document).at(0)?.paragraph
        .content,
    ).toEqual([
      { type: "bookmarkStart", id: 1, name: "_Ref1" },
      deletion,
      run("x"),
      { type: "bookmarkEnd", id: 1 },
    ]);
  });

test("text replacing a whole paragraph that opens with a bookmark stays inside the control it is asked to", () => {
  const control: InlineSdt = {
    type: "inlineSdt",
    properties: { sdtType: "richText", id: 42, tag: "clause" },
    content: [run("abc")],
  };
  const document = documentOf([
    { type: "bookmarkStart", id: 1, name: "_Ref1" },
    control,
    { type: "bookmarkEnd", id: 1 },
  ]);
  const result = compiled(
    document,
    {
      type: "replaceText",
      from: at(0),
      to: at(3),
      text: "x",
      inside: { start: true, end: true },
    },
    "direct",
  );
  if (!("ops" in result)) throw new TypeError("The replacement was refused.");
  const applied = applyDocumentOps(document, result.ops);
  if (applied.isErr()) throw applied.error;
  expect(
    storyParagraphs(applied.value.document.package.document).at(0)?.paragraph
      .content,
  ).toEqual([
    { type: "bookmarkStart", id: 1, name: "_Ref1" },
    { ...control, content: [run("x")] },
    { type: "bookmarkEnd", id: 1 },
  ]);
});
