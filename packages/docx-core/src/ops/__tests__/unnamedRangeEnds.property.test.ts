/**
 * A range end that names no gap stands where `ZERO_WIDTH_DEFAULTS` says: a
 * start after every zero-width leaf at its offset, an end before them all.
 * Each check an intent makes about the range reads that same gap, so naming
 * the default gap compiles to the same operations as leaving it unnamed.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  Document,
  InlineSdt,
  Paragraph,
  ParagraphContent,
} from "../../model/document";
import { storyParagraphs } from "../blocks";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  type EditorIntent,
} from "../editorIntent";
import { gapOf, ZERO_WIDTH_DEFAULTS } from "../gaps";
import { isCommentAnchor, leafSpans, zeroWidthLeavesAt } from "../leaves";
import { paragraphLength } from "../offsets";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import { DOCUMENT_OP_TYPES, OP_STORIES, type TextPosition } from "../types";
import { documentArbitrary } from "./documentArbitraries";

const DATE = "2026-12-19T00:00:00Z";

type Mode = "direct" | "suggesting";

const compiled = (document: Document, intent: EditorIntent, mode: Mode) => {
  const allocation = allocateEditorIntentIds(document, intent);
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

const run = (text: string): ParagraphContent => ({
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
    const replace = (from: TextPosition): EditorIntent => ({
      type: "replaceText",
      from,
      to: at(5),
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
