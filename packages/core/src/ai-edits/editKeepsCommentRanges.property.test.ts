/**
 * No edit may leave a range with one half.
 *
 * A `commentRangeStart` without its end, or an end without its start, is
 * invalid OOXML and a comment that anchors nothing; a bookmark's two
 * boundaries owe the same. Which edit produces one is the variable, so the
 * property generates the document (1-5 comments, nested and overlapping,
 * spanning 1-5 paragraphs, plus bookmarks) and the edit (each operation kind,
 * each mode, any block) rather than pinning one arrangement in a fixture: the
 * defect this covers needed a range whose only start sat in the edited block,
 * which no example set had.
 *
 * A surviving comment must also keep what it is — id, author, text — and a
 * range still spanning every paragraph of its original span the edit left
 * standing. It disappears exactly when all of its commented text is gone: the
 * definition too, not only the markers.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import type { ArbitraryValue } from "../../../../test/arbitraryValue";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import {
  type ParagraphOffsets,
  scanParagraphs,
} from "../docx/selectiveXmlPatch";
import type {
  Comment,
  Document,
  Paragraph,
  ParagraphContent,
} from "../types/document";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIEditOperation } from "./types";

setDefaultTimeout(propertyTestTimeout(30_000));

const PARAGRAPH_COUNT = 5;
const AUTHORS = ["Dana Lindqvist", "Ravi Mehrotra", "Sofia Achebe"] as const;
const EDIT_MODES = ["direct", "tracked-changes"] as const;
const OPERATION_KINDS = [
  "replaceInBlock",
  "insertAfterBlock",
  "deleteBlock",
] as const;

const FOOTNOTE_ID = 2;

type GeneratedSpan = { first: number; last: number };
type GeneratedComment = GeneratedSpan & { author: string; text: string };
type GeneratedEdit = {
  kind: (typeof OPERATION_KINDS)[number];
  mode: (typeof EDIT_MODES)[number];
  blockIndex: number;
};
type GeneratedCase = {
  comments: readonly GeneratedComment[];
  bookmarks: readonly GeneratedSpan[];
  /** Paragraphs whose text is a hyperlink, and the one holding a note ref. */
  linkedParagraphs: readonly boolean[];
  noteRefParagraph: number | null;
  edit: GeneratedEdit;
};

const paragraphIndex = fc.nat({ max: PARAGRAPH_COUNT - 1 });

const spanArbitrary = fc
  .tuple(paragraphIndex, paragraphIndex)
  .map(([one, other]) => ({
    first: Math.min(one, other),
    last: Math.max(one, other),
  }));

const generatedCase = fc.record({
  comments: fc.array(
    fc.record({
      span: spanArbitrary,
      author: fc.constantFrom(...AUTHORS),
      text: fc.stringMatching(/^[A-Za-z]{1,12}$/u),
    }),
    { minLength: 1, maxLength: 5 },
  ),
  bookmarks: fc.array(spanArbitrary, { maxLength: 2 }),
  linkedParagraphs: fc.array(fc.boolean(), {
    minLength: PARAGRAPH_COUNT,
    maxLength: PARAGRAPH_COUNT,
  }),
  noteRefParagraph: fc.option(paragraphIndex, { nil: null }),
  edit: fc.record({
    kind: fc.constantFrom(...OPERATION_KINDS),
    mode: fc.constantFrom(...EDIT_MODES),
    blockIndex: paragraphIndex,
  }),
});

const toCase = ({
  comments,
  ...rest
}: ArbitraryValue<typeof generatedCase>): GeneratedCase => ({
  ...rest,
  comments: comments.map(({ span, author, text }) => ({
    ...span,
    author,
    text,
  })),
});

const PARA_ID_PREFIX = "2000000";
const paraId = (index: number): string => `${PARA_ID_PREFIX}${index}`;
const paragraphText = (index: number): string =>
  `Paragraph ${index} of the agreement.`;
// The replacement changes the terminal punctuation too, so the source
// paragraph has no surviving text when its whole range is replaced.
const REPLACEMENT_TEXT = "Superseded wording throughout!";
const linkTarget = (index: number): string =>
  `https://example.invalid/clause-${index}`;

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

const buildDocument = ({
  comments,
  bookmarks,
  linkedParagraphs,
  noteRefParagraph,
}: GeneratedCase): Document => {
  const content: Paragraph[] = [];
  for (let index = 0; index < PARAGRAPH_COUNT; index++) {
    const items: ParagraphContent[] = [];
    for (const [id, { first }] of comments.entries()) {
      if (first === index) {
        items.push({ type: "commentRangeStart", id });
      }
    }
    for (const [id, { first }] of bookmarks.entries()) {
      if (first === index) {
        items.push({ type: "bookmarkStart", id, name: `bookmark${id}` });
      }
    }
    items.push(
      linkedParagraphs[index]
        ? {
            type: "hyperlink",
            href: linkTarget(index),
            children: [
              {
                type: "run",
                content: [{ type: "text", text: paragraphText(index) }],
              },
            ],
          }
        : run(paragraphText(index)),
    );
    if (noteRefParagraph === index) {
      items.push({
        type: "run",
        content: [{ type: "footnoteRef", id: FOOTNOTE_ID }],
      });
    }
    for (const [id, { last }] of bookmarks.entries()) {
      if (last === index) {
        items.push({ type: "bookmarkEnd", id });
      }
    }
    for (const [id, { last }] of comments.entries()) {
      if (last === index) {
        items.push(
          { type: "commentRangeEnd", id },
          { type: "commentReference", id },
        );
      }
    }
    content.push({ type: "paragraph", paraId: paraId(index), content: items });
  }

  const authored: Comment[] = comments.map(({ author, text }, id) => ({
    id,
    author,
    initials: author.slice(0, 2).toUpperCase(),
    date: "2024-01-01T00:00:00Z",
    content: [{ type: "paragraph", content: [run(text)] }],
  }));

  return {
    package: {
      document: { comments: authored, content },
      ...(noteRefParagraph === null
        ? {}
        : {
            footnotes: [
              {
                type: "footnote" as const,
                id: FOOTNOTE_ID,
                content: [
                  { type: "paragraph" as const, content: [run("A note.")] },
                ],
              },
            ],
          }),
    },
  };
};

const operationFor = (
  { kind, blockIndex }: GeneratedEdit,
  blockId: string,
): FolioAIEditOperation => {
  switch (kind) {
    case "replaceInBlock":
      return {
        id: "edit",
        type: "replaceInBlock",
        blockId,
        find: paragraphText(blockIndex),
        replace: REPLACEMENT_TEXT,
      };
    case "insertAfterBlock":
      return {
        id: "edit",
        type: "insertAfterBlock",
        blockId,
        text: "An inserted paragraph.",
      };
    case "deleteBlock":
      return { id: "edit", type: "deleteBlock", blockId };
    default: {
      const unreachable: never = kind;
      throw new Error(`Unhandled operation kind: ${String(unreachable)}`);
    }
  }
};

type MarkerOccurrence = { id: number; index: number };

const markers = (xml: string, marker: string): MarkerOccurrence[] =>
  [...xml.matchAll(new RegExp(`<w:${marker}\\s[^>]*w:id="(\\d+)"`, "gu"))].map(
    (match) => ({
      id: Number(match[1]),
      index: match.index,
    }),
  );

/**
 * Every id present as one half of a range is present as the other, start
 * first. Returns each balanced id's outermost span in the XML.
 */
const assertBalancedRanges = (
  xml: string,
  prefix: string,
): Map<number, GeneratedSpan> => {
  const starts = markers(xml, `${prefix}Start`);
  const ends = markers(xml, `${prefix}End`);
  const spans = new Map<number, GeneratedSpan>();
  for (const id of new Set([...starts, ...ends].map((marker) => marker.id))) {
    const idStarts = starts
      .filter((marker) => marker.id === id)
      .map(({ index }) => index);
    const idEnds = ends
      .filter((marker) => marker.id === id)
      .map(({ index }) => index);
    expect({
      marker: prefix,
      id,
      opens: idStarts.length > 0,
      closes: idEnds.length > 0,
      opensFirst:
        (idStarts.at(0) ?? Number.POSITIVE_INFINITY) < (idEnds.at(-1) ?? -1),
    }).toEqual({
      marker: prefix,
      id,
      opens: true,
      closes: true,
      opensFirst: true,
    });
    // SAFETY: the assertion above fails the test when either half is missing.
    spans.set(id, { first: idStarts[0]!, last: idEnds.at(-1)! });
  }
  return spans;
};

const commentPlainText = (comment: Comment | undefined): string =>
  (comment?.content ?? [])
    .flatMap((block) => (block.type === "paragraph" ? block.content : []))
    .flatMap((item) => (item.type === "run" ? item.content : []))
    .map((item) => (item.type === "text" ? item.text : ""))
    .join("");

describe("an edit leaves every comment and bookmark range balanced and anchored", () => {
  test(
    "over generated documents and operations",
    async () => {
      await assertProperty(
        fc.property(generatedCase, async (raw) => {
          const generated = toCase(raw);
          const source = await createDocx(buildDocument(generated));
          for (const session of ["canonical"] as const) {
            const reviewer = await FolioDocxReviewer.fromBuffer(source, {
              author: "Editor",
              session,
            });
            const target =
              reviewer.snapshot().blocks[generated.edit.blockIndex];
            expect(target).toBeDefined();
            if (!target) {
              continue;
            }
            const operation = operationFor(generated.edit, target.id);
            const receipt = reviewer.applyOperations([operation], {
              snapshot: reviewer.snapshot(),
              undefinedReferences: "refuse",
              mode: generated.edit.mode,
            });

            expect(receipt.skipped).toEqual([]);
            expect(receipt.applied).toHaveLength(1);
            const saved = await reviewer.toBuffer();
            const zip = await ZipArchive.read(saved);
            const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
            const rels =
              (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "";

            const commentSpans = assertBalancedRanges(xml, "commentRange");
            assertBalancedRanges(xml, "bookmark");

            // Paragraph ids belong to the surviving boundary: deleting the last
            // block can transfer its id onto the preceding block. Follow source
            // content in document order instead of treating ids as provenance.
            const owners: (number | null)[] = Array.from(
              { length: PARAGRAPH_COUNT },
              (_, index) => index,
            );
            switch (generated.edit.kind) {
              case "deleteBlock":
                if (generated.edit.mode === "direct")
                  owners.splice(generated.edit.blockIndex, 1);
                break;
              case "insertAfterBlock":
                owners.splice(generated.edit.blockIndex + 1, 0, null);
                break;
              case "replaceInBlock":
                break;
              default: {
                const unhandled: never = generated.edit.kind;
                throw new Error(`Unhandled edit ${String(unhandled)}`);
              }
            }
            const paragraphs = scanParagraphs(xml);
            expect(paragraphs).toHaveLength(owners.length);
            const survivingParagraphs = new Map<number, ParagraphOffsets>();
            for (const [position, owner] of owners.entries()) {
              const offsets = paragraphs.at(position);
              expect(offsets).toBeDefined();
              if (offsets === undefined)
                throw new Error("Missing saved paragraph");
              const paragraph = xml.slice(offsets.start, offsets.end);
              const authoredText = [
                ...paragraph.matchAll(
                  /<w:(?:t|delText)(?:\s[^>]*)?>([^<]*)<\/w:(?:t|delText)>/gu,
                ),
              ]
                .map(([, text]) => text ?? "")
                .join("");
              let expectedText =
                owner === null
                  ? "An inserted paragraph."
                  : paragraphText(owner);
              if (
                generated.edit.kind === "replaceInBlock" &&
                owner === generated.edit.blockIndex
              )
                expectedText = REPLACEMENT_TEXT;
              expect(authoredText).toContain(expectedText);
              if (owner !== null) survivingParagraphs.set(owner, offsets);
            }

            // A link survives a replacement of the text it wrapped, and still
            // wraps it: the mark is non-inclusive like `comment`, and was lost the
            // same way.
            for (const [
              index,
              linked,
            ] of generated.linkedParagraphs.entries()) {
              const offsets = survivingParagraphs.get(index);
              if (!linked || !offsets) {
                continue;
              }
              const paragraph = xml.slice(offsets.start, offsets.end);
              const visible = [
                ...paragraph.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu),
              ]
                .map(([, part]) => part ?? "")
                .join("");
              const inside = [
                ...paragraph.matchAll(
                  /<w:hyperlink\b[^>]*>([\s\S]*?)<\/w:hyperlink>/gu,
                ),
              ]
                .map(([, part]) => part ?? "")
                .join("");
              const insideVisible = [
                ...inside.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu),
              ]
                .map(([, part]) => part ?? "")
                .join("");
              expect({
                index,
                target: rels.includes(linkTarget(index)),
                wrapsItsText: visible.length === 0 || insideVisible === visible,
              }).toEqual({ index, target: true, wrapsItsText: true });
            }

            // A note reference marks its own number, not prose, so it follows the
            // text it sat in rather than being carried onto a replacement — which
            // would serialize the replacement as a bare reference and lose it.
            if (generated.noteRefParagraph !== null) {
              const offsets = survivingParagraphs.get(
                generated.noteRefParagraph,
              );
              const replacedIt =
                generated.edit.kind === "replaceInBlock" &&
                generated.edit.blockIndex === generated.noteRefParagraph;
              if (offsets && replacedIt) {
                expect(xml.slice(offsets.start, offsets.end)).toContain(
                  REPLACEMENT_TEXT,
                );
              }
            }

            const reparsed = await parseDocx(saved, { preloadFonts: false });
            const authored = new Map(
              (reparsed.package.document.comments ?? []).map((entry) => [
                entry.id,
                entry,
              ]),
            );

            for (const [
              id,
              { author, text, first, last },
            ] of generated.comments.entries()) {
              const covered = Array.from(
                { length: last - first + 1 },
                (_, offset) => first + offset,
              )
                .map((index) => survivingParagraphs.get(index))
                .filter((offsets) => offsets !== undefined && offsets !== null);
              // Canonical retires a comment whose text is fully replaced. A
              // surviving note reference still gives the range content.
              const replacedCoveredParagraph =
                session === "canonical" &&
                generated.edit.kind === "replaceInBlock" &&
                generated.edit.mode === "direct" &&
                first === generated.edit.blockIndex &&
                last === generated.edit.blockIndex;
              const replacedWhole =
                replacedCoveredParagraph &&
                generated.noteRefParagraph !== first;
              if (covered.length === 0 || replacedWhole) {
                // Every character the comment covered is gone, and the comment
                // with it: no definition, no marker; its reference run went with
                // that content.
                expect({
                  id,
                  kept: authored.has(id),
                  anchored: commentSpans.has(id),
                }).toEqual({
                  id,
                  kept: false,
                  anchored: false,
                });
                continue;
              }

              expect({
                id,
                kept: authored.has(id),
                anchored: commentSpans.has(id),
              }).toEqual({
                id,
                kept: true,
                anchored: true,
              });
              expect(authored.get(id)?.author).toBe(author);
              expect(commentPlainText(authored.get(id))).toBe(text);

              // The range still reaches the surviving ends of its original span.
              const span = commentSpans.get(id);
              if (replacedCoveredParagraph) {
                const paragraph = covered.at(0);
                if (paragraph === undefined)
                  throw new Error("The edited paragraph must remain.");
                const reference = xml.indexOf(
                  "<w:footnoteReference",
                  paragraph.start,
                );
                expect(reference).toBeGreaterThan(span?.first ?? Infinity);
                expect(reference).toBeLessThan(span?.last ?? -1);
              }
              expect({
                id,
                opensInTime:
                  (span?.first ?? Number.POSITIVE_INFINITY) <
                  (covered.at(0)?.end ?? -1),
                closesInTime:
                  (span?.last ?? -1) >
                  (covered.at(-1)?.start ?? Number.POSITIVE_INFINITY),
              }).toEqual({ id, opensInTime: true, closesInTime: true });
            }
          }
        }),
        { numRuns: 40, id: "over generated documents and operations" },
      );
    },
    propertyTestTimeout(180_000),
  );
});
