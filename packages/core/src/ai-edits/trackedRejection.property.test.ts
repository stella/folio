/**
 * A tracked rejection reverses the selected changes without losing either
 * reading: over generated documents holding one author's pending insertions,
 * deletions, formatting changes and paragraph marks, a second author rejects
 * a subset as tracked changes, and after a save and a reload
 *
 * (a) accepting everything equals rejecting the subset outright, then
 *     accepting everything;
 * (b) rejecting only the second author's changes equals accepting the subset
 *     on the original, the first author's other changes still pending;
 * (c) every package part other than the main document is unchanged;
 *
 * and the saved package passes the package and schema-attribute checks.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import { listDocxPackageIssues } from "@stll/docx-core";
import { ZipArchive } from "@stll/docx-core/zip";

import type { ArbitraryValue } from "../../../../test/arbitraryValue";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { textRun } from "../__tests__/operationBatchDocuments";
import { createDocx } from "../docx/rezip";
import type { Document, Paragraph, ParagraphContent } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const FIRST = "First Author";
const SECOND = "Second Author";
const DATE = "2026-01-02T03:04:05Z";

const SEGMENT_KINDS = ["plain", "insertion", "deletion", "bold"] as const;
type SegmentKind = (typeof SEGMENT_KINDS)[number];
const MARK_KINDS = ["none", "ins", "del"] as const;
const ALIGNMENTS = ["none", "center", "right"] as const;

const segmentArbitrary = fc.record({
  kind: fc.constantFrom(...SEGMENT_KINDS),
  text: fc.constantFrom("alpha ", "beta ", "Článek ", "日本 "),
});
const paragraphArbitrary = fc.record({
  segments: fc.array(segmentArbitrary, { minLength: 1, maxLength: 4 }),
  mark: fc.constantFrom(...MARK_KINDS),
  alignment: fc.constantFrom(...ALIGNMENTS),
});
const documentArbitrary = fc.record({
  paragraphs: fc.array(paragraphArbitrary, { minLength: 1, maxLength: 4 }),
  // One bit per change, in listing order: whether it is in the subset.
  subset: fc.array(fc.boolean(), { minLength: 32, maxLength: 32 }),
});
type GeneratedDocument = ArbitraryValue<typeof documentArbitrary>;

/**
 * Each generated revision is dated a second apart: two adjacent records of
 * one author and one date are one change, and a resolution merges them.
 */
const infoOf = (id: number) => ({
  id,
  author: FIRST,
  date: new Date(Date.UTC(2026, 0, 2, 3, 0, id)).toISOString(),
});

const segmentContent = (
  { kind, text }: { kind: SegmentKind; text: string },
  nextId: () => number,
): ParagraphContent => {
  const info = () => infoOf(nextId());
  switch (kind) {
    case "plain":
      return textRun(text);
    case "insertion":
      return { type: "insertion", info: info(), content: [textRun(text)] };
    case "deletion":
      return { type: "deletion", info: info(), content: [textRun(text)] };
    case "bold":
      return {
        type: "run",
        formatting: { bold: true },
        propertyChanges: [
          { type: "runPropertyChange", info: info(), previousFormatting: {} },
        ],
        content: [{ type: "text", text }],
      };
    default: {
      const unreachable: never = kind;
      return unreachable;
    }
  }
};

const buildDocx = ({ paragraphs }: GeneratedDocument): Promise<ArrayBuffer> => {
  let id = 100;
  const nextId = () => (id += 1);
  const content = paragraphs.map(
    ({ segments, mark, alignment }, index): Paragraph => {
      const paragraph: Paragraph = {
        type: "paragraph",
        paraId: (0x1000_0000 + index).toString(16).toUpperCase(),
        content: segments.map((segment) => segmentContent(segment, nextId)),
      };
      // The container's last paragraph carries no mark change.
      if (mark !== "none" && index < paragraphs.length - 1)
        paragraph.pPrMark = {
          kind: mark,
          info: infoOf(nextId()),
        };
      if (alignment !== "none") {
        paragraph.formatting = { alignment };
        paragraph.propertyChanges = [
          {
            type: "paragraphPropertyChange",
            info: infoOf(nextId()),
            previousFormatting: {},
          },
        ];
      }
      return paragraph;
    },
  );
  return createDocx({ package: { document: { content } } });
};

const open = (buffer: ArrayBuffer, author = SECOND) =>
  FolioDocxReviewer.fromBuffer(buffer, { author, session: "canonical" });

const runText = (content: readonly ParagraphContent[]): string[] =>
  content.flatMap((item) => {
    switch (item.type) {
      case "run":
        return item.content.flatMap((part) =>
          part.type === "text"
            ? [...part.text].map((char) =>
                item.formatting?.bold === true ? `*${char}` : char,
              )
            : [],
        );
      case "insertion":
      case "deletion":
        return runText(item.content).map((char) => `${item.type[0]}${char}`);
      default:
        return [];
    }
  });

/** What a reader sees: each paragraph's characters, bold, and alignment. */
const projection = (document: Document) =>
  document.package.document.content.flatMap((block) =>
    block.type === "paragraph"
      ? [
          {
            text: runText(block.content).join(""),
            alignment: block.formatting?.alignment ?? null,
          },
        ]
      : [],
  );

const pendingOf = (reviewer: FolioDocxReviewer) =>
  reviewer.getChanges().map(({ type, author, text }) => ({
    type,
    author,
    text,
  }));

/**
 * Every package entry but the main document, as bytes in hex, with the core
 * properties' modified stamp, which each save sets, left out.
 */
const otherParts = async (buffer: ArrayBuffer) => {
  const archive = await ZipArchive.read(buffer);
  const parts: [string, string][] = [];
  for (const entry of archive.entries()) {
    if (entry.path === "word/document.xml") continue;
    if (entry.path === "docProps/core.xml") {
      parts.push([
        entry.path,
        (await entry.text()).replace(
          /<dcterms:modified\b[^>]*>[^<]*<\/dcterms:modified>/u,
          "",
        ),
      ]);
      continue;
    }
    parts.push([entry.path, Buffer.from(await entry.bytes()).toString("hex")]);
  }
  return parts.toSorted(([left], [right]) => left.localeCompare(right));
};

/**
 * Resolve each of `ids` still listed: resolving a change can resolve a
 * related one with it, as the editor does.
 */
const resolveEach = (
  reviewer: FolioDocxReviewer,
  ids: readonly number[],
  resolve: (id: number) => boolean,
) => {
  for (const id of ids)
    if (reviewer.getChanges().some((change) => change.id === id))
      expect(resolve(id)).toBe(true);
};

const checkReversal = async (generated: GeneratedDocument) => {
  const source = await buildDocx(generated);
  const listed = (await open(source)).getChanges();
  const subset = listed
    .filter((_, index) => generated.subset[index] === true)
    .map(({ id }) => id);

  const counter = await open(source);
  resolveEach(counter, subset, (id) =>
    counter.rejectChange(id, { mode: "tracked", date: DATE }),
  );
  const saved = await counter.toBuffer();
  expect(await listDocxPackageIssues(saved)).toEqual([]);
  const reloaded = await open(saved);

  // (a) Accepting everything equals the outright rejection.
  const direct = await open(source);
  resolveEach(direct, subset, (id) => direct.rejectChange(id));
  expect(projection(reloaded.toResolvedDocument("accept"))).toEqual(
    projection(direct.toResolvedDocument("accept")),
  );

  // (b) Rejecting the second author's changes equals accepting the subset.
  const undone = await open(saved);
  resolveEach(
    undone,
    undone.getChanges({ author: SECOND }).map(({ id }) => id),
    (id) => undone.rejectChange(id),
  );
  const accepted = await open(source);
  resolveEach(accepted, subset, (id) => accepted.acceptChange(id));
  expect(pendingOf(undone)).toEqual(pendingOf(accepted));
  for (const view of ["accept", "reject"] as const)
    expect(projection(undone.toResolvedDocument(view))).toEqual(
      projection(accepted.toResolvedDocument(view)),
    );

  // Only the second author's reversals and the first author's other
  // changes are pending.
  expect(reloaded.getChanges({ author: FIRST }).map(({ id }) => id)).toEqual(
    listed.map(({ id }) => id).filter((id) => !subset.includes(id)),
  );

  // (c) The rest of the package is untouched.
  expect(await otherParts(saved)).toEqual(await otherParts(source));
};

test(
  "a tracked rejection keeps both readings across a save",
  async () => {
    await assertProperty(fc.asyncProperty(documentArbitrary, checkReversal), {
      id: "tracked rejection keeps both readings",
      numRuns: 40,
    });
  },
  propertyTestTimeout(120_000),
);
