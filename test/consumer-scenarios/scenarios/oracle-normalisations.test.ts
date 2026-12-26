/**
 * Mutation probes for oracle normalisations (support/oracle-normalisations.ts):
 * each normalisation reads equivalent inputs the same, and every seeded
 * defect it must not hide still differs once normalised.
 */
import assert from "node:assert/strict";
import { test } from "node:test";

import { fromMarkdown } from "@stll/folio-core/markdown";

import {
  collectBaselineIds,
  normalizeDocumentForComparison,
} from "../support/document-comparison.ts";
import { openReviewer, packDocument } from "../support/documents.ts";
import { projectCommentIdentities } from "../support/identity.ts";
import {
  blockView,
  commentView,
  differences,
  nameStartedLists,
  partDifference,
  type Tolerance,
  tolerantDifferences,
  withoutHeldComments,
  withoutStatedFinalParagraph,
} from "../support/metamorphic.ts";
import { type Row, withoutMintedIds } from "../support/oracle.ts";
import { createParagraphIdentityRemapping } from "../support/paragraph-identity.ts";
import { settledText } from "../support/review.ts";

/** `defects` each still differ from `base` under `view`; `same` each read as it. */
const probe = <T>({
  view,
  base,
  same,
  defects,
}: {
  view: (value: T) => unknown;
  base: T;
  same: Readonly<Record<string, T>>;
  defects: Readonly<Record<string, T>>;
}): void => {
  for (const [name, value] of Object.entries(same))
    assert.deepEqual(
      differences(view(base), view(value)),
      [],
      `equivalent input "${name}" must read the same once normalised`,
    );
  for (const [name, value] of Object.entries(defects))
    assert.notDeepEqual(
      differences(view(base), view(value)),
      [],
      `seeded defect "${name}" must stay detectable once normalised`,
    );
};

const row = (fields: Partial<Row> & { id: string; text: string }): Row => ({
  kind: "paragraph",
  statedNumbering: { kind: "inherit" },
  ...fields,
});

test("blockView leaves ids out and keeps every compared field", () => {
  const base = row({
    id: "1A2B3C4D",
    text: "Payment terms",
    styleId: "Heading2",
    headingLevel: 2,
    displayLabel: "1.",
    listReference: { numId: 3, level: 0 },
  });
  probe({
    view: (value: Row) => blockView(value as never),
    base,
    same: { "another id": { ...base, id: "7E7E7E7E" } },
    defects: {
      text: { ...base, text: "Payment term" },
      kind: { ...base, kind: "listItem" },
      style: { ...base, styleId: "Heading3" },
      "heading level": { ...base, headingLevel: 3 },
      label: { ...base, displayLabel: "2." },
      "list level": { ...base, listReference: { numId: 3, level: 1 } },
      "stated numbering": {
        ...base,
        statedNumbering: { kind: "none" },
      },
    },
  });
  const cell = row({
    id: "00000001",
    text: "a",
    table: {
      tableIndex: 0,
      rowIndex: 0,
      cellIndex: 1,
      gridColumnIndex: 1,
      columnSpan: 1,
      rowSpan: 1,
    } as never,
  });
  const at = (
    change: Partial<{ cellIndex: number; rowSpan: number; columnSpan: number }>,
  ): Row => ({ ...cell, table: { ...cell.table, ...change } as never });
  probe({
    view: (value: Row) => blockView(value as never),
    base: cell,
    same: { "another id": { ...cell, id: "00000002" } },
    defects: {
      "another cell": at({ cellIndex: 0 }),
      "a row span": at({ rowSpan: 2 }),
      "a column span": at({ columnSpan: 2 }),
    },
  });
});

test("commentView leaves order out and keeps text, anchor and count", () => {
  const first = { text: "Check the date", anchor: "1 May" };
  const second = { text: "Name the party", anchor: "Supplier" };
  probe({
    view: commentView,
    base: [first, second],
    same: { reordered: [second, first] },
    defects: {
      text: [{ ...first, text: "Check the dates" }, second],
      anchor: [{ ...first, anchor: "1 Ma" }, second],
      dropped: [first],
      duplicated: [first, second, second],
    },
  });
});

test("withoutHeldComments leaves out only the held texts", () => {
  const held = new Set(["Held note"]);
  const view = (comments: string[]) =>
    withoutHeldComments({ comments }, held).comments;
  probe({
    view,
    base: ["Held note @ x", "Other @ y"],
    same: {
      "held comment moved": ["Held note @ elsewhere", "Other @ y"],
      "held comment gone": ["Other @ y"],
    },
    defects: {
      "another comment's anchor": ["Held note @ x", "Other @ z"],
      "another comment gone": ["Held note @ x"],
      "a text that only starts like the held one": [
        "Held note @ x",
        "Other @ y",
        "Held notes @ x",
      ],
    },
  });
});

test("nameStartedLists leaves minted list ids out and keeps list membership", () => {
  const pre = [
    row({ id: "P1", text: "kept", listReference: { numId: 1, level: 0 } }),
  ];
  const rows = (first: number, second: number, third: number, kept = 1) => [
    row({ id: "P1", text: "kept", listReference: { numId: kept, level: 0 } }),
    row({ id: "N1", text: "a", listReference: { numId: first, level: 0 } }),
    row({ id: "N2", text: "b", listReference: { numId: second, level: 0 } }),
    row({ id: "N3", text: "c", listReference: { numId: third, level: 0 } }),
  ];
  const view = (value: Row[]) =>
    nameStartedLists({
      rows: value,
      preRows: pre,
      paragraphIdentities: createParagraphIdentityRemapping(),
    }).map(({ text, listReference }) => ({ text, listReference }));
  probe({
    view,
    base: rows(7, 7, 8),
    same: { "other minted ids": rows(12, 12, 4) },
    defects: {
      "two items no longer share a list": rows(7, 9, 8),
      "a third item joins the list": rows(7, 7, 7),
      "a new item joins the document's own list": rows(1, 7, 8),
      "the document's own list is renumbered": rows(7, 7, 8, 5),
    },
  });
});

test("withoutStatedFinalParagraph allows exactly the stated paragraph", () => {
  const direct = [row({ id: "A", text: "Body" })];
  const view = (other: Row[]) =>
    withoutStatedFinalParagraph({
      directRows: direct,
      otherRows: other,
      finalId: "f1",
    }).rows.map(({ text }) => text);
  probe({
    view,
    base: direct,
    same: {
      "the stated paragraph, empty": [...direct, row({ id: "F1", text: "" })],
    },
    defects: {
      "the paragraph holds text": [
        ...direct,
        row({ id: "F1", text: "Leftover" }),
      ],
      "another paragraph": [...direct, row({ id: "F2", text: "" })],
      "two extra paragraphs": [
        ...direct,
        row({ id: "X", text: "" }),
        row({ id: "F1", text: "" }),
      ],
      "an extra table cell": [
        ...direct,
        row({ id: "F1", text: "", table: { tableIndex: 0 } as never }),
      ],
    },
  });
  assert.equal(
    withoutStatedFinalParagraph({
      directRows: direct,
      otherRows: [...direct, row({ id: "F1", text: "" })],
      finalId: undefined,
    }).allowed,
    false,
    "nothing is allowed when no final paragraph is stated",
  );
});

test("tolerantDifferences reconciles only what its tolerances strip", () => {
  type View = { text: string; author: string };
  const tolerance: Tolerance<View> = {
    name: { finding: "probe" as never, what: "author" },
    apply: (value) => ({ ...value, author: "" }),
  };
  const base = { text: "Agreed", author: "First" };
  const reconciled = tolerantDifferences(base, { ...base, author: "Second" }, [
    tolerance,
  ]);
  assert.deepEqual(reconciled.found, []);
  assert.deepEqual(reconciled.needed, ["probe: author"]);
  const plain = tolerantDifferences(base, { ...base }, [tolerance]);
  assert.deepEqual(plain, { found: [], needed: [] });
  const defect = tolerantDifferences(
    base,
    { text: "Agreed!", author: "Second" },
    [tolerance],
  );
  assert.notDeepEqual(defect.found, [], "a text defect stays detectable");
});

/** A stored (uncompressed) ZIP of `parts`, as packageParts reads it. */
const storedZip = (parts: Record<string, string>): Uint8Array => {
  const encoder = new TextEncoder();
  const locals: Uint8Array[] = [];
  const centrals: Uint8Array[] = [];
  let offset = 0;
  for (const [name, content] of Object.entries(parts)) {
    const nameBytes = encoder.encode(name);
    const data = encoder.encode(content);
    const local = new Uint8Array(30 + nameBytes.length + data.length);
    const lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04_03_4b_50, true);
    lv.setUint32(18, data.length, true);
    lv.setUint32(22, data.length, true);
    lv.setUint16(26, nameBytes.length, true);
    local.set(nameBytes, 30);
    local.set(data, 30 + nameBytes.length);
    const central = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(central.buffer);
    cv.setUint32(0, 0x02_01_4b_50, true);
    cv.setUint32(20, data.length, true);
    cv.setUint32(24, data.length, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint32(42, offset, true);
    central.set(nameBytes, 46);
    locals.push(local);
    centrals.push(central);
    offset += local.length;
  }
  const centralSize = centrals.reduce((total, part) => total + part.length, 0);
  const end = new Uint8Array(22);
  const ev = new DataView(end.buffer);
  ev.setUint32(0, 0x06_05_4b_50, true);
  ev.setUint16(8, centrals.length, true);
  ev.setUint16(10, centrals.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  const out = new Uint8Array(offset + centralSize + 22);
  let at = 0;
  for (const part of [...locals, ...centrals, end]) {
    out.set(part, at);
    at += part.length;
  }
  return out;
};

test("partDifference leaves docProps out and keeps every other part", () => {
  const base = {
    "word/document.xml": "<w:document>Body</w:document>",
    "word/_rels/document.xml.rels": "<Relationships/>",
    "docProps/core.xml": "<dcterms:modified>2026-01-01</dcterms:modified>",
  };
  const differs = (other: Record<string, string>) =>
    partDifference(storedZip(base), storedZip(other));
  assert.equal(differs(base), null);
  assert.equal(
    differs({
      ...base,
      "docProps/core.xml": "<dcterms:modified>2026-02-02</dcterms:modified>",
    }),
    null,
    "a save timestamp is not a difference",
  );
  for (const [name, other] of Object.entries({
    "the document part": {
      ...base,
      "word/document.xml": "<w:document>Bod</w:document>",
    },
    "a relationship part": {
      ...base,
      "word/_rels/document.xml.rels": "<Relationships><R/></Relationships>",
    },
    "a part gone": {
      "word/document.xml": base["word/document.xml"],
      "docProps/core.xml": base["docProps/core.xml"],
    },
    "a part added": { ...base, "word/comments.xml": "<w:comments/>" },
  }))
    assert.notEqual(differs(other), null, `${name} must stay detectable`);
});

test("withoutMintedIds leaves positional ids out and keeps authored ids, order and text", () => {
  const state = (
    blocks: { id: string; text: string; idStability?: string }[],
  ): string => JSON.stringify({ blocks, comments: 0 });
  const before = state([
    { id: "AAAA0001", text: "Authored" },
    { id: "m-1", text: "Minted", idStability: "positional" },
  ]);
  const view = (live: string) => withoutMintedIds(live, before);
  probe({
    view,
    base: before,
    same: {
      "a minted id written anew": state([
        { id: "AAAA0001", text: "Authored" },
        { id: "m-9", text: "Minted", idStability: "positional" },
      ]),
    },
    defects: {
      "an authored id changed": state([
        { id: "AAAA0002", text: "Authored" },
        { id: "m-1", text: "Minted", idStability: "positional" },
      ]),
      "a minted block's text": state([
        { id: "AAAA0001", text: "Authored" },
        { id: "m-1", text: "Minted!", idStability: "positional" },
      ]),
      "blocks swapped": state([
        { id: "m-1", text: "Minted", idStability: "positional" },
        { id: "AAAA0001", text: "Authored" },
      ]),
      "a block added": state([
        { id: "AAAA0001", text: "Authored" },
        { id: "m-1", text: "Minted", idStability: "positional" },
        { id: "m-2", text: "", idStability: "positional" },
      ]),
    },
  });
});

test("projectCommentIdentities maps aliased block ids only", () => {
  type Comment = { blockId: string | null; text: string };
  const base: Comment[] = [
    { blockId: "pos-1", text: "On a positional block" },
    { blockId: "AUTHORED", text: "On an authored block" },
    { blockId: null, text: "Detached" },
  ];
  const view = (comments: Comment[]) =>
    projectCommentIdentities(
      comments,
      new Map([
        ["pos-1", "\u0000position:0"],
        ["pos-2", "\u0000position:0"],
      ]),
    );
  probe({
    view,
    base,
    same: {
      "the positional block's id recomputed": [
        { blockId: "pos-2", text: "On a positional block" },
        base[1] as Comment,
        base[2] as Comment,
      ],
    },
    defects: {
      "an authored block id": [
        base[0] as Comment,
        { blockId: "OTHER", text: "On an authored block" },
        base[2] as Comment,
      ],
      "a comment moved onto the authored block": [
        { blockId: "AUTHORED", text: "On a positional block" },
        base[1] as Comment,
        base[2] as Comment,
      ],
      "a comment's text": [
        { blockId: "pos-1", text: "On a positional blok" },
        base[1] as Comment,
        base[2] as Comment,
      ],
    },
  });
});

test("settledText leaves empty blocks out and keeps kind, text and order", async () => {
  const read = async (markdown: string) =>
    settledText(await openReviewer(await packDocument(fromMarkdown(markdown))));
  const base = await read("# Terms\n\nFirst clause.\n\nSecond clause.");
  const reads = async (markdown: string) =>
    differences(base, await read(markdown));
  assert.deepEqual(base, [
    "heading: Terms",
    "paragraph: First clause.",
    "paragraph: Second clause.",
  ]);
  for (const [name, markdown] of Object.entries({
    text: "# Terms\n\nFirst clause!\n\nSecond clause.",
    kind: "Terms\n\nFirst clause.\n\nSecond clause.",
    order: "# Terms\n\nSecond clause.\n\nFirst clause.",
    "a block dropped": "# Terms\n\nFirst clause.",
  }))
    assert.notDeepEqual(
      await reads(markdown),
      [],
      `${name} must stay detectable`,
    );
});

test("normalizeDocumentForComparison leaves allocated ids and stamps out and keeps everything else", () => {
  const before = {
    content: [
      { type: "paragraph", paraId: "00000001", text: "Kept." },
      { type: "insertion", info: { id: 1, author: "A", date: "2026-01-01" } },
    ],
    numbering: [{ abstractNumId: 1, nsid: "AAAA" }],
  };
  const baseline = collectBaselineIds(before);
  type Choice = {
    paraId?: string;
    keptParaId?: string;
    revision?: number;
    date?: string;
    keptDate?: string;
    author?: string;
    comment?: string;
    numId?: number;
    otherNumId?: number;
    nsid?: string;
    keptNsid?: string;
    textId?: string;
    rsidR?: string;
    text?: string;
    bold?: boolean;
    picture?: number[];
    source?: string;
    moveSource?: string;
    originalBuffer?: ArrayBuffer;
    readerCaptures?: string;
  };
  const after = ({
    paraId = "0000000A",
    keptParaId = "00000001",
    revision = 7,
    date = "2026-02-01",
    keptDate = "2026-01-01",
    author = "A",
    comment = "3",
    numId = 5,
    otherNumId = numId,
    nsid = "BBBB",
    keptNsid = "AAAA",
    textId = "77777777",
    rsidR = "00AA",
    text = "New.",
    bold = false,
    picture = [1, 2, 3],
    source = "footer.png",
    moveSource = paraId,
    originalBuffer = new ArrayBuffer(1),
    readerCaptures = "one",
  }: Choice): unknown => ({
    originalBuffer,
    readerCaptures,
    content: [
      { type: "paragraph", paraId: keptParaId, text: "Kept." },
      { type: "insertion", info: { id: 1, author: "A", date: keptDate } },
      {
        type: "paragraph",
        paraId,
        textId,
        rsidR,
        text,
        formatting: { bold, numPr: { numId } },
        pPrMark: { kind: "ins", info: { id: revision, author, date } },
      },
      { type: "commentRangeStart", id: comment },
      { type: "paragraph", formatting: { numPr: { numId: otherNumId } } },
      { type: "picture", source, data: new Uint8Array(picture) },
      {
        source: moveSource,
        destination: "00000001",
        destinationMark: revision,
      },
    ],
    comments: [{ id: comment, author, date, text: "Note." }],
    numbering: [
      { abstractNumId: 1, nsid: keptNsid },
      { abstractNumId: 9, nsid },
    ],
  });

  probe<unknown>({
    view: (value) => normalizeDocumentForComparison(value, baseline),
    base: after({}),
    same: {
      "another new paragraph id": after({ paraId: "0000000B" }),
      "another new revision id": after({ revision: 12 }),
      "another date on what the calls wrote": after({ date: "2026-03-01" }),
      "another comment id": after({ comment: "8" }),
      "another id for the new list": after({ numId: 6 }),
      "another nsid on the new list": after({ nsid: "CCCC" }),
      "another text id": after({ textId: "11111111" }),
      "another rsid": after({ rsidR: "00BB" }),
      "other source bytes": after({ originalBuffer: new ArrayBuffer(2) }),
      "other reader captures": after({ readerCaptures: "two" }),
    },
    defects: {
      "other words": after({ text: "Other." }),
      "other run formatting": after({ bold: true }),
      "another author": after({ author: "B" }),
      "another id on a paragraph that stood before": after({
        keptParaId: "00000002",
      }),
      "another date on a change that stood before": after({
        keptDate: "2026-01-02",
      }),
      "another nsid on a list that stood before": after({ keptNsid: "DDDD" }),
      "a second list where there was one": after({ otherNumId: 6 }),
      "another picture of the same size": after({ picture: [1, 2, 4] }),
      "a move of another paragraph": after({ moveSource: "00000001" }),
      "another name under a key a move also uses": after({
        source: "header.png",
      }),
    },
  });
});
