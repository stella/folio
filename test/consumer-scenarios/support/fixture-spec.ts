/**
 * A fixture grammar: seeded document specs as plain JSON values, which
 * support/fixture-render.ts writes as WordprocessingML packages the way a
 * desktop editor would. A spec is data, so a flow file stores its fixture by
 * value (with a digest) and a shrinker can cut it like steps.
 *
 * The grammar covers what the synthetic Markdown fixtures cannot carry:
 * simple and complex fields (nested too), block, inline and cell content
 * controls, external and internal hyperlinks, bookmarks that span paragraphs
 * and table cells, inline images, default, first and even headers and
 * footers, several sections with their own page setup, tracked moves,
 * tables of random shape (column spans, vertical merges, nested tables,
 * ragged and tracked rows), comments with replies and revisions by several
 * authors stacked on one another.
 *
 * Every spec renders: the renderer repairs what a cut spec leaves dangling (a
 * bookmark or move missing its other end, a reply without its comment, a
 * cell without a paragraph). Imports nothing from folio.
 */

import { createHash } from "node:crypto";

import { createRandom, type Random } from "./random.ts";

export const GRAMMAR_FIXTURE = "grammar";

/** The authors and dates a spec's revisions and comments name, by index. */
export const SPEC_AUTHORS = ["Reviewer A", "Reviewer B", "Reviewer C"] as const;
export const SPEC_DATES = [
  "2026-01-05T10:00:00Z",
  "2026-02-11T09:30:00Z",
  "2026-03-20T16:45:00Z",
] as const;

export type Revision = { author: number; date: number };

export type FieldSpec = { instr: string; result: string };

export type Inline =
  | { t: "text"; text: string; bold?: true; italic?: true }
  /** A word between authored proofing-error markers. */
  | { t: "proofing"; text: string }
  /** An insertion; `deletedBy` is another author's deletion of it, stacked inside. */
  | { t: "ins"; rev: Revision; text: string; deletedBy?: Revision }
  | { t: "del"; rev: Revision; text: string }
  /** Bold recorded as a run property change. */
  | { t: "format"; rev: Revision; text: string }
  | { t: "simpleField"; field: FieldSpec }
  /**
   * A complex field; `nested` is a whole field inside its instruction, the
   * true text of an `IF` (support/fixture-render.ts).
   */
  | { t: "field"; field: FieldSpec; nested?: FieldSpec }
  | {
      t: "control";
      tag: string;
      lock?: "contentLocked" | "sdtLocked";
      content: Inline[];
    }
  | { t: "link"; url?: string; anchor?: string; text: string }
  | { t: "image"; media: number }
  /**
   * A text box of one paragraph, `id` as `ParagraphSpec.id`, in both
   * representations an editor writes. A stored spec only: none is drawn.
   */
  | { t: "textBox"; id: number; text: string }
  | { t: "bookmarkStart"; name: string }
  | { t: "bookmarkEnd"; name: string }
  | { t: "comment"; comment: number; content: Inline[] }
  | { t: "moveFrom"; name: string; rev: Revision; text: string }
  | { t: "moveTo"; name: string; rev: Revision; text: string };

export type ParagraphSpec = {
  k: "p";
  /** Unique within the spec; the paragraph's `w14:paraId` derives from it. */
  id: number;
  style?: "Heading1" | "Heading2";
  content: Inline[];
  /** The paragraph mark is tracked. */
  mark?: { kind: "ins" | "del"; rev: Revision };
  /** Alignment recorded as a paragraph property change. */
  pPrChange?: { rev: Revision; align: "center" | "right" | "both" };
};

export type CellSpec = {
  span?: number;
  vMerge?: "restart" | "continue";
  /** A content control around the cell. */
  control?: string;
  blocks: (ParagraphSpec | TableSpec)[];
};

export type RowSpec = {
  cells: CellSpec[];
  tracked?: { kind: "ins" | "del"; rev: Revision };
};

export type TableSpec = { k: "tbl"; rows: RowSpec[] };

export type ControlSpec = { k: "sdt"; tag: string; blocks: ParagraphSpec[] };

export type BlockSpec = ParagraphSpec | TableSpec | ControlSpec;

/** Header or footer stories a section references, by index into the spec's list. */
export type StoryRefs = { default?: number; first?: number; even?: number };

export type SectionSpec = {
  blocks: BlockSpec[];
  size: "A4" | "Letter";
  landscape?: true;
  titlePg?: true;
  columns?: number;
  headers?: StoryRefs;
  footers?: StoryRefs;
};

export type CommentSpec = {
  id: number;
  author: number;
  date: number;
  text: string;
  /** The comment this one replies to. */
  parent?: number;
  done?: true;
  /** The comment paragraph's id (as `ParagraphSpec.id`). */
  paraId: number;
};

export type FixtureSpec = {
  version: 1;
  sections: SectionSpec[];
  headers: ParagraphSpec[][];
  footers: ParagraphSpec[][];
  comments: CommentSpec[];
  /** How many image parts the package has. */
  media: number;
};

// ---------------------------------------------------------------------------
// Digest and parsing
// ---------------------------------------------------------------------------

const sortedJson = (value: unknown): string => {
  if (Array.isArray(value)) return `[${value.map(sortedJson).join(",")}]`;
  if (typeof value === "object" && value !== null)
    return `{${Object.keys(value)
      .sort()
      .filter((key) => (value as Record<string, unknown>)[key] !== undefined)
      .map(
        (key) =>
          `${JSON.stringify(key)}:${sortedJson((value as Record<string, unknown>)[key])}`,
      )
      .join(",")}}`;
  return JSON.stringify(value);
};

/** A spec's digest: what a flow file stores beside it, checked on read. */
export const fixtureSpecDigest = (spec: FixtureSpec): string =>
  createHash("sha256").update(sortedJson(spec)).digest("hex").slice(0, 16);

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

/** Read a stored spec; throws a TypeError naming what is wrong. */
export const parseFixtureSpec = (value: unknown): FixtureSpec => {
  if (
    !isRecord(value) ||
    value["version"] !== 1 ||
    !Array.isArray(value["sections"]) ||
    value["sections"].length === 0 ||
    !Array.isArray(value["headers"]) ||
    !Array.isArray(value["footers"]) ||
    !Array.isArray(value["comments"]) ||
    typeof value["media"] !== "number"
  )
    throw new TypeError(
      "fixture spec: expected version 1, sections, headers, footers, comments and media",
    );
  // A round trip through JSON: a spec is data, never a live object.
  return JSON.parse(JSON.stringify(value)) as FixtureSpec;
};

// ---------------------------------------------------------------------------
// Walking
// ---------------------------------------------------------------------------

/** Every paragraph of the body in document order, cells and controls included. */
export const bodyParagraphs = (spec: FixtureSpec): ParagraphSpec[] => {
  const found: ParagraphSpec[] = [];
  const visit = (block: BlockSpec): void => {
    if (block.k === "p") found.push(block);
    else if (block.k === "sdt") block.blocks.forEach(visit);
    else
      for (const row of block.rows)
        for (const cell of row.cells) cell.blocks.forEach(visit);
  };
  for (const section of spec.sections) section.blocks.forEach(visit);
  return found;
};

/** Every inline of `content`, the ones inside controls and comment anchors too. */
export const inlinesOf = (content: readonly Inline[]): Inline[] =>
  content.flatMap((inline) =>
    inline.t === "control" || inline.t === "comment"
      ? [inline, ...inlinesOf(inline.content)]
      : [inline],
  );

/** The features a spec holds, by name: what its coverage counts. */
export const fixtureSpecFeatures = (spec: FixtureSpec): string[] => {
  const found = new Set<string>();
  const authors = new Set<number>();
  const revision = (rev: Revision): void => {
    authors.add(rev.author);
  };
  const inline = (item: Inline): void => {
    switch (item.t) {
      case "text":
      case "proofing":
      case "image":
        if (item.t === "image") found.add("image");
        return;
      case "textBox":
        found.add("text-box");
        return;
      case "ins":
        found.add("tracked-insertion");
        revision(item.rev);
        if (item.deletedBy !== undefined) {
          found.add("stacked-revision");
          revision(item.deletedBy);
        }
        return;
      case "del":
        found.add("tracked-deletion");
        revision(item.rev);
        return;
      case "format":
        found.add("run-format-change");
        revision(item.rev);
        return;
      case "simpleField":
        found.add("simple-field");
        return;
      case "field":
        found.add("complex-field");
        if (item.nested !== undefined) found.add("nested-field");
        return;
      case "control":
        found.add("inline-control");
        return;
      case "link":
        found.add(item.url === undefined ? "internal-link" : "external-link");
        return;
      case "bookmarkStart":
      case "bookmarkEnd":
        found.add("bookmark");
        return;
      case "comment":
        found.add("comment");
        return;
      case "moveFrom":
      case "moveTo":
        found.add("move");
        revision(item.rev);
        return;
    }
  };
  const paragraph = (p: ParagraphSpec): void => {
    for (const item of inlinesOf(p.content)) inline(item);
    if (p.mark !== undefined) {
      found.add("paragraph-mark");
      revision(p.mark.rev);
    }
    if (p.pPrChange !== undefined) {
      found.add("paragraph-format-change");
      revision(p.pPrChange.rev);
    }
    if (p.style !== undefined) found.add("heading");
  };
  const table = (t: TableSpec, depth: number): void => {
    found.add(depth > 0 ? "nested-table" : "table");
    const widths = t.rows.map((row) =>
      row.cells.reduce((sum, cell) => sum + (cell.span ?? 1), 0),
    );
    if (new Set(widths).size > 1) found.add("ragged-row");
    for (const row of t.rows) {
      if (row.tracked !== undefined) {
        found.add("tracked-row");
        revision(row.tracked.rev);
      }
      for (const cell of row.cells) {
        if ((cell.span ?? 1) > 1) found.add("grid-span");
        if (cell.vMerge !== undefined) found.add("vertical-merge");
        if (cell.control !== undefined) found.add("cell-control");
        for (const block of cell.blocks)
          if (block.k === "p") paragraph(block);
          else table(block, depth + 1);
      }
    }
  };
  for (const section of spec.sections) {
    if (section.landscape === true) found.add("landscape");
    if ((section.columns ?? 1) > 1) found.add("columns");
    if (section.titlePg === true) found.add("title-page");
    for (const [kind, refs] of [
      ["header", section.headers],
      ["footer", section.footers],
    ] as const) {
      if (refs?.default !== undefined) found.add(kind);
      if (refs?.first !== undefined) found.add(`first-${kind}`);
      if (refs?.even !== undefined) found.add(`even-${kind}`);
    }
    for (const block of section.blocks) {
      if (block.k === "p") paragraph(block);
      else if (block.k === "sdt") {
        found.add("block-control");
        block.blocks.forEach(paragraph);
      } else table(block, 0);
    }
  }
  if (spec.sections.length > 1) found.add("sections");
  for (const story of [...spec.headers, ...spec.footers])
    for (const p of story)
      for (const item of inlinesOf(p.content)) inline(item);
  const commentIds = new Set(spec.comments.map(({ id }) => id));
  if (
    spec.comments.some(
      ({ parent }) => parent !== undefined && commentIds.has(parent),
    )
  )
    found.add("comment-reply");
  for (const comment of spec.comments) authors.add(comment.author);
  if (authors.size > 1) found.add("multi-author");
  // Bookmarks whose two ends sit in different paragraphs.
  const where = new Map<string, number[]>();
  bodyParagraphs(spec).forEach((p, index) => {
    for (const item of inlinesOf(p.content))
      if (item.t === "bookmarkStart" || item.t === "bookmarkEnd")
        where.set(item.name, [...(where.get(item.name) ?? []), index]);
  });
  if ([...where.values()].some((at) => new Set(at).size > 1))
    found.add("spanning-bookmark");
  return [...found].sort();
};

// ---------------------------------------------------------------------------
// Drawing
// ---------------------------------------------------------------------------

const WORDS = [
  "agreement",
  "supplier",
  "buyer",
  "delivery",
  "payment",
  "notice",
  "term",
  "warranty",
  "goods",
  "invoice",
  "party",
  "schedule",
];

const SIMPLE_FIELDS: readonly FieldSpec[] = [
  { instr: "PAGE", result: "1" },
  { instr: "NUMPAGES", result: "3" },
  { instr: "AUTHOR", result: "Reviewer A" },
  { instr: 'DATE \\@ "d MMMM yyyy"', result: "5 January 2026" },
];

const COMPLEX_FIELDS: readonly FieldSpec[] = [
  { instr: "MERGEFIELD Buyer", result: "«Buyer»" },
  { instr: "REF bm1 \\h", result: "the schedule" },
  { instr: "DOCPROPERTY Title", result: "Supply terms" },
  { instr: 'IF "a" = "a" "agreed" "open"', result: "agreed" },
];

type Draw = {
  random: Random;
  nextId: () => number;
  comments: CommentSpec[];
  moves: number;
  media: number;
};

const words = (random: Random, min = 1, max = 4): string =>
  Array.from({ length: min + random.int(max - min + 1) }, () =>
    random.pick(WORDS),
  ).join(" ");

const revision = (random: Random, not?: number): Revision => {
  let author = random.int(SPEC_AUTHORS.length);
  if (author === not) author = (author + 1) % SPEC_AUTHORS.length;
  return { author, date: random.int(SPEC_DATES.length) };
};

/** One inline piece; `plain` keeps to text and revisions (inside a control or a tracked row). */
const drawInline = (draw: Draw, plain: boolean): Inline => {
  const { random } = draw;
  const text = `${words(random)} `;
  const roll = random.int(plain ? 6 : 22);
  switch (roll) {
    case 0:
    case 1:
    case 2:
      return {
        t: "text",
        text,
        ...(random.chance(0.15) ? { bold: true as const } : {}),
        ...(random.chance(0.1) ? { italic: true as const } : {}),
      };
    case 3: {
      const rev = revision(random);
      return random.chance(0.4)
        ? { t: "ins", rev, text, deletedBy: revision(random, rev.author) }
        : { t: "ins", rev, text };
    }
    case 4:
      return { t: "del", rev: revision(random), text };
    case 5:
      return { t: "format", rev: revision(random), text };
    case 6:
    case 7:
      return { t: "simpleField", field: random.pick(SIMPLE_FIELDS) };
    case 8:
    case 9: {
      const field = random.pick(COMPLEX_FIELDS);
      return random.chance(0.35)
        ? {
            t: "field",
            field: { instr: 'IF "x" = "x"', result: field.result },
            nested: field,
          }
        : { t: "field", field };
    }
    case 10:
    case 11:
      return {
        t: "control",
        tag: `control${random.int(4)}`,
        ...(random.chance(0.15)
          ? {
              lock: random.pick(["contentLocked", "sdtLocked"] as const),
            }
          : {}),
        content: [
          { t: "text", text },
          ...(random.chance(0.3)
            ? [{ t: "simpleField" as const, field: random.pick(SIMPLE_FIELDS) }]
            : []),
        ],
      };
    case 12:
      return {
        t: "link",
        url: `https://example.com/${random.pick(WORDS)}`,
        text,
      };
    case 13:
      return { t: "link", anchor: `bm${1 + random.int(3)}`, text };
    case 14:
      draw.media = Math.max(draw.media, 1 + random.int(2));
      return { t: "image", media: random.int(draw.media) };
    case 15:
    case 16:
    case 17: {
      const comment: CommentSpec = {
        id: draw.comments.length,
        author: random.int(SPEC_AUTHORS.length),
        date: random.int(SPEC_DATES.length),
        text: `${words(random, 2, 5)}.`,
        paraId: draw.nextId(),
        ...(random.chance(0.2) ? { done: true as const } : {}),
      };
      draw.comments.push(comment);
      for (let reply = random.int(3); reply > 0; reply -= 1)
        draw.comments.push({
          id: draw.comments.length,
          author: random.int(SPEC_AUTHORS.length),
          date: random.int(SPEC_DATES.length),
          text: `${words(random, 2, 5)}.`,
          parent: comment.id,
          paraId: draw.nextId(),
        });
      return {
        t: "comment",
        comment: comment.id,
        content: [{ t: "text", text }],
      };
    }
    default:
      return { t: "text", text };
  }
};

const drawParagraph = (
  draw: Draw,
  { plain = false, last = false } = {},
): ParagraphSpec => {
  const { random } = draw;
  const content = Array.from({ length: 1 + random.int(4) }, () =>
    drawInline(draw, plain),
  );
  // A paragraph that starts with words reads as one.
  if (content[0]?.t !== "text")
    content.unshift({ t: "text", text: `${words(random)} ` });
  return {
    k: "p",
    id: draw.nextId(),
    ...(!plain && random.chance(0.12)
      ? { style: random.pick(["Heading1", "Heading2"] as const) }
      : {}),
    content,
    // The last paragraph of a container keeps its mark.
    ...(!last && random.chance(0.08)
      ? {
          mark: {
            kind: random.pick(["ins", "del"] as const),
            rev: revision(random),
          },
        }
      : {}),
    ...(!plain && random.chance(0.08)
      ? {
          pPrChange: {
            rev: revision(random),
            align: random.pick(["center", "right", "both"] as const),
          },
        }
      : {}),
  };
};

const plainParagraph = (draw: Draw): ParagraphSpec => ({
  k: "p",
  id: draw.nextId(),
  content: [{ t: "text", text: `${words(draw.random)} ` }],
});

const drawTable = (draw: Draw, depth: number): TableSpec => {
  const { random } = draw;
  const columns = 1 + random.int(depth > 0 ? 2 : 4);
  const rowCount = 1 + random.int(depth > 0 ? 2 : 4);
  const rows: RowSpec[] = [];
  /** Per row, the grid column each cell starts at. */
  const starts: number[][] = [];
  for (let r = 0; r < rowCount; r += 1) {
    const tracked =
      r > 0 && random.chance(0.15)
        ? { kind: random.pick(["ins", "del"] as const), rev: revision(random) }
        : undefined;
    const cells: CellSpec[] = [];
    const rowStarts: number[] = [];
    // A ragged row stops short of the grid (written as `w:gridAfter`).
    const width = columns > 1 && random.chance(0.12) ? columns - 1 : columns;
    for (let column = 0; column < width;) {
      const span =
        width - column > 1 && random.chance(0.2)
          ? 2 + random.int(Math.min(2, width - column - 1))
          : 1;
      const nested =
        depth === 0 && tracked === undefined && random.chance(0.08);
      let blocks: CellSpec["blocks"];
      if (tracked !== undefined)
        blocks = [drawParagraph(draw, { plain: true, last: true })];
      else if (nested)
        blocks = [
          plainParagraph(draw),
          drawTable(draw, depth + 1),
          plainParagraph(draw),
        ];
      else
        blocks = [
          ...(random.chance(0.2) ? [drawParagraph(draw)] : []),
          drawParagraph(draw, { last: true }),
        ];
      cells.push({
        ...(span > 1 ? { span } : {}),
        ...(depth === 0 && tracked === undefined && random.chance(0.06)
          ? { control: `cell${random.int(3)}` }
          : {}),
        blocks,
      });
      rowStarts.push(column);
      column += span;
    }
    // A vertical merge continues a cell of the same columns in the row above.
    const above = rows[r - 1];
    const aboveStarts = starts[r - 1];
    if (
      above !== undefined &&
      aboveStarts !== undefined &&
      tracked === undefined &&
      above.tracked === undefined
    )
      cells.forEach((cell, index) => {
        const at = aboveStarts.indexOf(rowStarts[index] ?? -1);
        const over = above.cells[at];
        if (
          over === undefined ||
          (over.span ?? 1) !== (cell.span ?? 1) ||
          over.control !== undefined ||
          cell.control !== undefined ||
          !random.chance(0.25)
        )
          return;
        over.vMerge ??= "restart";
        cell.vMerge = "continue";
        cell.blocks = [{ k: "p", id: draw.nextId(), content: [] }];
      });
    rows.push({ cells, ...(tracked === undefined ? {} : { tracked }) });
    starts.push(rowStarts);
  }
  return { k: "tbl", rows };
};

const drawBlocks = (draw: Draw, count: number): BlockSpec[] => {
  const { random } = draw;
  const blocks: BlockSpec[] = [];
  for (let index = 0; index < count; index += 1) {
    const roll = random.int(10);
    if (roll < 6)
      blocks.push(drawParagraph(draw, { last: index === count - 1 }));
    else if (roll < 9) blocks.push(drawTable(draw, 0));
    else
      blocks.push({
        k: "sdt",
        tag: `block${random.int(3)}`,
        blocks: Array.from({ length: 1 + random.int(2) }, () =>
          drawParagraph(draw, { last: true }),
        ),
      });
  }
  // A section ends on a paragraph, which carries its properties.
  if (blocks.at(-1)?.k !== "p")
    blocks.push(drawParagraph(draw, { last: true }));
  return blocks;
};

const drawStory = (draw: Draw): ParagraphSpec[] => {
  const { random } = draw;
  return Array.from({ length: 1 + random.int(2) }, () => ({
    k: "p" as const,
    id: draw.nextId(),
    content: [
      { t: "text" as const, text: `${words(random)} ` },
      ...(random.chance(0.6)
        ? [
            random.chance(0.5)
              ? {
                  t: "simpleField" as const,
                  field: { instr: "PAGE", result: "1" },
                }
              : { t: "field" as const, field: { instr: "PAGE", result: "1" } },
          ]
        : []),
      ...(random.chance(0.2) ? [drawInline(draw, true)] : []),
    ],
  }));
};

const drawRefs = (
  random: Random,
  stories: number,
  titlePg: boolean,
): StoryRefs | undefined => {
  if (stories === 0) return undefined;
  const refs: StoryRefs = {
    ...(random.chance(0.8) ? { default: random.int(stories) } : {}),
    ...(titlePg && random.chance(0.7) ? { first: random.int(stories) } : {}),
    ...(random.chance(0.2) ? { even: random.int(stories) } : {}),
  };
  return Object.keys(refs).length === 0 ? undefined : refs;
};

/** Place bookmarks across the body's paragraphs: within one, across several, into cells. */
const placeBookmarks = (spec: FixtureSpec, random: Random): void => {
  const paragraphs = bodyParagraphs(spec);
  const count = random.int(4);
  for (let index = 1; index <= count && paragraphs.length > 0; index += 1) {
    const from = random.int(paragraphs.length);
    const to = Math.min(paragraphs.length - 1, from + random.int(4));
    const first = paragraphs[from] as ParagraphSpec;
    const last = paragraphs[to] as ParagraphSpec;
    const name = `bm${index}`;
    first.content.splice(random.int(first.content.length + 1), 0, {
      t: "bookmarkStart",
      name,
    });
    const startAt = last.content.findIndex(
      (item) => item.t === "bookmarkStart" && item.name === name,
    );
    const at =
      startAt === -1
        ? random.int(last.content.length + 1)
        : startAt + 1 + random.int(last.content.length - startAt);
    last.content.splice(at, 0, { t: "bookmarkEnd", name });
  }
};

/** Move some text: the same words leave one paragraph and arrive in another. */
const placeMoves = (spec: FixtureSpec, draw: Draw): void => {
  const { random } = draw;
  const paragraphs = bodyParagraphs(spec).filter((p) => p.mark === undefined);
  if (paragraphs.length < 2) return;
  for (let count = random.int(3); count > 0; count -= 1) {
    draw.moves += 1;
    const name = `move${draw.moves}`;
    const rev = revision(random);
    const text = `${words(random, 2, 4)} `;
    const from = random.pick(paragraphs);
    const to = random.pick(paragraphs.filter((p) => p !== from));
    from.content.splice(1 + random.int(from.content.length), 0, {
      t: "moveFrom",
      name,
      rev,
      text,
    });
    to.content.splice(1 + random.int(to.content.length), 0, {
      t: "moveTo",
      name,
      rev,
      text,
    });
  }
};

/** A seeded spec; the same seed draws the same spec. */
export const drawFixtureSpec = (seed: number): FixtureSpec => {
  const random = createRandom(seed);
  let id = 0;
  const draw: Draw = {
    random,
    nextId: () => {
      id += 1;
      return id;
    },
    comments: [],
    moves: 0,
    media: 0,
  };
  const headers = Array.from({ length: random.int(3) }, () => drawStory(draw));
  const footers = Array.from({ length: random.int(3) }, () => drawStory(draw));
  const sections: SectionSpec[] = Array.from(
    { length: 1 + (random.chance(0.45) ? 1 + random.int(2) : 0) },
    () => {
      const titlePg = random.chance(0.3);
      const headerRefs = drawRefs(random, headers.length, titlePg);
      const footerRefs = drawRefs(random, footers.length, titlePg);
      const columns = random.chance(0.2) ? 2 + random.int(2) : 1;
      return {
        blocks: drawBlocks(draw, 2 + random.int(4)),
        size: random.pick(["A4", "Letter"] as const),
        ...(random.chance(0.25) ? { landscape: true as const } : {}),
        ...(titlePg ? { titlePg: true as const } : {}),
        ...(columns > 1 ? { columns } : {}),
        ...(headerRefs === undefined ? {} : { headers: headerRefs }),
        ...(footerRefs === undefined ? {} : { footers: footerRefs }),
      };
    },
  );
  const spec: FixtureSpec = {
    version: 1,
    sections,
    headers,
    footers,
    comments: draw.comments,
    media: 0,
  };
  placeBookmarks(spec, random);
  placeMoves(spec, draw);
  spec.media = draw.media;
  return spec;
};
