/**
 * Pure (immutable) write helpers for block-level content controls.
 *
 * Each helper returns a brand-new `Document` with the requested mutation
 * applied; the original document is never touched. Locked controls and
 * type-incompatible operations throw a tagged error unless `{ force: true }`
 * is passed. `w15:repeatingSection` controls cannot be unwrapped — doing so
 * would orphan their w15 row items.
 */

import { sanitizeXmlCharacters } from "@stll/docx-core";

import { formatDate } from "../docx/fieldParser";
import { cloneParagraphWithPropertySource } from "../docx/paragraphPropertySource";
import {
  preservedSdtChild,
  withoutPreservedSdtChild,
} from "../docx/sdtProperties";
import type {
  BlockContent,
  BlockSdt,
  Document,
  Endnote,
  Footnote,
  InlineSdt,
  Paragraph,
  ParagraphContent,
  PreservedMarkup,
  SdtProperties,
  Table,
  TableContentCarrier,
  TrackedRunContent,
} from "../types/document";
import { checkboxDisplayContent } from "./checkboxDisplay";
import {
  ContentControlBoundError,
  ContentControlLockedError,
  ContentControlTypeError,
} from "./errors";
import type { ContentControlFilter } from "./findContentControls";

/**
 * Format an ISO 8601 date string using the SDT's modeled `dateFormat`. The
 * w:dateFormat tokens (yyyy/MM/dd/MMMM/HH/mm/ss/AM/PM, etc.) match what
 * `formatDate` already implements for the fields engine; reusing it keeps
 * both surfaces consistent.
 *
 * Returns the ISO input unchanged if the input does not parse as a date or
 * the format is missing — degrading gracefully is better than corrupting
 * the body.
 */
function formatDateForSdtBody(
  isoDate: string,
  dateFormat: string | undefined,
): string {
  if (!dateFormat) {
    return isoDate;
  }
  const parsed = parseSdtDate(isoDate);
  if (!parsed) {
    return isoDate;
  }
  return formatDate(parsed, dateFormat);
}

/**
 * Parse an OOXML SDT date string. `new Date(iso)` parses the input as UTC
 * (a Pacific user would see the previous calendar day via local
 * accessors), so we instead read the ISO components into a local-midnight
 * Date so `formatDate`'s local-time accessors return the same calendar
 * date / wall-clock time in every timezone.
 *
 * Supports date-only (`YYYY-MM-DD`) and date+time (`YYYY-MM-DDTHH:mm[:ss]`)
 * inputs. The trailing `Z` / offset is intentionally ignored — for a date
 * SDT, what the user picked is the displayed wall time, not a moment in
 * UTC.
 */
// Anchor at end so a malformed input that starts with a valid prefix
// (e.g. `2026-06-02abc`, `2026-06-02T`) does not silently succeed on the
// prefix — that would let `formatDate` render a body that disagrees
// with the bound `dateValueISO`. The optional fractional-seconds group
// is critical: `new Date(iso).toISOString()` always emits `.SSS`, so a
// caller round-tripping through Date would otherwise miss the
// timezone-safe component path and the body would shift a day in
// non-UTC zones. The trailing group accepts `Z` / a numeric TZ offset
// — the actual moment-in-time is ignored downstream, but the input has
// to parse cleanly to be considered a date at all.
const SDT_DATE_RE =
  // oxlint-disable-next-line sonarjs/regex-complexity -- ISO 8601 shape; see comment block above
  /^(?<year>\d{4})-(?<month>\d{2})-(?<day>\d{2})(?:[Tt](?<hours>\d{2}):(?<minutes>\d{2})(?::(?<seconds>\d{2})(?:\.\d+)?)?)?(?:[Zz]|[+-]\d{2}:?\d{2})?$/u;

function parseSdtDate(iso: string): Date | null {
  const match = SDT_DATE_RE.exec(iso);
  if (match?.groups) {
    const groups = match.groups;
    const year = Number(groups["year"]);
    const month = Number(groups["month"]);
    const day = Number(groups["day"]);
    const hours = groups["hours"] ? Number(groups["hours"]) : 0;
    const minutes = groups["minutes"] ? Number(groups["minutes"]) : 0;
    const seconds = groups["seconds"] ? Number(groups["seconds"]) : 0;
    const candidate = new Date(year, month - 1, day, hours, minutes, seconds);
    // Round-trip the captured components against what `Date` actually
    // stored. JS silently normalizes overflow ("2026-99-99" becomes a
    // distant real date), which would let `formatDate` render a
    // misleading body for malformed inputs. Reject the parse when the
    // normalized Date does not agree with what the caller asked for.
    if (
      candidate.getFullYear() !== year ||
      candidate.getMonth() !== month - 1 ||
      candidate.getDate() !== day ||
      candidate.getHours() !== hours ||
      candidate.getMinutes() !== minutes ||
      candidate.getSeconds() !== seconds
    ) {
      return null;
    }
    return candidate;
  }
  const parsed = new Date(iso);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

type ForceOption = { force?: boolean };

export type SetContentControlContentInput = string | BlockContent[];

export type SetContentControlValueInput =
  | { kind: "dropdown"; value: string }
  | { kind: "checkbox"; checked: boolean }
  | { kind: "date"; date: string };

function throwLocked(
  control: BlockSdt,
  lock: NonNullable<typeof control.properties.lock>,
): never {
  throw new ContentControlLockedError({
    message: `Control "${control.properties.tag ?? control.properties.alias ?? "(unnamed)"}" has w:lock=${lock}.`,
    lock,
    ...(control.properties.tag !== undefined
      ? { tag: control.properties.tag }
      : {}),
    ...(control.properties.alias !== undefined
      ? { alias: control.properties.alias }
      : {}),
  });
}

/**
 * Refuse content mutations (setContentControlContent /
 * setContentControlValue) when `w:lock` forbids them.
 *
 * Per OOXML §17.5.2.16:
 * - `contentLocked` blocks content edits but allows the container to be
 *   removed.
 * - `sdtContentLocked` blocks both.
 * - `sdtLocked` blocks only container removal, NOT content edits.
 */
export const isContentLocked = (
  lock: SdtProperties["lock"],
): lock is "contentLocked" | "sdtContentLocked" =>
  lock === "contentLocked" || lock === "sdtContentLocked";

function ensureContentNotLocked(
  control: BlockSdt,
  force: boolean | undefined,
): void {
  if (force) {
    return;
  }
  const lock = control.properties.lock;
  if (isContentLocked(lock)) {
    throwLocked(control, lock);
  }
}

/**
 * Refuse container removal (removeContentControl) when `w:lock` forbids it.
 *
 * - `sdtLocked` blocks container removal but allows content edits.
 * - `sdtContentLocked` blocks both.
 * - `contentLocked` blocks only content edits, NOT container removal.
 */
function ensureSdtNotLocked(
  control: BlockSdt,
  force: boolean | undefined,
): void {
  if (force) {
    return;
  }
  const lock = control.properties.lock;
  if (lock === "sdtLocked" || lock === "sdtContentLocked") {
    throwLocked(control, lock);
  }
}

function isRepeatingSection(control: BlockSdt): boolean {
  // `w15:repeatingSection` is an extension the Transitional content model
  // does not declare and folio's `SdtType` has no member for, so it is one of
  // the property set's preserved children. Matching by resolved local name is
  // what recognises a producer that bound the Word 2012 namespace to another
  // prefix; without it, `removeContentControl(…, { keepContent: true })` would
  // unwrap a repeating section and orphan its row items.
  return (
    preservedSdtChild(control.properties.preserved, "repeatingSection") !==
    undefined
  );
}

/**
 * The binding a `<w:dataBinding w:xpath="…"/>` states, for the error payload.
 *
 * Returns null when the control carries no binding.
 */
function readDataBinding(
  control: BlockSdt,
): { xpath: string; storeItemID?: string } | null {
  const attrs = preservedSdtChild(control.properties.preserved, "dataBinding");
  if (attrs === undefined) {
    return null;
  }
  const xpathMatch = /\bxpath="(?<xpath>[^"]*)"/iu.exec(attrs);
  if (!xpathMatch) {
    return null;
  }
  const xpath = xpathMatch.groups?.["xpath"] ?? "";
  const storeMatch = /\bstoreItemID="(?<storeItemID>[^"]*)"/iu.exec(attrs);
  if (storeMatch) {
    return { xpath, storeItemID: storeMatch.groups?.["storeItemID"] ?? "" };
  }
  return { xpath };
}

/**
 * What a content mutation does about a data binding.
 *
 * `unbound` is the control's preserved children with the `w:dataBinding`
 * removed, and it is only meaningful when `wasBound` — a control that never
 * carried one must keep the children it has.
 */
type BindingRemoval =
  | { wasBound: false }
  | { wasBound: true; unbound: PreservedMarkup | undefined };

/**
 * Refuse content mutations on bound SDTs unless the caller passes
 * `{ force: true }`. When force is set, return the property set without its
 * `<w:dataBinding>` child so the caller's write actually sticks on next Word
 * open. See `ContentControlBoundError` for the rationale.
 */
function ensureContentNotBound(
  control: BlockSdt,
  force: boolean | undefined,
): BindingRemoval {
  const binding = readDataBinding(control);
  if (!binding) {
    return { wasBound: false };
  }
  if (!force) {
    throw new ContentControlBoundError({
      message: `Control "${control.properties.tag ?? control.properties.alias ?? "(unnamed)"}" is bound to ${binding.xpath}. Word regenerates the body from the bound XML on open; pass { force: true } to strip the binding inline, or remove it explicitly before writing.`,
      xpath: binding.xpath,
      ...(binding.storeItemID !== undefined
        ? { storeItemID: binding.storeItemID }
        : {}),
      ...(control.properties.tag !== undefined
        ? { tag: control.properties.tag }
        : {}),
      ...(control.properties.alias !== undefined
        ? { alias: control.properties.alias }
        : {}),
    });
  }
  return {
    wasBound: true,
    unbound: withoutPreservedSdtChild(
      control.properties.preserved,
      "dataBinding",
    ),
  };
}

/** Write a {@link BindingRemoval} onto a copy of a control's properties. */
function applyBindingRemoval(
  properties: SdtProperties,
  removal: BindingRemoval,
): void {
  if (!removal.wasBound) {
    return;
  }
  if (removal.unbound === undefined) {
    delete properties.preserved;
    return;
  }
  properties.preserved = removal.unbound;
}

/**
 * The `match` callback's return shape:
 * - `undefined` — the SDT did not match the filter; recurse into its body
 * - `null` — match: drop the SDT (and content) entirely
 * - `BlockContent[]` — match: replace the SDT with these blocks (unwrap)
 * - `BlockContent` — match: replace the SDT with this single block
 */
type SdtMatchResult = BlockContent | BlockContent[] | null | undefined;

function mapBlock(
  block: BlockContent,
  match: (b: BlockSdt) => SdtMatchResult,
): BlockContent | BlockContent[] | null {
  if (block.type === "blockSdt") {
    const replaced = match(block);
    if (replaced !== undefined) {
      return replaced;
    }
    const nextContent = transformBlocks(block.content, match);
    // OOXML accepts an empty <w:sdtContent> and folio's toProseDoc has a
    // safety net that inserts a placeholder before the doc reaches PM, but
    // a consumer reading the headless model directly (AI agents, template
    // scanners) would see an inner-empty BlockSdt that nothing in OOXML
    // requires. Keep the model self-consistent: when removing a nested SDT
    // empties its parent SDT, insert a placeholder paragraph so the
    // wrapper still has at least one child.
    const guarded =
      nextContent.length === 0 && block.content.length > 0
        ? [makeParagraphFromText("")]
        : nextContent;
    return { ...block, content: guarded };
  }
  if (block.type === "table") {
    const rows = block.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) => {
        const transformed = transformBlocks(cell.content, match);
        return { ...cell, content: transformed };
      }),
    }));
    return { ...block, rows };
  }
  return block;
}

function transformBlocks(
  blocks: BlockContent[],
  match: (b: BlockSdt) => SdtMatchResult,
): BlockContent[] {
  const out: BlockContent[] = [];
  for (const block of blocks) {
    const mapped = mapBlock(block, match);
    if (mapped === null) {
      continue;
    }
    if (Array.isArray(mapped)) {
      out.push(...mapped);
    } else {
      out.push(mapped);
    }
  }
  return out;
}

/**
 * Apply the same SDT match callback to every footnote and endnote body
 * and return the updated note arrays. Without this, citation slots and
 * bound metadata inside notes can't be reached through `setContentControl*`
 * by tag / alias / id even though `findContentControls` surfaces them.
 */
function applyMatchToNotes(
  doc: Document,
  match: (b: BlockSdt) => SdtMatchResult,
): { footnotes?: Footnote[]; endnotes?: Endnote[] } {
  const result: { footnotes?: Footnote[]; endnotes?: Endnote[] } = {};
  if (doc.package.footnotes) {
    result.footnotes = doc.package.footnotes.map((note) => ({
      ...note,
      content: transformBlocks(note.content, match),
    }));
  }
  if (doc.package.endnotes) {
    result.endnotes = doc.package.endnotes.map((note) => ({
      ...note,
      content: transformBlocks(note.content, match),
    }));
  }
  return result;
}

function withUpdatedBodyAndNotes(
  doc: Document,
  content: BlockContent[],
  notes: { footnotes?: Footnote[]; endnotes?: Endnote[] },
): Document {
  return {
    ...doc,
    package: {
      ...doc.package,
      document: {
        ...doc.package.document,
        content,
      },
      ...(notes.footnotes !== undefined ? { footnotes: notes.footnotes } : {}),
      ...(notes.endnotes !== undefined ? { endnotes: notes.endnotes } : {}),
    },
  };
}

function controlMatchesFilter(
  control: BlockSdt,
  filter: ContentControlFilter,
): boolean {
  // Headless `BlockSdt` model has no PM positions; refuse a pmPos-only
  // filter so a stray pm-side address never accidentally targets every
  // control (see `matches` in `findContentControls`).
  if (filter.pmPos !== undefined) {
    return false;
  }
  if (filter.tag !== undefined && control.properties.tag !== filter.tag) {
    return false;
  }
  if (filter.alias !== undefined && control.properties.alias !== filter.alias) {
    return false;
  }
  if (filter.id !== undefined && control.properties.id !== filter.id) {
    return false;
  }
  if (
    filter.sdtType !== undefined &&
    control.properties.sdtType !== filter.sdtType
  ) {
    return false;
  }
  return true;
}

function makeParagraphFromText(rawText: string): Paragraph {
  // Filling a control is an input boundary: the value comes from a caller, not
  // from a package folio parsed, so it can hold characters XML 1.0 cannot
  // represent. Drop them here rather than at the writer.
  const text = sanitizeXmlCharacters(rawText);
  return {
    type: "paragraph",
    content:
      text.length === 0
        ? []
        : [{ type: "run", content: [{ type: "text", text }] }],
  };
}

function makeCheckboxParagraph(control: BlockSdt, checked: boolean): Paragraph {
  const paragraph = control.content.find((block) => block.type === "paragraph");
  const run = paragraph?.content.find((item) => item.type === "run");
  const content: Paragraph["content"] = [
    {
      type: "run",
      ...(run?.formatting !== undefined ? { formatting: run.formatting } : {}),
      content: [
        checkboxDisplayContent(
          preservedSdtChild(control.properties.preserved, "checkbox"),
          checked,
        ),
      ],
    },
  ];
  if (!paragraph) {
    return {
      type: "paragraph",
      content,
    };
  }
  return cloneParagraphWithPropertySource(paragraph, {
    content,
  });
}

function cloneBlock<T extends BlockContent>(block: T): T {
  return structuredClone(block);
}

const isRemovalLocked = (lock: SdtProperties["lock"]): boolean =>
  lock === "sdtLocked" || lock === "sdtContentLocked";

const hasRemovalLockedCarrier = (
  controls: readonly SdtProperties[] | undefined,
  carriers: readonly TableContentCarrier[] | undefined,
): boolean =>
  (controls?.some((props) => isRemovalLocked(props.lock)) ?? false) ||
  (carriers?.some(
    (carrier) =>
      carrier.type === "sdt" && isRemovalLocked(carrier.properties.lock),
  ) ??
    false);

const tableHasRemovalLockedCarrier = (table: Table): boolean =>
  hasRemovalLockedCarrier(undefined, table.carrierStack) ||
  table.rows.some(
    (row) =>
      hasRemovalLockedCarrier(row.contentControls, row.carrierStack) ||
      row.cells.some((cell) =>
        hasRemovalLockedCarrier(cell.contentControls, cell.carrierStack),
      ),
  );

type LockedSdtInventory = {
  byId: Set<string>;
  anonymousCounts: Map<string, number>;
  tableSignatures: Map<string, number>;
};

const addCount = (map: Map<string, number>, key: string): void => {
  map.set(key, (map.get(key) ?? 0) + 1);
};

const takeCount = (map: Map<string, number>, key: string): boolean => {
  const count = map.get(key) ?? 0;
  if (count <= 0) return false;
  if (count === 1) map.delete(key);
  else map.set(key, count - 1);
  return true;
};

const idSdtKey = (kind: "block" | "inline", id: number): string =>
  `${kind}:id:${String(id)}`;

const anonymousSdtKey = (
  kind: "block" | "inline",
  node: BlockSdt | InlineSdt,
): string => `${kind}:anon:${JSON.stringify(node)}`;

const collectLockedInventoryInInline = (
  nodes: readonly ParagraphContent[],
  inventory: LockedSdtInventory,
): void => {
  for (const node of nodes) {
    if (node.type === "inlineSdt") {
      if (isRemovalLocked(node.properties.lock)) {
        if (node.properties.id !== undefined) {
          inventory.byId.add(idSdtKey("inline", node.properties.id));
        } else {
          addCount(inventory.anonymousCounts, anonymousSdtKey("inline", node));
        }
      }
      collectLockedInventoryInInline(node.content, inventory);
    } else if (node.type === "hyperlink") {
      collectLockedInventoryInInline(node.children, inventory);
    } else if (
      node.type === "inlineWrapper" ||
      node.type === "insertion" ||
      node.type === "deletion" ||
      node.type === "moveFrom" ||
      node.type === "moveTo"
    ) {
      collectLockedInventoryInInline(node.content, inventory);
    }
  }
};

const collectLockedInventoryInBlocks = (
  blocks: readonly BlockContent[],
  inventory: LockedSdtInventory,
): void => {
  for (const block of blocks) {
    if (block.type === "blockSdt") {
      if (isRemovalLocked(block.properties.lock)) {
        if (block.properties.id !== undefined) {
          inventory.byId.add(idSdtKey("block", block.properties.id));
        } else {
          addCount(inventory.anonymousCounts, anonymousSdtKey("block", block));
        }
      }
      collectLockedInventoryInBlocks(block.content, inventory);
    } else if (block.type === "blockCustomXml") {
      collectLockedInventoryInBlocks(block.content, inventory);
    } else if (block.type === "paragraph") {
      collectLockedInventoryInInline(block.content, inventory);
    } else if (block.type === "table") {
      if (tableHasRemovalLockedCarrier(block)) {
        addCount(inventory.tableSignatures, JSON.stringify(block));
      }
      for (const row of block.rows) {
        for (const cell of row.cells) {
          collectLockedInventoryInBlocks(cell.content, inventory);
        }
      }
    }
  }
};

const hasMissingLockedDescendantInInline = (
  nodes: readonly ParagraphContent[],
  replacementInventory: LockedSdtInventory,
): boolean => {
  for (const node of nodes) {
    if (node.type === "inlineSdt") {
      if (isRemovalLocked(node.properties.lock)) {
        const present =
          node.properties.id !== undefined
            ? replacementInventory.byId.has(
                idSdtKey("inline", node.properties.id),
              )
            : (replacementInventory.anonymousCounts.get(
                anonymousSdtKey("inline", node),
              ) ?? 0) > 0;
        if (!present) return true;
      }
      if (
        hasMissingLockedDescendantInInline(node.content, replacementInventory)
      ) {
        return true;
      }
    } else if (node.type === "hyperlink") {
      if (
        hasMissingLockedDescendantInInline(node.children, replacementInventory)
      ) {
        return true;
      }
    } else if (
      node.type === "inlineWrapper" ||
      node.type === "insertion" ||
      node.type === "deletion" ||
      node.type === "moveFrom" ||
      node.type === "moveTo"
    ) {
      if (
        hasMissingLockedDescendantInInline(node.content, replacementInventory)
      ) {
        return true;
      }
    }
  }
  return false;
};

const hasMissingLockedDescendantInBlocks = (
  blocks: readonly BlockContent[],
  replacementInventory: LockedSdtInventory,
): boolean => {
  for (const block of blocks) {
    if (block.type === "blockSdt") {
      if (isRemovalLocked(block.properties.lock)) {
        const present =
          block.properties.id !== undefined
            ? replacementInventory.byId.has(
                idSdtKey("block", block.properties.id),
              )
            : (replacementInventory.anonymousCounts.get(
                anonymousSdtKey("block", block),
              ) ?? 0) > 0;
        if (!present) return true;
      }
      if (
        hasMissingLockedDescendantInBlocks(block.content, replacementInventory)
      ) {
        return true;
      }
    } else if (block.type === "blockCustomXml") {
      if (
        hasMissingLockedDescendantInBlocks(block.content, replacementInventory)
      ) {
        return true;
      }
    } else if (block.type === "paragraph") {
      if (
        hasMissingLockedDescendantInInline(block.content, replacementInventory)
      ) {
        return true;
      }
    } else if (block.type === "table") {
      if (
        tableHasRemovalLockedCarrier(block) &&
        (replacementInventory.tableSignatures.get(JSON.stringify(block)) ??
          0) === 0
      ) {
        return true;
      }
      for (const row of block.rows) {
        for (const cell of row.cells) {
          if (
            hasMissingLockedDescendantInBlocks(
              cell.content,
              replacementInventory,
            )
          ) {
            return true;
          }
        }
      }
    }
  }
  return false;
};

type RangeIdSets = {
  bookmarkStarts: Set<number>;
  bookmarkEnds: Set<number>;
  commentStarts: Set<number>;
  commentEnds: Set<number>;
  commentReferences: Set<number>;
};

const createRangeIdSets = (): RangeIdSets => ({
  bookmarkStarts: new Set(),
  bookmarkEnds: new Set(),
  commentStarts: new Set(),
  commentEnds: new Set(),
  commentReferences: new Set(),
});

const collectAllMarkersInInline = (
  nodes: readonly ParagraphContent[],
  ids: RangeIdSets,
): void => {
  for (const node of nodes) {
    switch (node.type) {
      case "bookmarkStart":
        ids.bookmarkStarts.add(node.id);
        break;
      case "bookmarkEnd":
        ids.bookmarkEnds.add(node.id);
        break;
      case "commentRangeStart":
        ids.commentStarts.add(node.id);
        break;
      case "commentRangeEnd":
        ids.commentEnds.add(node.id);
        break;
      case "commentReference":
        ids.commentReferences.add(node.id);
        break;
      case "hyperlink":
        collectAllMarkersInInline(node.children, ids);
        break;
      case "inlineSdt":
      case "inlineWrapper":
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
        collectAllMarkersInInline(node.content, ids);
        break;
      default:
        break;
    }
  }
};

const collectAllMarkersInBlocks = (
  blocks: readonly BlockContent[],
  ids: RangeIdSets,
): void => {
  for (const block of blocks) {
    switch (block.type) {
      case "bookmarkStart":
        ids.bookmarkStarts.add(block.id);
        break;
      case "bookmarkEnd":
        ids.bookmarkEnds.add(block.id);
        break;
      case "commentRangeStart":
        ids.commentStarts.add(block.id);
        break;
      case "commentRangeEnd":
        ids.commentEnds.add(block.id);
        break;
      case "paragraph":
        collectAllMarkersInInline(block.content, ids);
        break;
      case "table":
        for (const entry of block.bookmarks ?? []) {
          if (entry.marker.type === "bookmarkStart") {
            ids.bookmarkStarts.add(entry.marker.id);
          } else {
            ids.bookmarkEnds.add(entry.marker.id);
          }
        }
        for (const row of block.rows) {
          for (const entry of row.bookmarks ?? []) {
            if (entry.marker.type === "bookmarkStart") {
              ids.bookmarkStarts.add(entry.marker.id);
            } else {
              ids.bookmarkEnds.add(entry.marker.id);
            }
          }
          for (const cell of row.cells) {
            collectAllMarkersInBlocks(cell.content, ids);
          }
        }
        break;
      case "blockSdt":
      case "blockCustomXml":
        collectAllMarkersInBlocks(block.content, ids);
        break;
      default:
        break;
    }
  }
};

const collectRemovedRangeIdsFromInline = (
  nodes: readonly ParagraphContent[],
  ids: RangeIdSets,
  force: boolean | undefined,
): void => {
  for (const node of nodes) {
    if (
      node.type === "inlineSdt" &&
      !force &&
      isRemovalLocked(node.properties.lock)
    ) {
      continue;
    }
    switch (node.type) {
      case "bookmarkStart":
        ids.bookmarkStarts.add(node.id);
        break;
      case "bookmarkEnd":
        ids.bookmarkEnds.add(node.id);
        break;
      case "commentRangeStart":
        ids.commentStarts.add(node.id);
        break;
      case "commentRangeEnd":
        ids.commentEnds.add(node.id);
        break;
      case "hyperlink":
        collectRemovedRangeIdsFromInline(node.children, ids, force);
        break;
      case "inlineSdt":
      case "inlineWrapper":
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
        collectRemovedRangeIdsFromInline(node.content, ids, force);
        break;
      default:
        break;
    }
  }
};

const collectRemovedRangeIdsFromBlocks = (
  blocks: readonly BlockContent[],
  ids: RangeIdSets,
  force: boolean | undefined,
): void => {
  for (const block of blocks) {
    if (
      block.type === "blockSdt" &&
      !force &&
      isRemovalLocked(block.properties.lock)
    ) {
      continue;
    }
    if (
      block.type === "table" &&
      !force &&
      tableHasRemovalLockedCarrier(block)
    ) {
      continue;
    }
    switch (block.type) {
      case "bookmarkStart":
        ids.bookmarkStarts.add(block.id);
        break;
      case "bookmarkEnd":
        ids.bookmarkEnds.add(block.id);
        break;
      case "commentRangeStart":
        ids.commentStarts.add(block.id);
        break;
      case "commentRangeEnd":
        ids.commentEnds.add(block.id);
        break;
      case "paragraph":
        collectRemovedRangeIdsFromInline(block.content, ids, force);
        break;
      case "table":
        for (const entry of block.bookmarks ?? []) {
          if (entry.marker.type === "bookmarkStart") {
            ids.bookmarkStarts.add(entry.marker.id);
          } else {
            ids.bookmarkEnds.add(entry.marker.id);
          }
        }
        for (const row of block.rows) {
          for (const entry of row.bookmarks ?? []) {
            if (entry.marker.type === "bookmarkStart") {
              ids.bookmarkStarts.add(entry.marker.id);
            } else {
              ids.bookmarkEnds.add(entry.marker.id);
            }
          }
          for (const cell of row.cells) {
            collectRemovedRangeIdsFromBlocks(cell.content, ids, force);
          }
        }
        break;
      case "blockSdt":
      case "blockCustomXml":
        collectRemovedRangeIdsFromBlocks(block.content, ids, force);
        break;
      default:
        break;
    }
  }
};

const isCrossingBookmark = (id: number, removedIds: RangeIdSets): boolean =>
  removedIds.bookmarkStarts.has(id) !== removedIds.bookmarkEnds.has(id);

const isCrossingComment = (id: number, removedIds: RangeIdSets): boolean =>
  removedIds.commentStarts.has(id) !== removedIds.commentEnds.has(id);

const isTrackedRevisionChild = (
  node: ParagraphContent,
): node is TrackedRunContent =>
  node.type === "inlineSdt" ||
  node.type === "bookmarkStart" ||
  node.type === "bookmarkEnd" ||
  node.type === "commentRangeStart" ||
  node.type === "commentRangeEnd" ||
  node.type === "commentReference" ||
  node.type === "insertion" ||
  node.type === "deletion" ||
  node.type === "moveFrom" ||
  node.type === "moveTo";

/**
 * Preserve nested removal-locked SDTs, tables carrying removal-locked row/cell
 * controls, and crossing bookmark/comment boundaries in their original
 * document order when replacing or emptying a parent `BlockSdt`. Revision
 * wrappers around retained inline descendants are kept intact, and locked
 * controls or crossing markers already present in `replacement` are not
 * duplicated.
 */
function preserveLockedAndCrossingContent(
  existing: readonly BlockContent[],
  replacement: BlockContent[],
  force: boolean | undefined,
  fromEmptyString: boolean,
): BlockContent[] {
  const replacementInventory: LockedSdtInventory = {
    byId: new Set(),
    anonymousCounts: new Map(),
    tableSignatures: new Map(),
  };
  if (!force) {
    collectLockedInventoryInBlocks(replacement, replacementInventory);
  }
  const replacementMarkers = createRangeIdSets();
  collectAllMarkersInBlocks(replacement, replacementMarkers);

  const removedIds = createRangeIdSets();
  collectRemovedRangeIdsFromBlocks(existing, removedIds, force);

  const shouldKeepMarker = (
    node:
      | { type: "bookmarkStart"; id: number }
      | { type: "bookmarkEnd"; id: number }
      | { type: "commentRangeStart"; id: number }
      | { type: "commentRangeEnd"; id: number }
      | { type: "commentReference"; id: number },
  ): boolean => {
    switch (node.type) {
      case "bookmarkStart":
        return (
          isCrossingBookmark(node.id, removedIds) &&
          !replacementMarkers.bookmarkStarts.has(node.id)
        );
      case "bookmarkEnd":
        return (
          isCrossingBookmark(node.id, removedIds) &&
          !replacementMarkers.bookmarkEnds.has(node.id)
        );
      case "commentRangeStart":
        return (
          isCrossingComment(node.id, removedIds) &&
          !replacementMarkers.commentStarts.has(node.id)
        );
      case "commentRangeEnd":
        return (
          isCrossingComment(node.id, removedIds) &&
          !replacementMarkers.commentEnds.has(node.id)
        );
      case "commentReference":
        return (
          isCrossingComment(node.id, removedIds) &&
          !replacementMarkers.commentReferences.has(node.id)
        );
      default:
        return false;
    }
  };

  const retainInline = (
    nodes: readonly ParagraphContent[],
  ): ParagraphContent[] => {
    const kept: ParagraphContent[] = [];
    for (const node of nodes) {
      if (
        node.type === "inlineSdt" &&
        !force &&
        isRemovalLocked(node.properties.lock)
      ) {
        const matchedInReplacement =
          node.properties.id !== undefined
            ? replacementInventory.byId.has(
                idSdtKey("inline", node.properties.id),
              )
            : takeCount(
                replacementInventory.anonymousCounts,
                anonymousSdtKey("inline", node),
              );
        if (!matchedInReplacement) {
          kept.push(structuredClone<InlineSdt>(node));
        } else if (
          hasMissingLockedDescendantInInline(node.content, replacementInventory)
        ) {
          kept.push(...retainInline(node.content));
        }
        continue;
      }
      if (
        (node.type === "bookmarkStart" ||
          node.type === "bookmarkEnd" ||
          node.type === "commentRangeStart" ||
          node.type === "commentRangeEnd" ||
          node.type === "commentReference") &&
        shouldKeepMarker(node)
      ) {
        kept.push(structuredClone(node));
        continue;
      }
      if (
        node.type === "insertion" ||
        node.type === "deletion" ||
        node.type === "moveFrom" ||
        node.type === "moveTo"
      ) {
        const inner = retainInline(node.content).filter(isTrackedRevisionChild);
        if (inner.length > 0) {
          kept.push({
            ...node,
            info: structuredClone(node.info),
            content: inner,
          });
        }
        continue;
      }
      if (node.type === "hyperlink") {
        kept.push(...retainInline(node.children));
      } else if (node.type === "inlineSdt" || node.type === "inlineWrapper") {
        kept.push(...retainInline(node.content));
      }
    }
    return kept;
  };

  type Survivor =
    | { kind: "block"; block: BlockContent }
    | { kind: "inline"; items: ParagraphContent[] };
  const survivors: Survivor[] = [];

  const pushPositionedBookmarks = (
    markers: Table["bookmarks"] | undefined,
    index: number,
  ): void => {
    for (const entry of markers ?? []) {
      if (entry.index === index && shouldKeepMarker(entry.marker)) {
        survivors.push({ kind: "block", block: cloneBlock(entry.marker) });
      }
    }
  };

  const collectSurvivors = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      if (
        block.type === "blockSdt" &&
        !force &&
        isRemovalLocked(block.properties.lock)
      ) {
        const matchedInReplacement =
          block.properties.id !== undefined
            ? replacementInventory.byId.has(
                idSdtKey("block", block.properties.id),
              )
            : takeCount(
                replacementInventory.anonymousCounts,
                anonymousSdtKey("block", block),
              );
        if (!matchedInReplacement) {
          survivors.push({ kind: "block", block: cloneBlock(block) });
        } else if (
          hasMissingLockedDescendantInBlocks(
            block.content,
            replacementInventory,
          )
        ) {
          collectSurvivors(block.content);
        }
        continue;
      }
      if (
        (block.type === "bookmarkStart" ||
          block.type === "bookmarkEnd" ||
          block.type === "commentRangeStart" ||
          block.type === "commentRangeEnd") &&
        shouldKeepMarker(block)
      ) {
        survivors.push({ kind: "block", block: cloneBlock(block) });
        continue;
      }
      if (block.type === "paragraph") {
        const items = retainInline(block.content);
        if (items.length > 0) {
          survivors.push({ kind: "inline", items });
        }
      } else if (block.type === "table") {
        if (!force && tableHasRemovalLockedCarrier(block)) {
          if (
            !takeCount(
              replacementInventory.tableSignatures,
              JSON.stringify(block),
            )
          ) {
            survivors.push({ kind: "block", block: cloneBlock(block) });
          }
          continue;
        }
        for (let rowIndex = 0; rowIndex < block.rows.length; rowIndex += 1) {
          pushPositionedBookmarks(block.bookmarks, rowIndex);
          const row = block.rows[rowIndex];
          if (!row) continue;
          for (
            let cellIndex = 0;
            cellIndex < row.cells.length;
            cellIndex += 1
          ) {
            pushPositionedBookmarks(row.bookmarks, cellIndex);
            const cell = row.cells[cellIndex];
            if (cell) collectSurvivors(cell.content);
          }
          pushPositionedBookmarks(row.bookmarks, row.cells.length);
        }
        pushPositionedBookmarks(block.bookmarks, block.rows.length);
      } else if (block.type === "blockSdt" || block.type === "blockCustomXml") {
        collectSurvivors(block.content);
      }
    }
  };

  collectSurvivors(existing);
  if (survivors.length === 0) {
    return replacement;
  }

  const survivorToBlock = (survivor: Survivor): BlockContent =>
    survivor.kind === "block"
      ? survivor.block
      : { type: "paragraph", content: survivor.items };

  if (fromEmptyString) {
    return survivors.map(survivorToBlock);
  }

  // Keep any retained start marker whose matching end lives in `replacement`
  // before `replacement` so the range is never reversed.
  const survivorOpensRangeEndingInReplacement = (
    survivor: Survivor,
  ): boolean => {
    if (survivor.kind === "block") {
      return (
        (survivor.block.type === "bookmarkStart" &&
          replacementMarkers.bookmarkEnds.has(survivor.block.id)) ||
        (survivor.block.type === "commentRangeStart" &&
          replacementMarkers.commentEnds.has(survivor.block.id))
      );
    }
    return survivor.items.some(
      (item) =>
        (item.type === "bookmarkStart" &&
          replacementMarkers.bookmarkEnds.has(item.id)) ||
        (item.type === "commentRangeStart" &&
          replacementMarkers.commentEnds.has(item.id)),
    );
  };

  const beforeReplacement: BlockContent[] = [];
  const afterSurvivors: Survivor[] = [];
  for (const survivor of survivors) {
    if (survivorOpensRangeEndingInReplacement(survivor)) {
      beforeReplacement.push(survivorToBlock(survivor));
    } else {
      afterSurvivors.push(survivor);
    }
  }

  const out = [...beforeReplacement, ...replacement];
  const [firstAfter, ...restAfter] = afterSurvivors;
  const lastBlock = out.at(-1);
  if (firstAfter?.kind === "inline" && lastBlock?.type === "paragraph") {
    out[out.length - 1] = cloneParagraphWithPropertySource(lastBlock, {
      content: [...lastBlock.content, ...firstAfter.items],
    });
    for (const survivor of restAfter) {
      out.push(survivorToBlock(survivor));
    }
  } else {
    for (const survivor of afterSurvivors) {
      out.push(survivorToBlock(survivor));
    }
  }
  return out;
}

/**
 * Replace a control's inner content. Plain text becomes one paragraph; an
 * explicit `BlockContent[]` is deep-cloned to preserve immutability. The
 * `showingPlcHdr` flag is cleared so the new content is not styled as
 * placeholder.
 *
 * Applies to SDTs in the main body AND inside `doc.package.footnotes` /
 * `doc.package.endnotes`. NOTE: save-path propagation for note SDTs is a
 * known follow-up — `repackDocxFromRaw` currently replays
 * `word/footnotes.xml` and `word/endnotes.xml` verbatim from the source
 * zip, so changes to note SDTs land on the in-memory model but the
 * saved DOCX still contains the original note text. Read APIs
 * (`findContentControls`, `getFootnoteText`) reflect the update in the
 * same session; persisting requires extending the selective-save layer
 * to re-serialize note parts.
 */
export function setContentControlContent(
  doc: Document,
  filter: ContentControlFilter,
  input: SetContentControlContentInput,
  options: ForceOption = {},
): Document {
  const match = (control: BlockSdt): SdtMatchResult => {
    if (!controlMatchesFilter(control, filter)) {
      return undefined;
    }
    ensureContentNotLocked(control, options.force);
    const removal = ensureContentNotBound(control, options.force);
    const blocks: BlockContent[] = preserveLockedAndCrossingContent(
      control.content,
      typeof input === "string"
        ? [makeParagraphFromText(input)]
        : input.map(cloneBlock),
      options.force,
      typeof input === "string" && input.length === 0,
    );
    const properties = { ...control.properties };
    properties.showingPlaceholder = false;
    applyBindingRemoval(properties, removal);
    return {
      ...control,
      properties,
      content: blocks,
    };
  };
  const nextContent = transformBlocks(doc.package.document.content, match);
  const notes = applyMatchToNotes(doc, match);
  return withUpdatedBodyAndNotes(doc, nextContent, notes);
}

/**
 * Set a structured value on a typed control. Dropdown / checkbox / date
 * each get their own input shape so the input is type-checked at the
 * call site.
 */
export function setContentControlValue(
  doc: Document,
  filter: ContentControlFilter,
  input: SetContentControlValueInput,
  options: ForceOption = {},
): Document {
  const match = (control: BlockSdt): SdtMatchResult => {
    if (!controlMatchesFilter(control, filter)) {
      return undefined;
    }
    ensureContentNotLocked(control, options.force);
    const removal = ensureContentNotBound(control, options.force);
    /** The control's properties, unbound, plus whatever this input sets. */
    const nextProperties = (set: Partial<SdtProperties>): SdtProperties => {
      const properties: SdtProperties = { ...control.properties, ...set };
      properties.showingPlaceholder = false;
      applyBindingRemoval(properties, removal);
      return properties;
    };

    const sdtType = control.properties.sdtType;
    if (input.kind === "dropdown") {
      if (sdtType !== "dropdown" && sdtType !== "comboBox") {
        throw new ContentControlTypeError({
          message: `Cannot set dropdown value on a ${sdtType} control.`,
          sdtType,
          reason: "kind=dropdown requires sdtType=dropdown|comboBox",
          ...(control.properties.tag !== undefined
            ? { tag: control.properties.tag }
            : {}),
          ...(control.properties.alias !== undefined
            ? { alias: control.properties.alias }
            : {}),
        });
      }
      const items = control.properties.listItems ?? [];
      const item = items.find((i) => i.value === input.value);
      if (!item && !options.force) {
        throw new ContentControlTypeError({
          message: `Value "${input.value}" not in the control's list items.`,
          sdtType,
          reason: "value not in listItems",
          ...(control.properties.tag !== undefined
            ? { tag: control.properties.tag }
            : {}),
          ...(control.properties.alias !== undefined
            ? { alias: control.properties.alias }
            : {}),
        });
      }
      const display = item?.displayText ?? input.value;
      return {
        ...control,
        properties: nextProperties({
          dropdownLastValue: sanitizeXmlCharacters(input.value),
        }),
        content: [makeParagraphFromText(display)],
      };
    }
    if (input.kind === "checkbox") {
      if (sdtType !== "checkbox") {
        throw new ContentControlTypeError({
          message: `Cannot toggle checkbox on a ${sdtType} control.`,
          sdtType,
          reason: "kind=checkbox requires sdtType=checkbox",
          ...(control.properties.tag !== undefined
            ? { tag: control.properties.tag }
            : {}),
          ...(control.properties.alias !== undefined
            ? { alias: control.properties.alias }
            : {}),
        });
      }
      return {
        ...control,
        properties: nextProperties({ checked: input.checked }),
        content: [makeCheckboxParagraph(control, input.checked)],
      };
    }
    // date
    if (sdtType !== "date") {
      throw new ContentControlTypeError({
        message: `Cannot set date on a ${sdtType} control.`,
        sdtType,
        reason: "kind=date requires sdtType=date",
        ...(control.properties.tag !== undefined
          ? { tag: control.properties.tag }
          : {}),
        ...(control.properties.alias !== undefined
          ? { alias: control.properties.alias }
          : {}),
      });
    }
    // Keep the ISO value on the model and write the format-aware display
    // string into the body so the on-screen text and the OOXML
    // `w:fullDate` round-trip independently.
    const display = formatDateForSdtBody(
      input.date,
      control.properties.dateFormat,
    );
    return {
      ...control,
      properties: nextProperties({ dateValueISO: input.date }),
      content: [makeParagraphFromText(display)],
    };
  };
  const nextContent = transformBlocks(doc.package.document.content, match);
  const notes = applyMatchToNotes(doc, match);
  return withUpdatedBodyAndNotes(doc, nextContent, notes);
}

/**
 * Remove a control. With `{ keepContent: true }` the inner blocks survive
 * in-place; otherwise the control and its children are dropped. Refuses to
 * unwrap a `w15:repeatingSection` (would orphan w15 row items).
 */
export function removeContentControl(
  doc: Document,
  filter: ContentControlFilter,
  options: ForceOption & { keepContent?: boolean } = {},
): Document {
  const match = (control: BlockSdt): SdtMatchResult => {
    if (!controlMatchesFilter(control, filter)) {
      return undefined;
    }
    ensureSdtNotLocked(control, options.force);
    if (options.keepContent) {
      if (isRepeatingSection(control) && !options.force) {
        throw new ContentControlTypeError({
          message:
            "Refusing to unwrap a w15:repeatingSection — would orphan its w15 row items.",
          sdtType: control.properties.sdtType,
          reason: "repeatingSection unwrap orphans items",
          ...(control.properties.tag !== undefined
            ? { tag: control.properties.tag }
            : {}),
          ...(control.properties.alias !== undefined
            ? { alias: control.properties.alias }
            : {}),
        });
      }
      return control.content;
    }
    // Drop control + content entirely.
    return null;
  };
  const nextContent = transformBlocks(doc.package.document.content, match);
  // The body must contain at least one paragraph (OOXML requires a non-empty
  // body). Insert a placeholder if we just emptied it.
  if (nextContent.length === 0) {
    nextContent.push(makeParagraphFromText(""));
  }
  const notes = applyMatchToNotes(doc, match);
  return withUpdatedBodyAndNotes(doc, nextContent, notes);
}
