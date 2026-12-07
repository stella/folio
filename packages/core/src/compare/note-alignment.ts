/**
 * Footnotes and endnotes are paired by the notes they are, not by their ids.
 *
 * A note's `w:id` is a package-local number, and word processors number the
 * notes in reference order when they save: a revision that adds one note before the
 * fifth can give the old fifth note id 6, the old sixth id 7, and so on. Pairing
 * the two packages' note stories by id then compares each later note with its
 * predecessor, and the note the revision adds has no story in the base at all,
 * so its content is left out of the redline and its reference names nothing.
 *
 * So before either package is read, the revised package's notes are matched
 * to the base's in reference order (equal text first, then the most similar
 * note between two equal ones), and renumbered to the ids of the base notes
 * they answer to. A note only the revision has takes a fresh id, and the base
 * gains a copy of that note under the id. The comparison then records the
 * reference to it as an inserted reference, and rejecting the redline leaves
 * the copy referenced by nothing, which the next save drops.
 *
 * This works on the markup and gives up, leaving both packages as they are,
 * on anything it does not recognise.
 */

import { Result } from "better-result";

import { relationshipTargetPath } from "../docx/copiedPackageParts";
import { writePackageParts } from "../docx/ensureParaIds";
import {
  mainDocumentPartPath,
  type PackagePartReader,
} from "../docx/mainDocumentPart";
import { loadDocxArchive } from "../docx/server/boundedArchive";
import { maxOf } from "../utils/extremes";
import { type CompareDocxParseError, compareDocxParseError } from "./types";

type NoteKind = "footnote" | "endnote";

const NOTE_KINDS: readonly NoteKind[] = ["footnote", "endnote"];

type ParsedNote = {
  id: number;
  /** The whole `w:footnote` / `w:endnote` element. */
  xml: string;
  text: string;
};

type NotePart = {
  path: string;
  xml: string;
  notes: ParsedNote[];
  /** Ids of the separator and continuation notes, which keep theirs. */
  furniture: Set<number>;
};

/**
 * Beyond this many notes a side the pairing table (notes squared) costs more
 * than it is worth, and notes keep their ids.
 */
const MAX_ALIGNED_NOTES = 500;

/** Notes this similar (word-multiset Dice) are one note edited, not two. */
const MIN_EDITED_NOTE_SIMILARITY = 0.4;

const entryNamed = (
  reader: PackagePartReader,
  path: string,
): string | undefined => {
  const lower = path.replace(/^\//u, "").toLowerCase();
  return reader.paths().find((entry) => entry.toLowerCase() === lower);
};

const textOf = async (
  reader: PackagePartReader,
  path: string,
): Promise<string | undefined> => {
  const entry = entryNamed(reader, path);
  return entry === undefined ? undefined : await reader.text(entry);
};

const relationshipsPathOf = (part: string): string => {
  const slash = part.lastIndexOf("/");
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
};

const attribute = (element: string, name: string): string | undefined =>
  new RegExp(String.raw`\s(?:\w+:)?${name}\s*=\s*["']([^"']*)["']`, "u").exec(
    element,
  )?.[1];

const noteText = (xml: string): string =>
  [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)]
    .map(([, text]) => text)
    .join("")
    .replaceAll(/\s+/gu, " ")
    .trim();

const parseNotes = (
  xml: string,
  kind: NoteKind,
): Pick<NotePart, "notes" | "furniture"> | undefined => {
  const notes: ParsedNote[] = [];
  const furniture = new Set<number>();
  const element = new RegExp(
    String.raw`<w:${kind}(?:\s[^>]*?)?(?:/>|>[\s\S]*?</w:${kind}>)`,
    "gu",
  );
  for (const [note] of xml.matchAll(element)) {
    const start = /^<[^>]*>/u.exec(note)?.[0] ?? "";
    const type = attribute(start, "type");
    const id = Number(attribute(start, "id"));
    if (!Number.isSafeInteger(id)) return undefined;
    // Separators and continuation notices are the part's furniture.
    if (type !== undefined && type !== "normal") furniture.add(id);
    else notes.push({ id, xml: note, text: noteText(note) });
  }
  return { notes, furniture };
};

type NoteParts = {
  mainPath: string;
  mainXml: string;
  parts: Map<NoteKind, NotePart>;
};

const readNoteParts = async (
  reader: PackagePartReader,
): Promise<NoteParts | undefined> => {
  const mainPath = await mainDocumentPartPath(reader);
  if (mainPath === undefined) return undefined;
  const mainXml = await textOf(reader, mainPath);
  const relationships = await textOf(reader, relationshipsPathOf(mainPath));
  if (mainXml === undefined) return undefined;
  const declared = [
    ...(relationships ?? "").matchAll(/<(?:\w+:)?Relationship\b[^>]*>/gu),
  ].flatMap(([element]) => {
    const type = attribute(element, "Type");
    const target = attribute(element, "Target");
    const kind = NOTE_KINDS.find((name) => type?.endsWith(`/${name}s`));
    if (
      kind === undefined ||
      target === undefined ||
      attribute(element, "TargetMode") === "External"
    )
      return [];
    const path = entryNamed(reader, relationshipTargetPath(mainPath, target));
    return path === undefined ? [] : [{ kind, path }];
  });
  // Each part once per kind, however many relationships name it: a bounded
  // read charges every read to the package total.
  const unique = [
    ...new Map(
      declared.map((part) => [`${part.kind}\u0000${part.path}`, part]),
    ).values(),
  ];
  const read = await Promise.all(
    unique.map(async ({ kind, path }) => ({
      kind,
      path,
      xml: await reader.text(path),
    })),
  );
  const parts = new Map<NoteKind, NotePart>();
  for (const { kind, path, xml } of read) {
    if (xml === undefined || !xml.includes(`<w:${kind}s`)) continue;
    const parsed = parseNotes(xml, kind);
    if (parsed === undefined) return undefined;
    parts.set(kind, { path, xml, ...parsed });
  }
  return { mainPath, mainXml, parts };
};

const referenceElement = (kind: NoteKind): RegExp =>
  new RegExp(String.raw`<w:${kind}Reference\b[^>]*>`, "gu");

/** The notes in the order the main document refers to them, unreferenced ones last. */
const inReferenceOrder = (
  notes: readonly ParsedNote[],
  mainXml: string,
  kind: NoteKind,
): ParsedNote[] => {
  const byId = new Map(notes.map((note) => [note.id, note]));
  const ordered: ParsedNote[] = [];
  const seen = new Set<number>();
  for (const [element] of mainXml.matchAll(referenceElement(kind))) {
    const note = byId.get(Number(attribute(element, "id")));
    if (note === undefined || seen.has(note.id)) continue;
    seen.add(note.id);
    ordered.push(note);
  }
  for (const note of notes) if (!seen.has(note.id)) ordered.push(note);
  return ordered;
};

const words = (text: string): Map<string, number> => {
  const counts = new Map<string, number>();
  for (const word of text.toLowerCase().split(/[^\p{L}\p{N}]+/u)) {
    if (word === "") continue;
    counts.set(word, (counts.get(word) ?? 0) + 1);
  }
  return counts;
};

const similarity = (left: string, right: string): number => {
  const one = words(left);
  const other = words(right);
  let shared = 0;
  let total = 0;
  for (const [word, count] of one) {
    shared += Math.min(count, other.get(word) ?? 0);
    total += count;
  }
  for (const count of other.values()) total += count;
  return total === 0 ? 1 : (2 * shared) / total;
};

/**
 * Index pairs of the common subsequence with the greatest total `score`; a
 * pair scoring 0 is not a pair.
 */
const commonSubsequence = <T>(
  left: readonly T[],
  right: readonly T[],
  score: (a: T, b: T) => number,
): [number, number][] => {
  const rows = left.length + 1;
  const columns = right.length + 1;
  const table = new Float64Array(rows * columns);
  for (let i = left.length - 1; i >= 0; i -= 1) {
    for (let j = right.length - 1; j >= 0; j -= 1) {
      const leftItem = left[i] as T;
      const rightItem = right[j] as T;
      const gain = score(leftItem, rightItem);
      const diagonal =
        gain > 0 ? gain + (table[(i + 1) * columns + j + 1] ?? 0) : 0;
      table[i * columns + j] = Math.max(
        diagonal,
        table[(i + 1) * columns + j] ?? 0,
        table[i * columns + j + 1] ?? 0,
      );
    }
  }
  const pairs: [number, number][] = [];
  let i = 0;
  let j = 0;
  while (i < left.length && j < right.length) {
    const here = table[i * columns + j] ?? 0;
    const gain = score(left[i] as T, right[j] as T);
    if (gain > 0 && here === gain + (table[(i + 1) * columns + j + 1] ?? 0)) {
      pairs.push([i, j]);
      i += 1;
      j += 1;
    } else if (here === (table[(i + 1) * columns + j] ?? 0)) {
      i += 1;
    } else {
      j += 1;
    }
  }
  return pairs;
};

/**
 * Which base note each revised note is: equal text anchors the pairing, and
 * between two anchors the notes most alike are one note edited.
 */
const pairNotes = (
  base: readonly ParsedNote[],
  revised: readonly ParsedNote[],
): Map<number, number> => {
  const paired = new Map<number, number>();
  const anchors = commonSubsequence(base, revised, (a, b) =>
    a.text === b.text ? 1 : 0,
  );
  let baseStart = 0;
  let revisedStart = 0;
  for (const [baseEnd, revisedEnd] of [
    ...anchors,
    [base.length, revised.length] as [number, number],
  ]) {
    const baseGap = base.slice(baseStart, baseEnd);
    const revisedGap = revised.slice(revisedStart, revisedEnd);
    // As many notes on each side between two kept ones: each was edited in
    // place, however much. Otherwise the notes most alike pair up and the
    // rest were added or removed.
    const gapPairs: [number, number][] =
      baseGap.length === revisedGap.length
        ? baseGap.map((_, index) => [index, index])
        : commonSubsequence(baseGap, revisedGap, (a, b) => {
            const alike = similarity(a.text, b.text);
            return alike >= MIN_EDITED_NOTE_SIMILARITY ? alike : 0;
          });
    for (const [i, j] of gapPairs) {
      const baseNote = baseGap[i];
      const revisedNote = revisedGap[j];
      if (baseNote && revisedNote) paired.set(revisedNote.id, baseNote.id);
    }
    const baseAnchor = base[baseEnd];
    const revisedAnchor = revised[revisedEnd];
    if (baseAnchor && revisedAnchor)
      paired.set(revisedAnchor.id, baseAnchor.id);
    baseStart = baseEnd + 1;
    revisedStart = revisedEnd + 1;
  }
  return paired;
};

const withId = (element: string, id: number): string =>
  element.replace(
    /(\s(?:\w+:)?id\s*=\s*["'])[^"']*(["'])/u,
    (_, open: string, close: string) => `${open}${String(id)}${close}`,
  );

/** Every reference to and definition of a note, renumbered through `ids`. */
const renumber = (
  xml: string,
  kind: NoteKind,
  element: "reference" | "note",
  ids: ReadonlyMap<number, number>,
): string =>
  xml.replaceAll(
    element === "reference"
      ? referenceElement(kind)
      : new RegExp(String.raw`<w:${kind}(?:\s[^>]*)?>`, "gu"),
    (start) => {
      const id = ids.get(Number(attribute(start, "id")));
      return id === undefined ? start : withId(start, id);
    },
  );

/**
 * The base's copy of a note only the revision has, under the id it takes:
 * the note as the revision writes it. The reference the comparison inserts
 * is what records the note as new; rejecting it leaves the note referenced
 * by nothing, which the next save drops.
 */
const copiedNoteOf = (
  note: ParsedNote,
  id: number,
  basePartXml: string,
): string | undefined => {
  const start = /^<[^>]*>/u.exec(note.xml)?.[0];
  if (start === undefined || start.endsWith("/>")) return undefined;
  // Only what means the same in the base package travels: no relationship
  // ids, no comments, and no prefix the base part does not declare.
  if (
    /\sr:\w+\s*=|<w:comment(?:Reference|RangeStart|RangeEnd)\b/u.test(note.xml)
  )
    return undefined;
  const root = /<w:(?:foot|end)notes\b[^>]*>/u.exec(basePartXml)?.[0] ?? "";
  const declared = new Set(
    [...root.matchAll(/\sxmlns:(\w+)\s*=/gu)].map(([, prefix]) => prefix),
  );
  for (const [, prefix] of note.xml.matchAll(/<\/?(\w+):|\s(\w+):\w+\s*=/gu)) {
    if (prefix !== undefined && prefix !== "xml" && !declared.has(prefix))
      return undefined;
  }
  return `${withId(start, id)}${note.xml.slice(start.length)}`;
};

/**
 * The base part with each added note's copy where the revision has the note:
 * in front of the base note the next kept note of the revision answers to, in
 * reference order, or at the part's end when no kept note follows. A word
 * processor writes notes in reference order, so appending every copy would
 * leave the accepted part in an order the revision does not have.
 */
const withAddedNotes = ({
  basePart,
  kind,
  added,
  revisedInReferenceOrder,
  paired,
}: {
  basePart: NotePart;
  kind: NoteKind;
  /** Each copy, by the revised note id it copies. */
  added: ReadonlyMap<number, string>;
  revisedInReferenceOrder: readonly ParsedNote[];
  /** Revised note id to the base note id it answers to. */
  paired: ReadonlyMap<number, number>;
}): string | undefined => {
  const close = basePart.xml.lastIndexOf(`</w:${kind}s>`);
  if (close < 0) return undefined;
  const offsetOfBaseNote = new Map<number, number>();
  let searchFrom = 0;
  for (const note of basePart.notes) {
    const offset = basePart.xml.indexOf(note.xml, searchFrom);
    if (offset < 0) return undefined;
    offsetOfBaseNote.set(note.id, offset);
    searchFrom = offset + note.xml.length;
  }
  const copiesAt = new Map<number, string[]>();
  let waiting: string[] = [];
  for (const note of revisedInReferenceOrder) {
    const copy = added.get(note.id);
    if (copy !== undefined) {
      waiting.push(copy);
      continue;
    }
    const baseId = paired.get(note.id);
    const offset =
      baseId === undefined ? undefined : offsetOfBaseNote.get(baseId);
    if (offset === undefined || waiting.length === 0) continue;
    copiesAt.set(offset, [...(copiesAt.get(offset) ?? []), ...waiting]);
    waiting = [];
  }
  copiesAt.set(close, [...(copiesAt.get(close) ?? []), ...waiting]);
  let xml = "";
  let from = 0;
  for (const offset of [...copiesAt.keys()].toSorted((a, b) => a - b)) {
    xml +=
      basePart.xml.slice(from, offset) + (copiesAt.get(offset) ?? []).join("");
    from = offset;
  }
  return xml + basePart.xml.slice(from);
};

export type AlignedNotePackages = {
  base: ArrayBuffer;
  target: ArrayBuffer;
};

/**
 * One side's note parts, read through the bounded package reader the parse
 * uses. A package past one of its bounds refuses the comparison here, with the
 * refusal the parse would give it; one this reading does not recognise is
 * left for the parse to judge.
 */
const readSide = async (
  bytes: ArrayBuffer,
  side: CompareDocxParseError["side"],
): Promise<Result<NoteParts | undefined, CompareDocxParseError>> => {
  const read = await Result.tryPromise({
    try: async () => {
      const archive = await loadDocxArchive(bytes);
      return await readNoteParts({
        paths: () => archive.entries,
        text: async (path) =>
          (await archive.readEntryString(path)) ?? undefined,
      });
    },
    catch: (cause) => compareDocxParseError(side, cause),
  });
  if (read.isOk() || read.error.refusal.type === "limit") return read;
  return Result.ok(undefined);
};

/**
 * The two packages with the revised notes renumbered to the base notes they
 * answer to, and a base copy of each note only the revision has.
 * Either package comes back as it arrived when nothing needs to change.
 * This is the comparison's first read of either package, so it is where a
 * package past a resource bound is refused.
 */
export const alignNoteIdentities = async (
  base: ArrayBuffer,
  target: ArrayBuffer,
): Promise<Result<AlignedNotePackages, CompareDocxParseError>> => {
  const baseRead = await readSide(base, "base");
  if (baseRead.isErr()) return Result.err(baseRead.error);
  const targetRead = await readSide(target, "target");
  if (targetRead.isErr()) return Result.err(targetRead.error);
  const baseParts = baseRead.value;
  const targetParts = targetRead.value;
  if (baseParts === undefined || targetParts === undefined)
    return Result.ok({ base, target });
  return Result.ok(
    await alignedNotePackages({ base, target, baseParts, targetParts }),
  );
};

type AlignedNotePackagesOptions = AlignedNotePackages & {
  baseParts: NoteParts;
  targetParts: NoteParts;
};

const alignedNotePackages = async ({
  base,
  target,
  baseParts,
  targetParts,
}: AlignedNotePackagesOptions): Promise<AlignedNotePackages> => {
  const unchanged = { base, target };

  let targetMain = targetParts.mainXml;
  const targetPartXml = new Map<string, string>();
  const basePartXml = new Map<string, string>();
  for (const kind of NOTE_KINDS) {
    const revisedPart = targetParts.parts.get(kind);
    const basePart = baseParts.parts.get(kind);
    if (revisedPart === undefined || basePart === undefined) continue;
    if (
      revisedPart.notes.length > MAX_ALIGNED_NOTES ||
      basePart.notes.length > MAX_ALIGNED_NOTES
    )
      continue;
    const revisedInReferenceOrder = inReferenceOrder(
      revisedPart.notes,
      targetParts.mainXml,
      kind,
    );
    const paired = pairNotes(
      inReferenceOrder(basePart.notes, baseParts.mainXml, kind),
      revisedInReferenceOrder,
    );
    // A new id is one neither package's notes or furniture use, and a paired
    // id must not land on the revision's own furniture, which keeps its ids.
    const taken = new Set([
      ...basePart.notes.map(({ id }) => id),
      ...basePart.furniture,
      ...revisedPart.furniture,
    ]);
    if ([...paired.values()].some((id) => revisedPart.furniture.has(id)))
      continue;
    let nextId = maxOf(taken, 0) + 1;
    const ids = new Map<number, number>();
    const added = new Map<number, string>();
    for (const note of revisedPart.notes) {
      const pairedId = paired.get(note.id);
      if (pairedId !== undefined) {
        ids.set(note.id, pairedId);
        continue;
      }
      const id = nextId;
      const copy = copiedNoteOf(note, id, basePart.xml);
      // A note that cannot be copied stays unpaired, and the comparison
      // reports it, under an id the base does not use.
      if (copy !== undefined) added.set(note.id, copy);
      ids.set(note.id, id);
      nextId += 1;
    }
    if ([...ids].every(([from, to]) => from === to) && added.size === 0)
      continue;
    targetMain = renumber(targetMain, kind, "reference", ids);
    targetPartXml.set(
      revisedPart.path,
      renumber(revisedPart.xml, kind, "note", ids),
    );
    if (added.size > 0) {
      const withCopies = withAddedNotes({
        basePart,
        kind,
        added,
        revisedInReferenceOrder,
        paired,
      });
      if (withCopies === undefined) return unchanged;
      basePartXml.set(basePart.path, withCopies);
    }
  }
  if (targetPartXml.size === 0 && basePartXml.size === 0) return unchanged;

  if (targetPartXml.size > 0) {
    targetPartXml.set(targetParts.mainPath, targetMain);
  }
  // Every other entry keeps its stored bytes. A package that cannot be
  // rewritten keeps its notes' ids, as one this does not recognise does.
  const rewrite = async (
    bytes: ArrayBuffer,
    updates: ReadonlyMap<string, string>,
  ): Promise<ArrayBuffer> =>
    updates.size === 0
      ? bytes
      : (await writePackageParts(bytes, updates)).slice().buffer;
  const written = await Result.tryPromise(async () => ({
    base: await rewrite(base, basePartXml),
    target: await rewrite(target, targetPartXml),
  }));
  return written.isOk() ? written.value : unchanged;
};
