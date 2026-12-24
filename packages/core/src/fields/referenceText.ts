import { applyTextFormatSwitch } from "./expressionEvaluator";

const MAX_FIELD_INSTRUCTION_CHARS = 2048;

/** Split a field instruction into words; a quoted word loses its quotes. */
export function tokenizeInstruction(instruction: string): string[] | null {
  const tokens: string[] = [];
  let index = 0;
  while (index < instruction.length) {
    while (/\s/u.test(instruction[index] ?? "")) {
      index += 1;
    }
    if (index >= instruction.length) {
      break;
    }
    if (instruction[index] === '"') {
      const close = instruction.indexOf('"', index + 1);
      if (close === -1) {
        return null;
      }
      tokens.push(instruction.slice(index + 1, close));
      index = close + 1;
      continue;
    }
    let end = index;
    while (end < instruction.length && !/\s/u.test(instruction[end] ?? "")) {
      end += 1;
    }
    tokens.push(instruction.slice(index, end));
    index = end;
  }
  return tokens;
}

/** Bookmark names are compared without case. */
export const bookmarkKey = (name: string): string => name.toLowerCase();

const FORMATTING_ONLY: ReadonlySet<string> = new Set([
  "MERGEFORMAT",
  "CHARFORMAT",
]);
const TEXT_CASES: ReadonlySet<string> = new Set([
  "UPPER",
  "LOWER",
  "FIRSTCAP",
  "CAPS",
]);

/**
 * What a REF field asks for: the bookmarked text, the word for its position
 * (a lone `\p`), or something its text and position alone do not give.
 */
export type ReferenceRequest = {
  shows: "text" | "position" | "other";
  bookmark: string;
  textCase: string | undefined;
};

export const parseReference = (
  instruction: string,
): ReferenceRequest | undefined => {
  if (instruction.length > MAX_FIELD_INSTRUCTION_CHARS) return undefined;
  const [type, bookmark, ...rest] = tokenizeInstruction(instruction) ?? [];
  if (type?.toUpperCase() !== "REF" || !bookmark || bookmark.startsWith("\\")) {
    return undefined;
  }
  const other = { shows: "other", bookmark, textCase: undefined } as const;
  // Switches may be written together (`\h\p`), a value beside its switch.
  const words = rest.flatMap((word) => word.match(/\\[^\\]*|[^\\]+/gu) ?? []);
  let position = false;
  const cases = new Set<string>();
  for (let index = 0; index < words.length; index += 1) {
    const word = words[index]?.toUpperCase() ?? "";
    if (word === "\\H") continue;
    if (word === "\\P") {
      position = true;
      continue;
    }
    if (!word.startsWith("\\*")) return other;
    let format = word.slice(2);
    if (format === "") {
      index += 1;
      format = words[index]?.toUpperCase() ?? "";
    }
    if (TEXT_CASES.has(format)) cases.add(format);
    else if (!FORMATTING_ONLY.has(format)) return other;
  }
  if (cases.size > 1) return other;
  const [textCase] = cases;
  return { shows: position ? "position" : "text", bookmark, textCase };
};

const namesByKey = new WeakMap<
  ReadonlyMap<string, string>,
  ReadonlyMap<string, string>
>();

/** The text of the bookmark `name`, in any case; the exact name first. */
const textOfBookmark = (
  name: string,
  texts: ReadonlyMap<string, string>,
): string | undefined => {
  const exact = texts.get(name);
  if (exact !== undefined) return exact;
  let names = namesByKey.get(texts);
  if (names === undefined) {
    names = new Map([...texts].map(([key, text]) => [bookmarkKey(key), text]));
    namesByKey.set(texts, names);
  }
  return names.get(bookmarkKey(name));
};

/**
 * The text a REF field shows, for the page and for updating the field alike.
 * Undefined keeps the field's cached result: the bookmark is missing, its text
 * does not fit a field result, or the switches ask for more than its text.
 */
export const referenceText = (
  instruction: string,
  texts: ReadonlyMap<string, string>,
): string | undefined => {
  const request = parseReference(instruction);
  if (request?.shows !== "text") return undefined;
  const text = textOfBookmark(request.bookmark, texts);
  return text === undefined
    ? undefined
    : applyTextFormatSwitch(text, request.textCase);
};

export type BookmarkedField = {
  instruction: string;
  /** A locked field keeps its result, so nothing reaches through it. */
  locked: boolean;
};

export type BookmarkedText = {
  /** Every paragraph's text, joined with spaces. */
  joined: string;
  /** The text as one field result, unless one cannot hold what is there. */
  reference: string | undefined;
  /** Keys of the bookmarks whose text the fields in it repeat. */
  repeats: ReadonlySet<string>;
};

export type BookmarkedTextBuilder = {
  addText: (text: string) => void;
  /** The result a field shows. */
  addField: (field: BookmarkedField, result: string) => void;
  /** Content a field result of plain text cannot repeat: a break, a picture. */
  addUnrepeatable: () => void;
  endParagraph: () => void;
  /** Whether what is there so far may still be one field result. */
  isRepeatable: () => boolean;
  finish: () => BookmarkedText;
};

/**
 * Collects the text a bookmark covers. A field result here is one piece of
 * text, so a bookmark over several paragraphs with text, over none, or over
 * unrepeatable content has no reference text.
 */
export const createBookmarkedText = (): BookmarkedTextBuilder => {
  const paragraphs: string[] = [];
  const repeats = new Set<string>();
  let current = "";
  let currentHasText = false;
  let repeatable = true;
  const addText = (text: string) => {
    current += text;
    currentHasText ||= text.trim() !== "";
  };
  const endParagraph = () => {
    if (currentHasText) paragraphs.push(current);
    current = "";
    currentHasText = false;
  };
  return {
    addText,
    addField: ({ instruction, locked }, result) => {
      addText(result);
      const request = locked ? undefined : parseReference(instruction);
      if (request?.shows === "text") repeats.add(bookmarkKey(request.bookmark));
    },
    addUnrepeatable: () => {
      repeatable = false;
    },
    endParagraph,
    isRepeatable: () =>
      repeatable && paragraphs.length + (currentHasText ? 1 : 0) <= 1,
    finish: () => {
      endParagraph();
      const joined = paragraphs.join(" ").trim();
      return {
        joined,
        reference: repeatable && paragraphs.length === 1 ? joined : undefined,
        repeats,
      };
    },
  };
};

/**
 * The bookmarks that repeat themselves, directly or through others: the
 * members of every cycle (Tarjan's strongly connected components).
 */
const bookmarksInCycles = (
  repeats: ReadonlyMap<string, ReadonlySet<string>>,
): Set<string> => {
  type Visit = { key: string; order: number; lowest: number };
  const visits = new Map<string, Visit>();
  const component: Visit[] = [];
  const settled = new Set<string>();
  const cyclic = new Set<string>();
  const path: { visit: Visit; targets: Iterator<string, undefined> }[] = [];
  const enter = (key: string) => {
    const visit = { key, order: visits.size, lowest: visits.size };
    visits.set(key, visit);
    component.push(visit);
    path.push({ visit, targets: (repeats.get(key) ?? new Set()).values() });
  };
  for (const root of repeats.keys()) {
    if (!visits.has(root)) enter(root);
    for (let step = path.at(-1); step; step = path.at(-1)) {
      const { visit, targets } = step;
      const target = targets.next().value;
      if (target !== undefined) {
        const known = visits.get(target);
        if (target === visit.key) cyclic.add(target);
        else if (!known) {
          if (repeats.has(target)) enter(target);
        } else if (!settled.has(target)) {
          visit.lowest = Math.min(visit.lowest, known.order);
        }
        continue;
      }
      path.pop();
      const parent = path.at(-1)?.visit;
      if (parent) parent.lowest = Math.min(parent.lowest, visit.lowest);
      if (visit.lowest !== visit.order) continue;
      const members = component.splice(component.indexOf(visit));
      for (const { key } of members) {
        settled.add(key);
        if (members.length > 1) cyclic.add(key);
      }
    }
  }
  return cyclic;
};

/**
 * The text a REF field repeats for each bookmark, by name, for the page and
 * for updating fields alike. A bookmark that repeats itself has none: each
 * update would add its text to itself once more.
 */
export const referenceTextsOf = (
  bookmarks: Iterable<readonly [name: string, text: BookmarkedText]>,
): Map<string, string> => {
  const texts = new Map<string, string>();
  const repeats = new Map<string, ReadonlySet<string>>();
  for (const [name, text] of bookmarks) {
    if (text.reference === undefined) continue;
    texts.set(name, text.reference);
    if (text.repeats.size > 0) repeats.set(bookmarkKey(name), text.repeats);
  }
  if (repeats.size === 0) return texts;
  const cyclic = bookmarksInCycles(repeats);
  for (const name of [...texts.keys()]) {
    if (cyclic.has(bookmarkKey(name))) texts.delete(name);
  }
  return texts;
};
