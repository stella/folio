import { statSync } from "node:fs";
import path from "node:path";
import { stripVTControlCharacters } from "node:util";

/** A test Playwright's report lists as failed. */
export type PlaywrightFailure = {
  /** The spec file, relative to the repository. */
  file: string;
  /** The project it ran in, or null when the config names none. */
  project: string | null;
  /** Its describe blocks and title, joined as Playwright prints them. */
  title: string;
  /** The line its test starts on, for the replay only: edits move it. */
  line: number;
  message: string;
};

/** Where a report's paths are read from. */
export type PlaywrightPaths = {
  /** The repository checkout that reads the report. */
  repoRoot: string;
  /** The config's rootDir, relative to the repository: Playwright prints spec paths relative to it. */
  rootDir: string;
};

// `[project] › path:line:column › describe › title`, before the separator
// Playwright pads a header with.
const HEADER =
  /^(?:\[(?<project>[^\]]+)\] › )?(?<file>.+?):(?<line>\d+):\d+ › (?<title>.+?)(?: ─+)?$/u;
const NUMBERED_HEADER = /^ {2}\d+\) (.+)$/u;
const SUMMARY_COUNT =
  /^ {2}\d+ (failed|interrupted|flaky|skipped|did not run|passed)\b/u;
const SUMMARY_ENTRY = /^ {4}(\S.*)$/u;
// Where a failure's message ends: its source snippet, stack, context file,
// attachments or a retry.
const MESSAGE_END =
  /^(?:>?\s*\d+ \||at |Error Context: |attachment #\d+|Retry #\d+)/u;
const MESSAGE_LINES = 20;
// A host path, alone or in a file URL: not part of a web URL or of a longer
// path.
const ABSOLUTE_PATH =
  /(?:(?<=file:\/\/)(?:\/?[A-Za-z]:)?|(?<![\w:/.@+-])(?:[A-Za-z]:)?)(?:[\\/][\w.@+-]+){2,}/gu;

/** A printed path in the config's rootDir, as the repository names it. */
export const repositoryPath = (
  printed: string,
  { rootDir }: Pick<PlaywrightPaths, "rootDir">,
): string =>
  path.posix.normalize(path.posix.join(rootDir, printed.replaceAll("\\", "/")));

/**
 * A host path's segments with `..` resolved. A drive, lowercased, is the
 * first segment, so paths on different drives never share a checkout.
 */
const segmentsOf = (printed: string): string[] => {
  const slashed = printed.replaceAll("\\", "/");
  // A file URL puts a slash before the drive.
  const drive = /^\/?([A-Za-z]:)/u.exec(slashed);
  const rest = path.posix
    .normalize(drive === null ? slashed : slashed.slice(drive[0].length))
    .split("/")
    .filter((segment) => segment !== "");
  return drive === null ? rest : [(drive[1] ?? "").toLowerCase(), ...rest];
};

/**
 * The directory a host path names a repository file under: what is left
 * before its longest tail of at least two segments that is a file in the
 * repository. Never the filesystem root, nor inside installed packages.
 */
const checkoutOf = (
  segments: readonly string[],
  repoRoot: string,
): string | undefined => {
  if (segments.includes("node_modules")) return undefined;
  for (let start = 1; start <= segments.length - 2; start += 1) {
    const stat = statSync(path.join(repoRoot, ...segments.slice(start)), {
      throwIfNoEntry: false,
    });
    if (stat?.isFile()) return segments.slice(0, start).join("/");
  }
  return undefined;
};

/**
 * Names a report's host paths the same on every host. The checkouts are the
 * directories the report's paths name repository files under; a path in one
 * is named from the repository, even for a file a run did not leave there.
 * Any other host path, such as a temporary file, keeps only its name.
 */
export const hostPathNames = (
  log: string,
  repoRoot: string,
): ((text: string) => string) => {
  const printedPaths = new Set(
    Array.from(log.matchAll(ABSOLUTE_PATH), ([printed]) => printed),
  );
  const checkouts = new Set<string>();
  const checkoutIn = (segments: readonly string[]): number | undefined => {
    for (let end = segments.length; end >= 1; end -= 1)
      if (checkouts.has(segments.slice(0, end).join("/"))) return end;
    return undefined;
  };
  for (const printed of printedPaths) {
    const segments = segmentsOf(printed);
    if (checkoutIn(segments) !== undefined) continue;
    const checkout = checkoutOf(segments, repoRoot);
    if (checkout !== undefined) checkouts.add(checkout);
  }
  return (text) =>
    text.replaceAll(ABSOLUTE_PATH, (printed) => {
      const segments = segmentsOf(printed);
      const end = checkoutIn(segments);
      if (end === undefined) return `<host>/${segments.at(-1) ?? ""}`;
      return segments.slice(end).join("/") || ".";
    });
};

type Header = Omit<PlaywrightFailure, "message">;

const headerOf = (
  text: string,
  paths: Pick<PlaywrightPaths, "rootDir">,
): Header | null => {
  const groups = HEADER.exec(text)?.groups;
  if (groups === undefined) return null;
  const { project, file = "", line = "", title = "" } = groups;
  return {
    file: repositoryPath(file, paths),
    project: project ?? null,
    title,
    line: Number(line),
  };
};

/**
 * The tests a Playwright report lists as failed, with the message of each
 * one's first error. The summary after the run says which tests failed; the
 * numbered failure above it gives the message, under a header that may add
 * the failing step to the title. A flaky or interrupted test is not filed.
 */
export const playwrightFailures = (
  log: string,
  paths: PlaywrightPaths,
): PlaywrightFailure[] => {
  const lines = log
    .split(/\r?\n/u)
    .map((line) => stripVTControlCharacters(line).trimEnd());
  const messages: { header: string; message: string }[] = [];
  const failed: string[] = [];
  let block: { header: string; lines: string[]; ended: boolean } | undefined;
  let summary: string | undefined;
  const closeBlock = () => {
    if (block !== undefined)
      messages.push({ header: block.header, message: block.lines.join("\n") });
    block = undefined;
  };
  for (const text of lines) {
    const numbered = NUMBERED_HEADER.exec(text);
    if (numbered !== null) {
      closeBlock();
      summary = undefined;
      block = { header: numbered[1] ?? "", lines: [], ended: false };
      continue;
    }
    const count = SUMMARY_COUNT.exec(text);
    if (count !== null) {
      closeBlock();
      summary = count[1];
      continue;
    }
    if (summary !== undefined) {
      const entry = SUMMARY_ENTRY.exec(text);
      if (entry === null) summary = undefined;
      else if (summary === "failed") failed.push(entry[1] ?? "");
      continue;
    }
    if (block === undefined || block.ended) continue;
    const trimmed = text.trim();
    if (trimmed === "" || /^─+$/u.test(trimmed)) continue;
    if (MESSAGE_END.test(trimmed) || block.lines.length >= MESSAGE_LINES) {
      block.ended = true;
      continue;
    }
    block.lines.push(trimmed);
  }
  closeBlock();
  if (failed.length === 0) return [];
  const named = hostPathNames(lines.join("\n"), paths.repoRoot);
  const seen = new Set<string>();
  return failed.flatMap((entry) => {
    const title = entry.replace(/ ─+$/u, "");
    const header = headerOf(title, paths);
    if (header === null) return [];
    const key = `${header.project ?? ""}\0${header.file}\0${header.title}`;
    if (seen.has(key)) return [];
    seen.add(key);
    // The numbered header is the summary's, perhaps with the failing step.
    const message = messages.find(
      (candidate) =>
        candidate.header === title ||
        candidate.header.startsWith(`${title} ›`) ||
        candidate.header.startsWith(`${title} ─`),
    )?.message;
    return [
      {
        ...header,
        message:
          message === undefined || message === ""
            ? `${header.title} failed`
            : named(message),
      },
    ];
  });
};
