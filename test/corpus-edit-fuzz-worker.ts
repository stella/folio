import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { unzipDocx } from "@stll/folio-core/docx/unzip";

import {
  refreshedDisplay,
  repeatedDisplays,
} from "./consumer-scenarios/support/bound-text";
import {
  openReviewer,
  toArrayBuffer,
} from "./consumer-scenarios/support/documents";
import {
  type AppliedOperation,
  coreBatch,
  type Operation,
  randomOperation,
} from "./consumer-scenarios/support/operations";
import {
  assertRequestedOutcome,
  capture,
  pointCommentIdsOf,
  type Pre,
  resolvedState,
  type ResolvedStateCache,
  type Row,
  rowsOf,
} from "./consumer-scenarios/support/oracle";
import { createRandom } from "./consumer-scenarios/support/random";
import {
  readStories,
  rejectedEditSignature,
} from "./consumer-scenarios/support/structure-package";
import {
  describeMismatches,
  diffStructure,
  isW,
  parseXml,
  wAttr,
  type XmlNode,
} from "./consumer-scenarios/support/structure-signature";
import { blocksOfStory } from "./consumer-scenarios/support/targets";
import {
  type EditFailure,
  editModes,
  type EditStep,
  editSteps,
  type EditWorkerResult,
} from "./corpus-edit-fuzz-contract";
import { unrelatedPartChanges } from "./corpus-edit-fuzz-locality";

const TYPES = [
  "replaceInBlock",
  "insertAfterBlock",
  "deleteBlock",
  "splitBlock",
  "mergeBlockWithNext",
  "formatRange",
  "commentOnRange",
  "insertTableRow",
  "deleteTableRow",
] as const;

const messageOf = (error: unknown): string =>
  error instanceof Error ? error.message : String(error);
const sdkDll = path.resolve(
  import.meta.dir,
  "../packages/core/scripts/differential/dotnet/bin/Release/net8.0/OpenXmlProjector.dll",
);

const sdkWidth =
  /^Schema Sch_AttributeValueDataTypeDetailed at (\/w:document\[1\](?:\/w:\w+\[\d+\])+\/w:rPr\[1\]\/w:w\[1\]): The attribute 'http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main:val' has invalid value '(0*(?:600|[0-5]?\d?\d)%)'\. The string '\2' is not a valid 'http:\/\/www\.w3\.org\/2001\/XMLSchema:integer' value\.$/u;
const sdkSmartTag =
  /^Schema Sch_InvalidElementContentExpectingComplex at (\/w:document\[1\](?:\/w:\w+\[\d+\])+\/w:del\[\d+\]): The element has invalid child element 'http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main:smartTag'\./u;

export const checkedSdkErrors = async (
  bytes: Uint8Array,
  errors: string[],
): Promise<string[]> => {
  if (!errors.some((e) => sdkWidth.test(e) || sdkSmartTag.test(e)))
    return errors;
  const root = parseXml((await readStories(bytes)).document);
  const strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
  return errors.filter((error) => {
    const width = sdkWidth.exec(error);
    const elementPath = (width ?? sdkSmartTag.exec(error))?.[1];
    if (!elementPath) return true;
    let node: XmlNode = root;
    for (const [, name, index] of elementPath.matchAll(
      /\/w:(\w+)\[(\d+)\]/gu,
    )) {
      if (!name) return true;
      const next: XmlNode | undefined = node.kids.filter((child) =>
        isW(child, name),
      )[Number(index) - 1];
      if (!next || (width && next.namespaceUri !== strict)) return true;
      node = next;
    }
    // Strict ST_TextScalePercent requires the suffix the SDK integer check rejects.
    if (width) return wAttr(node, "val") !== width[2];
    // EG_ContentRunContent permits a smart tag directly in a deleted run group.
    return !node.kids.some((child) => isW(child, "smartTag"));
  });
};

const sdkErrors = (bytes: Uint8Array): Promise<string[]> => {
  const directory = mkdtempSync(path.join(tmpdir(), "folio-edit-fuzz-"));
  try {
    const file = path.join(directory, "document.docx");
    writeFileSync(file, bytes);
    const result = spawnSync("dotnet", [sdkDll, "validate-all", file], {
      encoding: "utf8",
      timeout: 30_000,
      maxBuffer: 64 * 1024 * 1024,
    });
    if (result.error || result.status !== 0) {
      throw new Error(
        `Open XML SDK validator failed: ${result.error?.message ?? result.stderr.trim()}`,
      );
    }
    const report: unknown = JSON.parse(result.stdout);
    if (
      typeof report !== "object" ||
      report === null ||
      !("errors" in report) ||
      !Array.isArray(report.errors)
    ) {
      throw new Error("Open XML SDK validator returned an invalid report");
    }
    return checkedSdkErrors(
      bytes,
      report.errors.filter(
        (error): error is string => typeof error === "string",
      ),
    );
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
};

const partsOf = async (bytes: Uint8Array): Promise<Map<string, Uint8Array>> => {
  const raw = await unzipDocx(toArrayBuffer(bytes), { extractAllXml: true });
  return new Map(
    await Promise.all(
      raw.originalZip
        .entries()
        .map((archiveEntry) => [archiveEntry.path, archiveEntry] as const)
        .map(async ([name, file]) => [name, await file.bytes()] as const),
    ),
  );
};

const localityProblems = async (
  control: Uint8Array,
  edited: Uint8Array,
  operation: Operation,
): Promise<string[]> =>
  unrelatedPartChanges(
    await partsOf(control),
    await partsOf(edited),
    operation,
  );

/**
 * An edit moves what follows it, so an error the source already had reads with
 * another element index in its path. It is the same error: only a path's
 * indexes are dropped, and a count above the source's still reads as new.
 */
const withoutPathIndexes = (error: string): string =>
  error.replaceAll(/(?<=[\w)])\[\d+\]/gu, "");

export const compareSdk = (
  original: readonly string[],
  saved: readonly string[],
): string[] => {
  const known = new Map<string, number>();
  for (const error of original) {
    const key = withoutPathIndexes(error);
    known.set(key, (known.get(key) ?? 0) + 1);
  }
  return saved.filter((error) => {
    const key = withoutPathIndexes(error);
    const remaining = known.get(key) ?? 0;
    if (remaining === 0) return true;
    known.set(key, remaining - 1);
    return false;
  });
};

const saveAndReopen = async (
  reviewer: Awaited<ReturnType<typeof openReviewer>>,
): Promise<{
  saved: Uint8Array;
  reopened: Awaited<ReturnType<typeof openReviewer>>;
}> => {
  const before = reviewer
    .getContent()
    .map(({ text, kind }) => ({ text, kind }));
  const saved = new Uint8Array(await reviewer.toBuffer());
  const reopened = await openReviewer(saved);
  const after = reopened.getContent().map(({ text, kind }) => ({ text, kind }));
  if (JSON.stringify(before) !== JSON.stringify(after)) {
    throw new Error("saved package reopens to different blocks");
  }
  return { saved, reopened };
};

/** Check the package a reader will open, including changes invisible to block text. */
type SavedOutcomeArgs = {
  reopened: Awaited<ReturnType<typeof openReviewer>>;
  pre: Pre;
  operation: AppliedOperation;
  applied: boolean;
  context: string;
};

export const assertSavedOutcome = ({
  reopened,
  pre,
  operation,
  applied,
  context,
}: SavedOutcomeArgs): Promise<string[]> =>
  assertRequestedOutcome(
    reopened,
    pre,
    { applied: applied ? [operation] : [] },
    context,
  );

type OriginalCache = {
  structureSignature?: Promise<
    Awaited<ReturnType<typeof rejectedEditSignature>>
  >;
  parts?: Promise<Awaited<ReturnType<typeof partsOf>>>;
  resolvedStates?: ResolvedStateCache;
};

/**
 * Every finding of these steps, in step order.
 *
 * An oracle gap is what the model cannot predict, not a defect, so it is
 * recorded and the steps go on: stopping there left every later step of the
 * document unchecked. Any other finding ends the run, as the document past it
 * is no longer the one the steps were drawn for.
 */
export const runSteps = async (
  original: Uint8Array,
  steps: readonly EditStep[],
  originalSdk: readonly string[] | null,
  cache: OriginalCache = {},
): Promise<EditFailure[]> => {
  const found: EditFailure[] = [];
  const stop = (terminal: EditFailure): EditFailure[] => [...found, terminal];
  const reviewer = await openReviewer(original);
  const control =
    steps[0]?.mode === "direct"
      ? new Uint8Array(await reviewer.toBuffer())
      : undefined;
  const resolvedStates = (cache.resolvedStates ??= new Map());
  let lastSaved: Uint8Array | undefined = control;
  let pointCommentIds: ReadonlySet<number> | undefined;
  for (const [index, { mode, operation }] of steps.entries()) {
    try {
      if (pointCommentIds === undefined && reviewer.getComments().length > 0) {
        pointCommentIds = await pointCommentIdsOf(original);
      }
      const pre = await capture(reviewer, mode, {
        resolvedStates,
        ...(pointCommentIds ? { pointCommentIds } : {}),
        ...(lastSaved ? { savedBytes: lastSaved } : {}),
      });
      if (
        operation.type === "replaceInBlock" &&
        pre.numberingSource.type === "package" &&
        pre.rows.some(
          (row) =>
            row.id !== operation["blockId"] &&
            row.text.includes(String(operation["find"])),
        )
      ) {
        const updates = repeatedDisplays(
          (await readStories(pre.numberingSource.bytes)).document,
          operation,
        );
        pre.rows = pre.rows.map((row) => {
          const update = updates.get(row.id);
          if (!update || row.text.split(update.before).length !== 2) return row;
          return {
            ...row,
            text: row.text.replace(update.before, () => update.after),
          };
        });
      }
      const batch = coreBatch([operation], mode);
      const normalizedOperation = batch.operations.at(0);
      if (normalizedOperation === undefined)
        throw new Error("A one-operation batch has no normalized operation");
      let result: ReturnType<typeof reviewer.applyDocumentOperations>;
      try {
        result = reviewer.applyDocumentOperations(batch as never, {
          undefinedReferences: "refuse",
        });
      } catch (error) {
        return stop(
          failure(
            "throw",
            operation.type,
            "a typed issue or applied receipt",
            messageOf(error),
            steps.slice(0, index + 1),
          ),
        );
      }
      const applied = result.applied.length > 0;
      let saved: Uint8Array;
      let reopened: Awaited<ReturnType<typeof openReviewer>>;
      try {
        ({ saved, reopened } = await saveAndReopen(reviewer));
      } catch (error) {
        return stop(
          failure(
            "reopen",
            operation.type,
            "saved package reopens to the edited view",
            messageOf(error),
            steps.slice(0, index + 1),
          ),
        );
      }
      try {
        const gaps = await assertSavedOutcome({
          reopened,
          pre,
          operation: normalizedOperation,
          applied,
          context: `edit ${index}`,
        });
        if (applied && gaps.length > 0) {
          found.push(
            failure(
              "oracle-gap",
              operation.type,
              "requested outcome is modelled",
              gaps.join("; "),
              steps.slice(0, index + 1),
            ),
          );
        }
      } catch (error) {
        return stop(
          failure(
            "outcome",
            operation.type,
            "requested outcome after save and reopen",
            messageOf(error),
            steps.slice(0, index + 1),
          ),
        );
      }
      lastSaved = saved;
      if (!applied) continue;
      if (index === 0 && mode === "direct" && control !== undefined) {
        const changed = await localityProblems(control, saved, operation);
        if (changed.length > 0) {
          return stop(
            failure(
              "locality",
              operation.type,
              "unrelated package parts byte-identical to control save",
              changed.join(", "),
              steps.slice(0, index + 1),
            ),
          );
        }
      }
      if (mode === "tracked-changes") {
        const scope = { type: "document", story: { type: "main" } } as const;
        const rejected = await resolvedState({
          bytes: saved,
          resolution: "reject",
          scope,
          cache: resolvedStates,
        });
        const before = await resolvedState({
          bytes: original,
          resolution: "reject",
          scope,
          cache: resolvedStates,
        });
        if (
          JSON.stringify(placed(rowsOf(await openReviewer(rejected.bytes)))) !==
          JSON.stringify(placed(before.rows))
        ) {
          return stop(
            failure(
              "reject",
              operation.type,
              "reject-all equals original text and table placement",
              "rejected text or table placement differs",
              steps.slice(0, index + 1),
            ),
          );
        }
        // The same law on raw XML, with no part of the resolver: both sides
        // above went through it, so a shared misread would pass there.
        const structural = await rejectedStructureProblems(
          original,
          saved,
          rejected.bytes,
          cache,
        );
        if (structural !== "") {
          return stop(
            failure(
              "structure",
              operation.type,
              "rejecting every change restores the original structure (raw XML)",
              structural,
              steps.slice(0, index + 1),
            ),
          );
        }
      }
      if (originalSdk) {
        const newErrors = compareSdk(originalSdk, await sdkErrors(saved));
        if (newErrors.length > 0) {
          return stop(
            failure(
              "schema",
              operation.type,
              "no new Open XML SDK errors",
              newErrors.slice(0, 3).join(" | "),
              steps.slice(0, index + 1),
            ),
          );
        }
      }
    } catch (error) {
      return stop(
        failure(
          "throw",
          operation.type,
          "operation and checks complete without throwing",
          messageOf(error),
          steps.slice(0, index + 1),
        ),
      );
    }
  }
  return found;
};

/** Each row's text and where it sits: body, or which table, row and cell. */
const placed = (rows: readonly Row[]) =>
  rows.map(({ text, table }) => ({ text, table: table ?? null }));

/**
 * What differs between the original's structure with every change rejected,
 * read from its XML, and that of the edited package (read the same way) and
 * of the package folio's reject-all wrote. Comments are left out: a comment
 * operation adds one on purpose, and rejecting changes keeps it.
 */
export const rejectedStructureProblems = async (
  original: Uint8Array,
  saved: Uint8Array,
  rejected: Uint8Array,
  cache: OriginalCache = {},
): Promise<string> => {
  cache.structureSignature ??= rejectedEditSignature(original);
  const want = await cache.structureSignature;
  let source: Awaited<ReturnType<typeof partsOf>> | undefined;
  for (const [label, bytes] of [
    ["edited", saved],
    ["rejected", rejected],
  ] as const) {
    const got = await rejectedEditSignature(bytes);
    const problems = diffStructure(want, got);
    if (!problems.length) continue;
    cache.parts ??= partsOf(original);
    source ??= await cache.parts;
    const updated = refreshedDisplay(source, await partsOf(bytes));
    if (
      updated &&
      !diffStructure(await rejectedEditSignature(original, updated), got).length
    )
      continue;
    return label + ": " + describeMismatches(problems);
  }
  return "";
};

const failure = (
  kind: string,
  type: string,
  expected: string,
  observed: string,
  operations: readonly EditStep[],
): EditFailure => {
  let category = "result";
  if (kind === "outcome") {
    if (observed.includes("block texts differ")) category = "text";
    else if (observed.includes("comment")) category = "comment";
    else category = "other";
  } else if (kind === "locality") {
    category = "parts";
  } else if (kind === "structure") {
    category = observed.startsWith("edited") ? "edited" : "rejected";
  }
  const digest = createHash("sha256").update(observed).digest("hex");
  return {
    class: kind,
    signature: `${kind}:${type}:${category}`,
    expected,
    observed: `${category} mismatch (diagnostic SHA-256 ${digest})`,
    operations: [...operations],
  };
};

const shrink = async (
  original: Uint8Array,
  found: EditFailure,
  originalSdk: readonly string[] | null,
  cache: OriginalCache,
): Promise<EditFailure> => {
  const count = found.operations.length;
  const masks = Array.from(
    { length: (1 << count) - 2 },
    (_, index) => index + 1,
  ).sort(
    (left, right) =>
      left.toString(2).replaceAll("0", "").length -
        right.toString(2).replaceAll("0", "").length || left - right,
  );
  for (const mask of masks) {
    const candidate = found.operations.filter(
      (_, index) => (mask & (1 << index)) !== 0,
    );
    try {
      // oxlint-disable-next-line no-await-in-loop -- try shorter subsequences first, preserving request order
      const replay = (
        await runSteps(original, candidate, originalSdk, cache)
      ).find(({ signature }) => signature === found.signature);
      if (replay) return replay;
    } catch {
      // A removed setup operation can make a later target inapplicable.
    }
  }
  return found;
};

export const runEditWorker = async (
  pathToDocx: string,
  seed: number,
  skipSdk: boolean,
): Promise<EditWorkerResult> => {
  const original = new Uint8Array(await Bun.file(pathToDocx).arrayBuffer());
  let initialReviewer: Awaited<ReturnType<typeof openReviewer>> | undefined;
  try {
    initialReviewer = await openReviewer(original);
  } catch {
    return { status: "unparsed", attempts: 0, failures: [] };
  }
  const failures: EditFailure[] = [];
  const cache: OriginalCache = {};
  let originalSdk: string[] | null = null;
  if (!skipSdk) {
    try {
      originalSdk = await sdkErrors(original);
    } catch (error) {
      failures.push(
        failure(
          "sdk-original",
          "document",
          "Open XML SDK validates the original package",
          messageOf(error),
          [],
        ),
      );
    }
  }
  let attempts = 0;
  const seen = new Set<string>();
  for (const mode of editModes) {
    const random = createRandom(
      seed ^ (mode === "direct" ? 0x1234abcd : 0x5678ef01),
    );
    const reviewer = initialReviewer ?? (await openReviewer(original));
    initialReviewer = undefined;
    const steps: EditStep[] = [];
    for (let index = 0; index < 3; index += 1) {
      const operation = randomOperation(blocksOfStory(reviewer), mode, random, {
        types: TYPES,
      });
      if (!operation) break;
      steps.push({ mode, operation });
      attempts += 1;
      try {
        reviewer.applyDocumentOperations(
          coreBatch([operation], mode) as never,
          {
            undefinedReferences: "refuse",
          },
        );
      } catch {
        break;
      }
    }
    if (steps.length > 0) {
      for (const found of await runSteps(original, steps, originalSdk, cache)) {
        // oxlint-disable-next-line no-await-in-loop -- each finding shrinks against the same original
        const shrunk = await shrink(original, found, originalSdk, cache);
        // Two findings of one run can shrink to the same case; it is one case.
        const key = JSON.stringify([
          shrunk.signature,
          shrunk.expected,
          shrunk.operations,
        ]);
        if (seen.has(key)) continue;
        seen.add(key);
        failures.push(shrunk);
      }
    }
  }
  return { status: "parsed", attempts, failures };
};

/** A replay answers with the finding that ended it, or else its first gap. */
const mostSevere = (found: readonly EditFailure[]): EditFailure | null =>
  found.find(({ class: kind }) => kind !== "oracle-gap") ?? found.at(0) ?? null;

export const replayEditCase = async (
  pathToDocx: string,
  steps: readonly EditStep[],
  skipSdk: boolean,
): Promise<EditFailure | null> => {
  const original = new Uint8Array(await Bun.file(pathToDocx).arrayBuffer());
  if (skipSdk) return mostSevere(await runSteps(original, steps, null));
  let originalSdk: string[];
  try {
    originalSdk = await sdkErrors(original);
  } catch (error) {
    return failure(
      "sdk-original",
      "document",
      "Open XML SDK validates the original package",
      messageOf(error),
      [],
    );
  }
  return mostSevere(await runSteps(original, steps, originalSdk));
};

if (import.meta.main) {
  const command = process.argv[2];
  const document = process.argv[3];
  if (!document) throw new Error("edit worker requires a document path");
  if (command === "worker") {
    const seed = Number(process.argv[4]);
    if (!Number.isSafeInteger(seed))
      throw new Error("edit worker requires a numeric seed");
    const result = await runEditWorker(
      document,
      seed,
      process.argv.includes("--skip-sdk"),
    );
    process.stdout.write(`${JSON.stringify(result)}\n`);
  } else if (command === "replay") {
    const operations = process.argv[4];
    if (!operations)
      throw new Error("edit worker replay requires operations JSON");
    const result = await replayEditCase(
      document,
      editSteps.parse(JSON.parse(operations)),
      process.argv.includes("--skip-sdk"),
    );
    process.stdout.write(`${JSON.stringify(result)}\n`);
  } else {
    throw new Error(`unknown edit worker command ${command}`);
  }
}
