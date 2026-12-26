import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { unzipDocx } from "@stll/folio-core/docx/unzip";

import {
  openReviewer,
  toArrayBuffer,
} from "./consumer-scenarios/support/documents.ts";
import {
  type AppliedOperation,
  coreBatch,
  type Operation,
  randomOperation,
} from "./consumer-scenarios/support/operations.ts";
import {
  assertRequestedOutcome,
  capture,
  type Pre,
  resolvedState,
  type Row,
  rowsOf,
} from "./consumer-scenarios/support/oracle.ts";
import { createRandom } from "./consumer-scenarios/support/random.ts";
import { signatureOfPackage } from "./consumer-scenarios/support/structure-package.ts";
import {
  describeMismatches,
  diffStructure,
} from "./consumer-scenarios/support/structure-signature.ts";
import { blocksOfStory } from "./consumer-scenarios/support/targets.ts";
import {
  type EditFailure,
  editModes,
  type EditStep,
  editSteps,
  type EditWorkerResult,
} from "./corpus-edit-fuzz-contract.ts";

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

const sdkErrors = (bytes: Uint8Array): string[] => {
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
    return report.errors.filter(
      (error): error is string => typeof error === "string",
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

const sameBytes = (left: Uint8Array, right: Uint8Array): boolean =>
  left.length === right.length &&
  left.every((byte, index) => byte === right[index]);

const allowedParts = (operation: Operation): ReadonlySet<string> => {
  const common = ["word/document.xml", "docProps/core.xml"];
  switch (operation.type) {
    case "commentOnRange":
      return new Set([
        ...common,
        "word/comments.xml",
        "word/_rels/document.xml.rels",
        "[Content_Types].xml",
      ]);
    default:
      return new Set([
        ...common,
        ...(operation["numbering"]
          ? [
              "word/numbering.xml",
              "word/_rels/document.xml.rels",
              "[Content_Types].xml",
            ]
          : []),
      ]);
  }
};

const localityProblems = async (
  control: Uint8Array,
  edited: Uint8Array,
  operation: Operation,
): Promise<string[]> => {
  const before = await partsOf(control);
  const after = await partsOf(edited);
  const allowed = allowedParts(operation);
  const changed: string[] = [];
  for (const name of new Set([...before.keys(), ...after.keys()])) {
    if (allowed.has(name)) continue;
    const left = before.get(name);
    const right = after.get(name);
    if (!left || !right || !sameBytes(left, right)) changed.push(name);
  }
  return changed.sort();
};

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
): Promise<EditFailure[]> => {
  const found: EditFailure[] = [];
  const stop = (terminal: EditFailure): EditFailure[] => [...found, terminal];
  const reviewer = await openReviewer(original);
  const control = new Uint8Array(await reviewer.toBuffer());
  for (const [index, { mode, operation }] of steps.entries()) {
    try {
      const pre = await capture(reviewer, mode);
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
      if (!applied) continue;
      if (index === 0 && mode === "direct") {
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
        });
        const before = await resolvedState({
          bytes: original,
          resolution: "reject",
          scope,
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
        const newErrors = compareSdk(originalSdk, sdkErrors(saved));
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
): Promise<string> => {
  const options = { comments: false };
  const want = await signatureOfPackage(original, "reject", options);
  const edited = diffStructure(
    want,
    await signatureOfPackage(saved, "reject", options),
  );
  if (edited.length > 0) return `edited: ${describeMismatches(edited)}`;
  const resolved = diffStructure(
    want,
    await signatureOfPackage(rejected, "reject", options),
  );
  return resolved.length > 0 ? `rejected: ${describeMismatches(resolved)}` : "";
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
      const replay = (await runSteps(original, candidate, originalSdk)).find(
        ({ signature }) => signature === found.signature,
      );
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
  try {
    await openReviewer(original);
  } catch {
    return { status: "unparsed", attempts: 0, failures: [] };
  }
  const failures: EditFailure[] = [];
  let originalSdk: string[] | null = null;
  if (!skipSdk) {
    try {
      originalSdk = sdkErrors(original);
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
    const reviewer = await openReviewer(original);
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
      for (const found of await runSteps(original, steps, originalSdk)) {
        // oxlint-disable-next-line no-await-in-loop -- each finding shrinks against the same original
        const shrunk = await shrink(original, found, originalSdk);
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
    originalSdk = sdkErrors(original);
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
