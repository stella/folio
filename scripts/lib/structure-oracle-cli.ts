/**
 * The structure oracle through the CLI entry points users run:
 * `folio accept|reject <doc> --all --allow-repack` and `folio compare`.
 *
 * `checkMutatedDocument` is the unit a fuzz campaign calls: it injects
 * editor-shaped tracked changes into a document (seeded), writes the two
 * endpoints by construction, and checks accept-all, reject-all and the
 * compare round trip against them with the raw-XML structure reader.
 */

import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import { runFolioCli } from "../../packages/cli/src/cli";
import { createRandom } from "../../test/consumer-scenarios/support/random.ts";
import {
  mutateStories,
  type MutationOptions,
} from "../../test/consumer-scenarios/support/structure-mutators.ts";
import {
  checkRedline,
  checkResolution,
  hasTrackedMarkup,
  readStories,
  signatureOfPackage,
  writeStories,
} from "../../test/consumer-scenarios/support/structure-package.ts";
import {
  describeMismatches,
  diffStructure,
  type StoryParts,
  type StructureMismatch,
} from "../../test/consumer-scenarios/support/structure-signature.ts";

export type CliRun = { code: number; stdout: string; stderr: string };

const folio = async (args: readonly string[], cwd: string): Promise<CliRun> => {
  let stdout = "";
  let stderr = "";
  const code = await runFolioCli([...args, "--output", "json"], {
    stdout: (text) => {
      stdout += text;
    },
    stderr: (text) => {
      stderr += text;
    },
    readStdin: () => Promise.resolve(""),
    isTTY: false,
    env: { FOLIO_AUTHOR: "Structure Oracle" },
    cwd,
  });
  return { code, stdout, stderr };
};

const withDirectory = async <T>(
  body: (directory: string) => Promise<T>,
): Promise<T> => {
  const directory = await mkdtemp(path.join(tmpdir(), "structure-oracle-"));
  try {
    return await body(directory);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
};

export type CliOutput =
  | { kind: "written"; bytes: Uint8Array; run: CliRun }
  | { kind: "refused"; run: CliRun };

/** `folio accept|reject <doc> --all --allow-repack`, in process. */
export const cliResolve = (
  input: Uint8Array,
  action: "accept" | "reject",
): Promise<CliOutput> =>
  withDirectory(async (directory) => {
    const source = path.join(directory, "in.docx");
    const output = path.join(directory, "out.docx");
    await writeFile(source, input);
    const run = await folio(
      [
        action,
        source,
        "--all",
        "-o",
        output,
        "--no-expect-version",
        "--allow-repack",
      ],
      directory,
    );
    if (run.code !== 0) return { kind: "refused", run };
    return {
      kind: "written",
      bytes: new Uint8Array(await readFile(output)),
      run,
    };
  });

/** `folio compare <original> <revised> -o <redline>`, in process. */
export const cliCompare = (
  original: Uint8Array,
  revised: Uint8Array,
): Promise<CliOutput> =>
  withDirectory(async (directory) => {
    const left = path.join(directory, "original.docx");
    const right = path.join(directory, "revised.docx");
    const output = path.join(directory, "redline.docx");
    await writeFile(left, original);
    await writeFile(right, revised);
    const run = await folio(
      ["compare", left, right, "-o", output, "--no-expect-version"],
      directory,
    );
    if (run.code !== 0) return { kind: "refused", run };
    return {
      kind: "written",
      bytes: new Uint8Array(await readFile(output)),
      run,
    };
  });

export type StructureVerdict =
  /** The output has the expected structure. */
  | "match"
  /** The output was written with another structure: a finding. */
  | "mismatch"
  /** The CLI refused and wrote nothing (no finding by itself). */
  | "refused"
  /** The check could not run: a reader or mutator failure, not a verdict. */
  | "unverifiable";

export type StructureFinding = {
  transform:
    "accept" | "reject" | "compare-accept" | "compare-reject" | "mutation";
  verdict: StructureVerdict;
  detail: string;
  /** Output kept tracked markup after resolving everything. */
  pending?: boolean;
};

export type MutatedCheck = {
  seed: number;
  features: Record<string, number>;
  findings: StructureFinding[];
  /** The packages, for minimising a finding. */
  packages?: { markup: Uint8Array; accepted: Uint8Array; rejected: Uint8Array };
};

const verdictOf = (
  mismatches: readonly StructureMismatch[],
): StructureVerdict => (mismatches.length === 0 ? "match" : "mismatch");

const hasTrackedStoryMarkup = ({ document, footnotes, endnotes }: StoryParts) =>
  [document, footnotes, endnotes].some(
    (xml) => typeof xml === "string" && hasTrackedMarkup(xml),
  );

const errorText = (error: unknown): string =>
  error instanceof Error ? error.message : String(error);

/**
 * Mutate `bytes` with `seed`, then check accept-all, reject-all and the
 * compare round trip through the CLI. Every transform yields one finding
 * row with its verdict; nothing throws for a defect.
 */
export const checkMutatedDocument = async (
  bytes: Uint8Array,
  seed: number,
  options: MutationOptions & {
    transforms?: readonly ("accept" | "reject" | "compare")[];
    keepPackages?: boolean;
  } = {},
): Promise<MutatedCheck> => {
  const transforms = options.transforms ?? ["accept", "reject", "compare"];
  let stories: Awaited<ReturnType<typeof readStories>>;
  let mutated: ReturnType<typeof mutateStories>;
  try {
    stories = await readStories(bytes);
    mutated = mutateStories(stories, createRandom(seed), options);
  } catch (error) {
    return {
      seed,
      features: {},
      findings: [
        {
          transform: "mutation",
          verdict: "unverifiable",
          detail: errorText(error),
        },
      ],
    };
  }
  if (Object.keys(mutated.features).length === 0)
    return { seed, features: {}, findings: [] };
  const markup = await writeStories(bytes, stories.paths, mutated.markup);
  const accepted = await writeStories(bytes, stories.paths, mutated.accepted);
  const rejected = await writeStories(bytes, stories.paths, mutated.rejected);
  const findings: StructureFinding[] = [];
  // Two derivations of each endpoint, both independent of folio: the
  // reader's view rules on the markup, and the mutator's construction.
  for (const view of ["accept", "reject"] as const) {
    const endpoint = view === "accept" ? accepted : rejected;
    try {
      const disagreement = diffStructure(
        // oxlint-disable-next-line no-await-in-loop -- two views, read in turn
        await signatureOfPackage(endpoint, view),
        // oxlint-disable-next-line no-await-in-loop -- two views, read in turn
        await signatureOfPackage(markup, view),
      );
      if (disagreement.length > 0)
        findings.push({
          transform: "mutation",
          verdict: "unverifiable",
          detail: `oracle disagrees with the mutator (${view}): ${describeMismatches(disagreement)}`,
        });
    } catch (error) {
      findings.push({
        transform: "mutation",
        verdict: "unverifiable",
        detail: errorText(error),
      });
    }
  }
  if (findings.length > 0)
    return {
      seed,
      features: mutated.features,
      findings,
      ...(options.keepPackages
        ? { packages: { markup, accepted, rejected } }
        : {}),
    };
  // Section breaks and drawings can be added to both endpoints without
  // creating any tracked changes. There is nothing for either write to do.
  const tracked =
    transforms.some((action) => action !== "compare") &&
    hasTrackedStoryMarkup({
      ...mutated.markup,
      endnotes: stories.endnotes ?? null,
    });
  for (const action of ["accept", "reject"] as const) {
    if (!tracked || !transforms.includes(action)) continue;
    // oxlint-disable-next-line no-await-in-loop -- one CLI run at a time
    const output = await cliResolve(markup, action);
    if (output.kind === "refused") {
      findings.push({
        transform: action,
        verdict: "refused",
        detail: output.run.stdout.slice(0, 400),
      });
      continue;
    }
    // oxlint-disable-next-line no-await-in-loop -- one check at a time
    const check = await checkResolution({
      input: markup,
      output: output.bytes,
      view: action,
      expected: action === "accept" ? accepted : rejected,
    });
    findings.push({
      transform: action,
      verdict: verdictOf(check.mismatches),
      detail: describeMismatches(check.mismatches),
      pending: check.pending,
    });
  }
  // A redline of documents that already carry tracked changes has no
  // single expected endpoint: compare only clean sources.
  if (transforms.includes("compare") && !hasTrackedStoryMarkup(stories)) {
    const redline = await cliCompare(rejected, accepted);
    if (redline.kind === "refused")
      findings.push({
        transform: "compare-accept",
        verdict: "refused",
        detail: redline.run.stdout.slice(0, 400),
      });
    else {
      const check = await checkRedline({
        original: rejected,
        revised: accepted,
        redline: redline.bytes,
      });
      findings.push(
        {
          transform: "compare-accept",
          verdict: verdictOf(check.accept),
          detail: describeMismatches(check.accept),
        },
        {
          transform: "compare-reject",
          verdict: verdictOf(check.reject),
          detail: describeMismatches(check.reject),
        },
      );
    }
  }
  return {
    seed,
    features: mutated.features,
    findings,
    ...(options.keepPackages
      ? { packages: { markup, accepted, rejected } }
      : {}),
  };
};
