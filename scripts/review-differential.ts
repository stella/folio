/**
 * Triage differential for accept-all / reject-all (scripts/lib/review-differential.ts).
 *
 *   bun scripts/review-differential.ts <file.docx|dir>... [--seeds 0:8]
 *     [--views accept,reject] [--reference "<command>"] [--curated <dir>]
 *     [--out rows.jsonl] [--keep <dir>]
 *
 * Every package with tracked changes (directories are searched for .docx)
 * is resolved both ways by folio and by the reference resolver (`--reference`
 * or FOLIO_REVIEW_REFERENCE: a command speaking the manifest protocol of
 * lib/review-differential.ts) and read with the raw-XML structure reader;
 * one JSON line per (package, view) gives the verdict: agree, folio-differs,
 * reference-differs, reader-differs, all-differ or unverifiable. Without a
 * reference, folio is checked against the reader (and curated outcomes). `--seeds from:to` first injects editor-shaped tracked
 * changes with each seed (the structure oracle's mutators), so clean
 * documents count too. `--curated <dir>` checks folio against curated
 * outcomes (`<sha256>.<view>.docx`), which are ground truth. `--keep <dir>`
 * writes the input and both outputs of every row that is not `agree`.
 *
 * Report-only: the exit code is 0 whatever the reference says and 1 when
 * folio disagrees with a curated outcome.
 */

import { readdirSync, statSync } from "node:fs";
import { appendFile, mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";

import { createRandom } from "../test/consumer-scenarios/support/random.ts";
import { mutateStories } from "../test/consumer-scenarios/support/structure-mutators.ts";
import {
  hasTrackedMarkup,
  readStories,
  writeStories,
} from "../test/consumer-scenarios/support/structure-package.ts";
import type { StructureView } from "../test/consumer-scenarios/support/structure-signature.ts";
import {
  commandResolver,
  type DifferentialInput,
  parseCommand,
  runDifferential,
  summarizeDifferential,
} from "./lib/review-differential";

const args = process.argv.slice(2);
const VALUED = new Set([
  "--seeds",
  "--views",
  "--reference",
  "--curated",
  "--out",
  "--keep",
]);

const option = (name: string): string | undefined => {
  const index = args.indexOf(name);
  return index < 0 ? undefined : args[index + 1];
};

const positional = (): string[] => {
  const out: string[] = [];
  for (let index = 0; index < args.length; index += 1) {
    const arg = args[index] ?? "";
    if (VALUED.has(arg)) index += 1;
    else if (!arg.startsWith("--")) out.push(arg);
  }
  return out;
};

const docxFiles = (target: string): string[] => {
  if (!statSync(target).isDirectory()) return [target];
  return readdirSync(target, { recursive: true, encoding: "utf8" })
    .filter((name) => name.endsWith(".docx"))
    .sort()
    .map((name) => path.join(target, name));
};

const seedRange = (value: string | undefined): [number, number] | null => {
  if (value === undefined) return null;
  const [from, to] = value.split(":").map(Number);
  if (
    from === undefined ||
    to === undefined ||
    !Number.isSafeInteger(from) ||
    !Number.isSafeInteger(to) ||
    to <= from
  )
    throw new Error(`--seeds wants from:to, got ${value}`);
  return [from, to];
};

const inputsOf = async (
  files: readonly string[],
  seeds: [number, number] | null,
): Promise<{ inputs: DifferentialInput[]; skipped: number }> => {
  const inputs: DifferentialInput[] = [];
  let skipped = 0;
  for (const file of files) {
    // oxlint-disable-next-line no-await-in-loop -- files in turn
    const bytes = new Uint8Array(await readFile(file));
    const name = path.basename(file);
    if (seeds === null) {
      // oxlint-disable-next-line no-await-in-loop -- files in turn
      const stories = await readStories(bytes).catch(() => null);
      if (stories === null || !hasTrackedMarkup(stories.document)) skipped += 1;
      else inputs.push({ label: name, bytes });
      continue;
    }
    // oxlint-disable-next-line no-await-in-loop -- files in turn
    const stories = await readStories(bytes);
    for (let seed = seeds[0]; seed < seeds[1]; seed += 1) {
      const mutated = mutateStories(stories, createRandom(seed));
      if (Object.keys(mutated.features).length === 0) {
        skipped += 1;
        continue;
      }
      inputs.push({
        label: `${name}#${seed}`,
        // oxlint-disable-next-line no-await-in-loop -- seeds in turn
        bytes: await writeStories(bytes, stories.paths, mutated.markup),
      });
    }
  }
  return { inputs, skipped };
};

const main = async (): Promise<number> => {
  const targets = positional();
  if (targets.length === 0)
    throw new Error(
      "usage: review-differential.ts <file.docx|dir>... [--seeds a:b] [--views accept,reject] [--reference command] [--curated dir] [--out rows.jsonl] [--keep dir]",
    );
  const views = (option("--views") ?? "accept,reject")
    .split(",")
    .filter(
      (view): view is StructureView => view === "accept" || view === "reject",
    );
  const referenceCommand =
    option("--reference") ?? process.env["FOLIO_REVIEW_REFERENCE"] ?? "";
  const { inputs, skipped } = await inputsOf(
    targets.flatMap(docxFiles),
    seedRange(option("--seeds")),
  );
  const keep = option("--keep");
  const out = option("--out");
  const rows = await runDifferential(inputs, {
    views,
    reference:
      referenceCommand === ""
        ? null
        : commandResolver(parseCommand(referenceCommand)),
    curatedDir: option("--curated") ?? null,
    keepOutputs: keep !== undefined,
  });
  if (keep !== undefined) await mkdir(keep, { recursive: true });
  for (const row of rows) {
    const { outputs, ...line } = row;
    const text = JSON.stringify(line);
    console.log(text);
    // oxlint-disable-next-line no-await-in-loop -- append in order
    if (out !== undefined) await appendFile(out, `${text}\n`);
    if (keep === undefined || row.verdict === "agree") continue;
    const input = inputs.find(({ label }) => label === row.label);
    const stem = path.join(keep, `${row.sha256.slice(0, 16)}-${row.view}`);
    // oxlint-disable-next-line no-await-in-loop -- a few files per row
    if (input !== undefined) await writeFile(`${stem}-input.docx`, input.bytes);
    if (outputs?.folio !== undefined)
      // oxlint-disable-next-line no-await-in-loop -- a few files per row
      await writeFile(`${stem}-folio.docx`, outputs.folio);
    if (outputs?.reference !== undefined)
      // oxlint-disable-next-line no-await-in-loop -- a few files per row
      await writeFile(`${stem}-reference.docx`, outputs.reference);
  }
  const summary = summarizeDifferential(rows);
  console.error(
    `review differential: ${inputs.length} packages (${skipped} without tracked changes skipped), ${summary.rows} rows: ${JSON.stringify(summary.verdicts)}; curated ${summary.curated.checked} checked, ${summary.curated.mismatches} mismatched`,
  );
  return summary.curated.mismatches > 0 ? 1 : 0;
};

process.exitCode = await main();
