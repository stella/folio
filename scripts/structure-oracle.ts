/**
 * The structure oracle over documents, for a fuzz campaign.
 *
 *   bun scripts/structure-oracle.ts check <file.docx>... [--seeds 0:16] [--out findings.jsonl]
 *   bun scripts/structure-oracle.ts mutate <file.docx> --seed N --out <directory>
 *
 * `check` mutates each file with every seed in the half-open range (editor-
 * shaped tracked rows, in-cell formatting changes, cross-cell bookmarks,
 * notes, tracked paragraphs with fields, controls and hyperlinks, section
 * breaks, text boxes), then checks `folio accept --all`, `folio reject --all`
 * and the `folio compare` round trip against the endpoints the mutation
 * wrote. It prints one JSON line per transform; a seed range is resumable by
 * starting where the last line stopped. Exit 1 when any line is a mismatch.
 *
 * `mutate` writes the three packages of one seed (markup, accepted,
 * rejected) for minimising a finding by hand.
 */

import { createHash } from "node:crypto";
import { appendFile, mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";

import { checkMutatedDocument } from "./lib/structure-oracle-cli";

const option = (name: string): string | undefined => {
  const index = process.argv.indexOf(name);
  return index < 0 ? undefined : process.argv[index + 1];
};

const seedRange = (value: string | undefined): [number, number] => {
  if (value === undefined) return [0, 8];
  const [from, to] = value.split(":").map((part) => Number(part));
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

const positional = (): string[] => {
  const out: string[] = [];
  for (let index = 3; index < process.argv.length; index += 1) {
    const arg = process.argv[index] ?? "";
    if (arg.startsWith("--")) index += 1;
    else out.push(arg);
  }
  return out;
};

const main = async (): Promise<number> => {
  const command = process.argv[2];
  if (command === "mutate") {
    const [file] = positional();
    const seed = Number(option("--seed"));
    const out = option("--out");
    if (file === undefined || out === undefined || !Number.isSafeInteger(seed))
      throw new Error("mutate <file.docx> --seed N --out <directory>");
    const result = await checkMutatedDocument(
      new Uint8Array(await readFile(file)),
      seed,
      { transforms: [], keepPackages: true },
    );
    await mkdir(out, { recursive: true });
    for (const [name, bytes] of Object.entries(result.packages ?? {}))
      // oxlint-disable-next-line no-await-in-loop -- three small files
      await writeFile(path.join(out, `${name}.docx`), bytes);
    console.log(
      JSON.stringify({
        seed,
        features: result.features,
        findings: result.findings,
      }),
    );
    return 0;
  }
  if (command !== "check")
    throw new Error("usage: structure-oracle.ts check|mutate ...");
  const files = positional();
  const [from, to] = seedRange(option("--seeds"));
  const out = option("--out");
  let mismatches = 0;
  for (const file of files) {
    // oxlint-disable-next-line no-await-in-loop -- files run one at a time
    const bytes = new Uint8Array(await readFile(file));
    const sha256 = createHash("sha256").update(bytes).digest("hex");
    for (let seed = from; seed < to; seed += 1) {
      // oxlint-disable-next-line no-await-in-loop -- seeds run one at a time
      const result = await checkMutatedDocument(bytes, seed);
      for (const finding of result.findings) {
        if (finding.verdict === "mismatch") mismatches += 1;
        const line = JSON.stringify({
          file: path.basename(file),
          sha256,
          seed,
          features: result.features,
          ...finding,
        });
        console.log(line);
        // oxlint-disable-next-line no-await-in-loop -- append in order
        if (out !== undefined) await appendFile(out, `${line}\n`);
      }
    }
  }
  return mismatches > 0 ? 1 : 0;
};

process.exitCode = await main();
