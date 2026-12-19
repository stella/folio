/**
 * Turns the engine measurements (one JSON file per host, document and engine,
 * written by tests/visual/engine-measurements.spec.ts) into one JSON summary
 * and tables of typing latency, document opening, blocking and save time.
 * The report applies no timing thresholds.
 *
 * Usage: bun scripts/engine-measurements-report.ts <measurements dir>
 * Writes <dir>/report.json and <dir>/report.md.
 */
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import process from "node:process";

type SaveSample = { ms: number; path: string; bytes: number | null };
type Measurement = {
  host: string;
  engine: "canonical";
  document: { id: string; label: string; bytes: number };
  mode: string;
  runner: { cpu: string; cores: number };
  open: {
    blockingMs?: number | null;
    longestTaskMs?: number | null;
    firstPageMs: number | null;
    laidOutMs: number | null;
    pages: number;
    pageElements?: number;
  }[];
  typing: {
    keys: number;
    frameMs: number[];
    layoutsPerKey: number;
    measuredBlocksPerKey: number;
  };
  save: {
    text: SaveSample[];
    structural: SaveSample[];
    textAfterStructural: SaveSample[];
    full: SaveSample[];
  };
  errors: string[];
};
/** Canonical typing with term highlighting off or on: typing only. */
type TermMeasurement = {
  host: string;
  variant: { terms: "off" | "on" };
  document: { id: string; label: string; bytes: number };
  typing: Measurement["typing"] | null;
  skipped: string | null;
};

const ENGINES = ["canonical"] as const;

const percentile = (values: readonly number[], rank: number): number | null => {
  const sorted = values.toSorted((left, right) => left - right);
  if (sorted.length === 0) return null;
  const index = Math.min(
    sorted.length - 1,
    Math.max(0, Math.ceil(rank * sorted.length) - 1),
  );
  return sorted[index] ?? null;
};
const median = (values: readonly number[]) => percentile(values, 0.5);
const numbers = (values: readonly (number | null)[]): number[] =>
  values.filter((value): value is number => value !== null);

const summarize = (measurement: Measurement) => {
  const paths = (samples: readonly SaveSample[]) =>
    samples.map((sample) => sample.path);
  return {
    typing: {
      keys: measurement.typing.keys,
      medianMs: median(measurement.typing.frameMs),
      p95Ms: percentile(measurement.typing.frameMs, 0.95),
      layoutsPerKey: measurement.typing.layoutsPerKey,
      measuredBlocksPerKey: measurement.typing.measuredBlocksPerKey,
    },
    open: {
      blockingMs: median(
        numbers(measurement.open.map((sample) => sample.blockingMs ?? null)),
      ),
      longestTaskMs: median(
        numbers(measurement.open.map((sample) => sample.longestTaskMs ?? null)),
      ),
      firstPageMs: median(
        numbers(measurement.open.map((sample) => sample.firstPageMs)),
      ),
      laidOutMs: median(
        numbers(measurement.open.map((sample) => sample.laidOutMs)),
      ),
      pages: measurement.open.at(-1)?.pages ?? null,
      pageElements: measurement.open.at(-1)?.pageElements ?? null,
    },
    save: {
      textMs: median(measurement.save.text.map((sample) => sample.ms)),
      textPath: paths(measurement.save.text),
      structuralMs: median(
        measurement.save.structural.map((sample) => sample.ms),
      ),
      structuralPath: paths(measurement.save.structural),
      textAfterStructuralMs: median(
        measurement.save.textAfterStructural.map((sample) => sample.ms),
      ),
      textAfterStructuralPath: paths(measurement.save.textAfterStructural),
      fullMs: median(measurement.save.full.map((sample) => sample.ms)),
    },
    errors: measurement.errors,
  };
};
type Summary = ReturnType<typeof summarize>;

const directory = process.argv[2];
if (directory === undefined)
  throw new TypeError("Usage: engine-measurements-report.ts <dir>");

const entries: unknown[] = readdirSync(directory)
  .filter((file) => file.endsWith(".json") && file !== "report.json")
  .map((file) => JSON.parse(readFileSync(join(directory, file), "utf8")));
const isTerms = (entry: unknown): entry is TermMeasurement =>
  typeof entry === "object" && entry !== null && "variant" in entry;
const termMeasurements = entries.filter(isTerms);
const measurements = entries.filter(
  (entry): entry is Measurement => !isTerms(entry),
);

const hosts = [...new Set(measurements.map((entry) => entry.host))].toSorted();
const documents = [
  ...new Map(
    measurements.map((entry) => [entry.document.id, entry.document]),
  ).values(),
];

const find = (host: string, document: string, engine: string) =>
  measurements.find(
    (entry) =>
      entry.host === host &&
      entry.document.id === document &&
      entry.engine === engine,
  );

const rows = hosts.flatMap((host) =>
  documents.map((document) => {
    const engines = Object.fromEntries(
      ENGINES.map((engine) => {
        const measurement = find(host, document.id, engine);
        return [engine, measurement ? summarize(measurement) : null];
      }),
    ) as Record<(typeof ENGINES)[number], Summary | null>;
    return { host, document, engines };
  }),
);

const ms = (value: number | null | undefined) =>
  value === null || value === undefined ? "n/a" : `${Math.round(value)} ms`;
const ratio = (
  numerator: number | null | undefined,
  denominator: number | null | undefined,
) =>
  numerator === null ||
  numerator === undefined ||
  denominator === null ||
  denominator === undefined ||
  denominator === 0
    ? "n/a"
    : `${(numerator / denominator).toFixed(2)}x`;

const table = (header: readonly string[], body: readonly string[][]) => {
  if (body.some((row) => row.length !== header.length)) {
    throw new TypeError(
      `Measurement row does not match columns ${header.join(", ")}`,
    );
  }
  return [
    `| ${header.join(" | ")} |`,
    `|${header.map((_, index) => (index === 0 ? "---" : "---:")).join("|")}|`,
    ...body.map((row) => `| ${row.join(" | ")} |`),
  ].join("\n");
};

const first = measurements[0];
const lines = [
  "# Engine measurements",
  "",
  `Runner: ${first?.runner.cpu ?? "unknown"}, ${String(first?.runner.cores ?? 0)} cores. Mode: ${first?.mode ?? "unknown"}.`,
  "",
];
for (const host of hosts) {
  const hostRows = rows.filter((row) => row.host === host);
  lines.push(
    `## ${host} host`,
    "",
    "### Typing: per-key latency (keydown to the next frame)",
    "",
    table(
      ["Document", "Canonical median", "Canonical p95"],
      hostRows.map(({ document, engines: { canonical } }) => [
        document.label,
        ms(canonical?.typing.medianMs),
        ms(canonical?.typing.p95Ms),
      ]),
    ),
    "",
    "### Document opening (median of 3 opens)",
    "",
    "First page and layout times start when the editor receives the bytes. Blocking sums the portion of each main-thread task above 50 ms through the layout quiet window. The longest task counts only its overlap with this window. Zero means no long task was observed, and n/a means the browser did not report this metric.",
    "",
    table(
      [
        "Document",
        "Pages",
        "Mounted pages",
        "Canonical first page",
        "Canonical laid out",
        "Canonical blocking",
        "Longest observed long task",
      ],
      hostRows.map(({ document, engines: { canonical } }) => [
        document.label,
        String(canonical?.open.pages ?? "n/a"),
        String(canonical?.open.pageElements ?? "n/a"),
        ms(canonical?.open.firstPageMs),
        ms(canonical?.open.laidOutMs),
        ms(canonical?.open.blockingMs),
        ms(canonical?.open.longestTaskMs),
      ]),
    ),
    "",
    "### Save in one session: rounds of a text edit, Enter, a text edit, each saved (median of 3 rounds; the paths the saves took, in round order, in brackets)",
    "",
    table(
      [
        "Document",
        "Engine",
        "Text edit",
        "Enter",
        "Text edit after Enter",
        "Forced full repack",
      ],
      hostRows.flatMap(({ document, engines }) =>
        ENGINES.map((engine) => {
          const save = engines[engine]?.save;
          const cell = (
            value: number | null | undefined,
            path: readonly string[] | undefined,
          ) => (path?.length ? `${ms(value)} (${path.join(", ")})` : ms(value));
          return [
            document.label,
            engine,
            cell(save?.textMs, save?.textPath),
            cell(save?.structuralMs, save?.structuralPath),
            cell(save?.textAfterStructuralMs, save?.textAfterStructuralPath),
            ms(save?.fullMs),
          ];
        }),
      ),
    ),
    "",
  );
}
const errors = rows.flatMap((row) =>
  ENGINES.flatMap((engine) =>
    (row.engines[engine]?.errors ?? []).map(
      (error) => `- ${row.host}, ${row.document.label}, ${engine}: ${error}`,
    ),
  ),
);
const absent = rows.flatMap((row) =>
  ENGINES.filter((engine) => row.engines[engine] === null).map(
    (engine) =>
      `- ${row.host}, ${row.document.label}, ${engine}: no measurement`,
  ),
);
if (errors.length > 0 || absent.length > 0)
  lines.push("## Steps that did not run", "", ...errors, ...absent, "");

const termDocuments = [
  ...new Map(
    termMeasurements.map((entry) => [entry.document.id, entry.document]),
  ).values(),
];
const termRows = termDocuments.map((document) => {
  const typing = (terms: "off" | "on") => {
    const entry = termMeasurements.find(
      (candidate) =>
        candidate.document.id === document.id &&
        candidate.variant.terms === terms,
    );
    return {
      medianMs: entry?.typing ? median(entry.typing.frameMs) : null,
      p95Ms: entry?.typing ? percentile(entry.typing.frameMs, 0.95) : null,
      skipped: entry?.skipped ?? (entry ? null : "no measurement"),
    };
  };
  return { document, off: typing("off"), on: typing("on") };
});
if (termRows.length > 0)
  lines.push(
    "## Canonical typing with term highlighting off and on (react host)",
    "",
    table(
      [
        "Document",
        "Off median",
        "Off p95",
        "On median",
        "On p95",
        "Ratio on / off median",
        "Note",
      ],
      termRows.map(({ document, off, on }) => [
        document.label,
        ms(off.medianMs),
        ms(off.p95Ms),
        ms(on.medianMs),
        ms(on.p95Ms),
        ratio(on.medianMs, off.medianMs),
        on.skipped ?? off.skipped ?? "",
      ]),
    ),
    "",
  );

writeFileSync(
  join(directory, "report.json"),
  `${JSON.stringify({ rows, termRows }, null, 2)}\n`,
);
writeFileSync(join(directory, "report.md"), `${lines.join("\n")}\n`);
