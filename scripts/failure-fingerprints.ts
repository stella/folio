import { Result, TaggedError } from "better-result";
import { execFileSync } from "node:child_process";
import { readFileSync } from "node:fs";
import path from "node:path";

import type { FailureMarker } from "../test/consumer-scenarios/support/failure-fingerprints";
import { isRootCauseSignature } from "../test/consumer-scenarios/support/root-cause";

type KnownFailure = {
  fingerprint: string;
  issueOrPr: string;
  firstSeen: string;
};

const MARKER = "FOLIO_FAILURE ";

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

export const parseKnownFailures = (value: unknown): KnownFailure[] => {
  if (!isRecord(value) || !Array.isArray(value["known"])) {
    throw new Error("Invalid known failure fingerprint registry");
  }
  return value["known"].map((entry: unknown) => {
    if (
      !isRecord(entry) ||
      typeof entry["fingerprint"] !== "string" ||
      !/^[0-9a-f]{16}$/u.test(entry["fingerprint"]) ||
      typeof entry["issueOrPr"] !== "string" ||
      entry["issueOrPr"].length === 0 ||
      typeof entry["firstSeen"] !== "string" ||
      !/^\d{4}-\d{2}-\d{2}$/u.test(entry["firstSeen"])
    ) {
      throw new Error("Invalid known failure fingerprint entry");
    }
    return {
      fingerprint: entry["fingerprint"],
      issueOrPr: entry["issueOrPr"],
      firstSeen: entry["firstSeen"],
    };
  });
};

class MalformedFailureMarkerError extends TaggedError(
  "MalformedFailureMarkerError",
)<{
  message: string;
}> {}

/** A runner's result line, whose title may name the marker. */
const RESULT_LINE = /(?:^|\s)\((?:pass|fail|skip|todo)\) /u;

export const extractFailureMarkers = (log: string): FailureMarker[] =>
  log.split("\n").flatMap((line, index) => {
    const start = line.indexOf("FOLIO_FAILURE");
    if (start === -1) return [];
    const isTitle =
      RESULT_LINE.test(line.slice(0, start)) &&
      !line.slice(start).startsWith(`${MARKER}{`);
    if (isTitle) return [];
    const malformed = () =>
      new MalformedFailureMarkerError({
        message: `Malformed FOLIO_FAILURE line ${index + 1}`,
      });
    if (!line.slice(start).startsWith(MARKER)) throw malformed();
    const parsed = Result.try((): unknown =>
      JSON.parse(line.slice(start + MARKER.length).trim()),
    );
    if (parsed.isErr()) throw malformed();
    const value = parsed.value;
    if (
      !isRecord(value) ||
      typeof value["fingerprint"] !== "string" ||
      !/^[0-9a-f]{16}$/u.test(value["fingerprint"]) ||
      typeof value["test"] !== "string" ||
      typeof value["seed"] !== "number" ||
      !Number.isSafeInteger(value["seed"]) ||
      typeof value["repro"] !== "string" ||
      value["repro"].includes("\n") ||
      (value["path"] !== null && typeof value["path"] !== "string") ||
      typeof value["assertion"] !== "string"
    )
      throw malformed();
    const pin = value["pin"];
    return [
      {
        fingerprint: value["fingerprint"],
        test: value["test"],
        seed: value["seed"],
        repro: value["repro"],
        path: value["path"],
        ...(isRecord(pin) &&
        typeof pin["path"] === "string" &&
        /^\d+(?::\d+)*$/u.test(pin["path"]) &&
        typeof pin["digest"] === "string" &&
        /^[0-9a-f]{8}$/u.test(pin["digest"])
          ? { pin: { path: pin["path"], digest: pin["digest"] } }
          : {}),
        assertion: value["assertion"],
        ...(typeof value["diff"] === "string" ? { diff: value["diff"] } : {}),
        ...(typeof value["flow"] === "string" &&
        typeof value["primary"] === "string"
          ? { flow: value["flow"], primary: value["primary"] }
          : {}),
        ...(value["exploration"] === true
          ? { exploration: true as const }
          : {}),
        // A cause whose signature does not hash its parts is dropped, not trusted.
        ...(isRootCauseSignature(value["cause"])
          ? {
              cause: {
                signature: value["cause"].signature,
                ops: value["cause"].ops,
                invariant: value["cause"].invariant,
                delta: value["cause"].delta,
                subsystem: value["cause"].subsystem,
              },
            }
          : {}),
        ...(typeof value["exact"] === "string" &&
        /^[0-9a-f]{16}$/u.test(value["exact"])
          ? { exact: value["exact"] }
          : {}),
      },
    ];
  });

export const classifyFailureMarkers = (
  markers: readonly FailureMarker[],
  known: readonly KnownFailure[],
) => {
  const knownByFingerprint = new Map(
    known.map((entry) => [entry.fingerprint, entry]),
  );
  if (knownByFingerprint.size !== known.length) {
    throw new Error("Duplicate known failure fingerprint");
  }
  const grouped = new Map<
    string,
    {
      marker: FailureMarker;
      seeds: Set<number>;
      known: KnownFailure | undefined;
    }
  >();
  for (const marker of markers) {
    const entry = grouped.get(marker.fingerprint);
    if (entry) {
      entry.seeds.add(marker.seed);
      continue;
    }
    grouped.set(marker.fingerprint, {
      marker,
      seeds: new Set([marker.seed]),
      known: knownByFingerprint.get(marker.fingerprint),
    });
  }
  return [...grouped.values()].map(({ marker, seeds, known: entry }) => {
    const result = {
      status: entry === undefined ? "new" : "known",
      fingerprint: marker.fingerprint,
      test: marker.test,
      seeds: [...seeds],
      repro: marker.repro,
    };
    if (entry !== undefined) {
      Object.assign(result, {
        issueOrPr: entry.issueOrPr,
        firstSeen: entry.firstSeen,
      });
    }
    return result;
  });
};

const usage =
  "Usage: bun scripts/failure-fingerprints.ts <run-id|job-log-file>";

if (import.meta.main) {
  const source = process.argv[2];
  if (source === "--help" || source === "-h") {
    console.log(usage);
  } else if (source === undefined || process.argv.length !== 3) {
    throw new Error(usage);
  } else {
    const log = /^\d+$/u.test(source)
      ? execFileSync("gh", ["run", "view", source, "--log"], {
          encoding: "utf8",
          maxBuffer: 50 * 1024 * 1024,
        })
      : readFileSync(path.resolve(source), "utf8");
    const registry: unknown = JSON.parse(
      readFileSync(
        new URL("../test/known-failure-fingerprints.json", import.meta.url),
        "utf8",
      ),
    );
    for (const entry of classifyFailureMarkers(
      extractFailureMarkers(log),
      parseKnownFailures(registry),
    )) {
      console.log(JSON.stringify(entry));
    }
  }
}
