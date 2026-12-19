import { createHash } from "node:crypto";
import { stripVTControlCharacters } from "node:util";

import { invariantOfFailure } from "./failure-invariants.js";

/**
 * A failure's root-cause signature: what broke, not where it was seen.
 *
 * - `ops`: the operation kinds of the failing step, distinct and sorted;
 * - `invariant`: the first broken invariant (a named symptom, a consumer
 *   invariant, a refusal code, a thrown error type, or the bare matcher);
 * - `delta`: the typed structural difference, values and positions left out;
 * - `subsystem`: the top engine frame, else the module under test.
 *
 * The test name, the fixture, the mode, the seed and the steps before the
 * failing one are not part of it: one defect seen by two tests, fixtures,
 * modes or setups has one signature. The delta counts only for a bare
 * matcher, where it is all that tells two defects apart; a named invariant
 * already says what broke, and its delta varies with the document. The
 * exact case is identified separately by `exactReproHash`.
 */
export type RootCause = {
  ops: string;
  invariant: string;
  delta: string;
  subsystem: string;
};

export type RootCauseSignature = RootCause & { signature: string };

export const ROOT_CAUSE_SIGNATURE = /^[0-9a-f]{16}$/u;

const hash = (text: string): string =>
  createHash("sha256").update(text).digest("hex").slice(0, 16);

/**
 * The first line a named property symptom throws: `[invariant:<id>]`, then
 * its title. Ids are lower-kebab or dotted words, never values.
 */
export const NAMED_SYMPTOM = /^\[invariant:([a-z0-9][\w.-]*)\]/mu;

const deepest = (failure: unknown): unknown => {
  let current = failure;
  const seen = new Set<unknown>();
  while (
    current instanceof Error &&
    current.cause instanceof Error &&
    !seen.has(current.cause)
  ) {
    seen.add(current);
    current = current.cause;
  }
  return current;
};

const messageOf = (failure: unknown): string =>
  stripVTControlCharacters(
    failure instanceof Error ? failure.message : String(failure),
  );

/** Every message on the cause chain, outermost first. */
const messagesOf = (failure: unknown): string[] => {
  const messages: string[] = [];
  const seen = new Set<unknown>();
  let current = failure;
  while (current !== undefined && current !== null && !seen.has(current)) {
    seen.add(current);
    messages.push(messageOf(current));
    current = current instanceof Error ? current.cause : undefined;
  }
  return messages;
};

const words = (text: string, limit = 80): string =>
  text
    .replace(/(?:"(?:\\.|[^"\\])*"|`[^`]*`)/gu, "<text>")
    .replace(/\b[0-9a-f]{8,}\b/giu, "<id>")
    .replace(/-?\d+(?:\.\d+)?/gu, "<n>")
    .replace(/\s+/gu, " ")
    .trim()
    .slice(0, limit);

const REFUSAL =
  /(?:Unregistered canonical refusal|refus\w*)[^:\n]*:\s*([A-Za-z][\w-]*)(?::\s*([^\n]*))?/u;
const MATCHER = /expect\(received\)\.(?:not\.)?(\w+)\(/u;
const MATCHER_CALL =
  /expect\(received\)\.(?:not\.)?\w+\([^)]*\)(?:\s*\/\/[^\n]*)?/u;
// node:assert's deep equality, the other bare matcher property tests use.
const NODE_ASSERTION =
  /Expected values to be (strictly )?(?:loosely )?deep-equal/u;

/** The first broken invariant a failure names. */
export const invariantOf = (failure: unknown): string => {
  const messages = messagesOf(failure);
  for (const message of messages) {
    const named = NAMED_SYMPTOM.exec(message)?.[1];
    if (named !== undefined) return named;
  }
  const text = messages.join("\n");
  const consumer = invariantOfFailure(text);
  if (consumer !== null) return `consumer.${consumer}`;
  const refusal = REFUSAL.exec(text);
  if (refusal !== null) {
    const reason = refusal[2] === undefined ? "" : `:${words(refusal[2], 60)}`;
    return `refusal:${refusal[1]}${reason}`;
  }
  const matcher = MATCHER.exec(text)?.[1];
  if (matcher !== undefined) return `unnamed:${matcher}`;
  const assertion = NODE_ASSERTION.exec(text);
  if (assertion !== null)
    return `unnamed:${assertion[1] === undefined ? "deepEqual" : "deepStrictEqual"}`;
  const inner = deepest(failure);
  if (inner instanceof Error && inner.name !== "Error")
    return `throws:${inner.name}:${words(inner.message.split("\n")[0] ?? "", 60)}`;
  const first = (messageOf(inner).split("\n")[0] ?? "").replace(
    /^step\s+-?\d+:\s*/u,
    "",
  );
  return `message:${words(first)}`;
};

// A difference line of support/metamorphic.ts `differences` or of a named
// symptom: `path: before → after`, perhaps after a relation's own prefix.
const DIFFERENCE =
  /^(?:[\w ]+ → [\w ]+ )?(\(root\)|(?:\[[^\]\s]*\]|\.[^\s:.[]+)+): (.+?) → (.+)$/u;

/** What kind of value a difference shows, without the value itself. */
export const valueKind = (text: string, path = ""): string => {
  const value = text.trim().replace(/,$/u, "");
  if (value === "undefined" || value === "∅") return "∅";
  if (value === "null" || value === "true" || value === "false") return value;
  if (/^-?\d/u.test(value)) return "number";
  if (value.startsWith("{")) {
    const type = /"type":\s*"([\w-]+)"/u.exec(value)?.[1];
    return type === undefined ? "{}" : `{${type}}`;
  }
  if (value.startsWith("[")) return "[]";
  const kind = /\.type$/u.test(path)
    ? /^…?"([\w-]*)"?/u.exec(value)?.[1]
    : undefined;
  return kind ?? "text";
};

const typedPath = (path: string): string =>
  path.replace(/\[\d+(?::([\w-]+))?\]/gu, (_, type?: string) =>
    type === undefined ? "[]" : `[${type}]`,
  );

const JEST_LINE = /^([-+]) {1,3}(.*)$/u;
const JEST_KEY = /^"?([A-Za-z_$][\w$-]*)"?:\s*(.*)$/u;

/**
 * The typed delta of a failure: `path before→after` shapes of its
 * difference lines; for a bare matcher's diff, which keys and kinds of value
 * were removed (`-`) or added (`+`). Sorted, at most twelve entries.
 */
export const typedDelta = (failure: unknown): string => {
  const shapes = new Set<string>();
  const jest = new Set<string>();
  for (const message of messagesOf(failure)) {
    for (const raw of message.split("\n")) {
      const line = raw.trim();
      const difference = DIFFERENCE.exec(line);
      if (difference !== null) {
        const [, at = "", before = "", after = ""] = difference;
        const path = typedPath(at);
        shapes.add(
          `${path} ${valueKind(before, path)}→${valueKind(after, path)}`,
        );
        continue;
      }
      const diff = JEST_LINE.exec(raw.trimEnd());
      if (diff === null) continue;
      const [, sign = "", rest = ""] = diff;
      const content = rest.trim();
      if (/^(?:Expected|Received)\b/u.test(content) || content === "") continue;
      const key = JEST_KEY.exec(content);
      if (key !== null) {
        const [, name = "", value = ""] = key;
        jest.add(`${sign}${name}:${valueKind(value, `.${name}`)}`);
      } else if (!/^[\]}),]+$/u.test(content)) {
        jest.add(`${sign}${valueKind(content)}`);
      }
    }
  }
  const entries = shapes.size > 0 ? shapes : jest;
  return [...entries].sort().slice(0, 12).join("; ");
};

const TEST_PATH =
  /(?:\.(?:test|spec|fuzz|property)\.|__tests__|\/test\/|\/tests\/|\/e2e\/|\/scripts\/|property-testing|node_modules|\bnode:)/u;
const ENGINE_FRAME =
  /\/packages\/([\w-]+)\/src\/([^\s:()]+?)\.[cm]?[jt]sx?:\d+/u;

/** `pkg/dir/file` of a source path, extension and `src/` left out. */
const engineModule = (pkg: string, file: string): string =>
  `${pkg}/${file.replace(/\/index$/u, "")}`;

/** The module a test file checks: its package and directory, test folders left out. */
export const moduleOfTest = (test: string): string | null => {
  const file = test.split("::")[0] ?? "";
  const match = /^packages\/([\w-]+)\/src\/(.*?)\/?[^/]+$/u.exec(file);
  if (match !== null) {
    const dir = (match[2] ?? "")
      .split("/")
      .filter((part) => part !== "__tests__" && part !== "")
      .join("/");
    return dir === "" ? (match[1] ?? null) : `${match[1]}/${dir}`;
  }
  if (/^consumer flow /u.test(test)) return "consumer";
  if (/^(?:scripts|test|tests)\//u.test(file))
    return file
      .replace(/\.[^/]*$/u, "")
      .replace(/\.(?:test|spec|property)$/u, "");
  return null;
};

/** The top frame of engine source on the failure's stacks, deepest cause first. */
export const topEngineFrame = (failure: unknown): string | null => {
  const chain: unknown[] = [];
  const seen = new Set<unknown>();
  let current = failure;
  while (current instanceof Error && !seen.has(current)) {
    seen.add(current);
    chain.unshift(current);
    current = current.cause;
  }
  for (const error of chain) {
    if (!(error instanceof Error) || error.stack === undefined) continue;
    for (const line of error.stack.split("\n").slice(1)) {
      const frame = line.replaceAll("\\", "/");
      if (TEST_PATH.test(frame)) continue;
      const match = ENGINE_FRAME.exec(frame);
      if (match !== null) return engineModule(match[1] ?? "", match[2] ?? "");
    }
  }
  return null;
};

const OPS_KEY =
  /(?:^|_)(?:op|ops|operations?|actions?|steps?|edits?|intents?|commands?|batch(?:es)?|changes?|requests?)$/iu;
const KIND_FIELDS = ["type", "kind", "op", "action", "operation"] as const;
const MAX_OPS = 24;

const kindOf = (value: unknown): string | null => {
  if (typeof value === "string")
    return /^[\w.-]{1,40}$/u.test(value) ? value : null;
  if (typeof value !== "object" || value === null || Array.isArray(value))
    return null;
  for (const field of KIND_FIELDS) {
    const kind = (value as Record<string, unknown>)[field];
    if (typeof kind === "string" && /^[\w.-]{1,40}$/u.test(kind)) return kind;
  }
  return null;
};

/**
 * The operation kinds of a counterexample, in order: the `type`/`kind` of
 * every element of arrays held under operation-like keys (`operations`,
 * `steps`, `edits`, …), anywhere in the value. Fixture content is not
 * under such keys, so it does not count.
 */
export const operationKinds = (counterexample: unknown): string[] => {
  const kinds: string[] = [];
  const seen = new Set<unknown>();
  const visit = (value: unknown, key: string | null): void => {
    if (kinds.length >= MAX_OPS * 4) return;
    if (typeof value !== "object" || value === null || seen.has(value)) return;
    seen.add(value);
    if (Array.isArray(value)) {
      const listed = key !== null && OPS_KEY.test(key);
      for (const element of value) {
        const kind = listed ? kindOf(element) : null;
        if (kind !== null) kinds.push(kind);
        visit(element, listed ? null : key);
      }
      return;
    }
    for (const [name, child] of Object.entries(value)) visit(child, name);
  };
  visit(counterexample, null);
  return kinds;
};

/** One step's operation kinds as `flowShape` writes a batch step: distinct, sorted, `+`-joined. */
export const stepOps = (kinds: readonly string[]): string =>
  [...new Set(kinds)].toSorted().slice(0, MAX_OPS).join("+");

/**
 * The failing step of a minimized flow (`flowShape`): its last, since a flow
 * stops at its first failure and shrinking drops the steps after it.
 */
export const failingStep = (flow: string): string =>
  flow.split(" > ").at(-1)?.trim() ?? "";

const UNNAMED = /^unnamed:/u;

/**
 * The root cause of a failure; `flow` is a consumer flow's `flowShape`.
 *
 * A bare matcher with no delta and no operations says nothing about what
 * broke, and merging every such failure of a module would hide defects. Its
 * subsystem then keeps the property it came from (`module::property`): it is
 * not a root cause until the property names its symptom.
 */
export const rootCauseOf = ({
  test,
  failure,
  flow,
  counterexample,
}: {
  test: string;
  failure: unknown;
  flow?: string;
  counterexample?: unknown;
}): RootCause => {
  const ops =
    flow !== undefined
      ? failingStep(flow)
      : stepOps(operationKinds(counterexample));
  const invariant = invariantOf(failure);
  const delta = typedDelta(failure);
  const owner = topEngineFrame(failure) ?? moduleOfTest(test) ?? "unknown";
  const unstructured = UNNAMED.test(invariant) && delta === "" && ops === "";
  // Without a property id (a consumer flow), the failure's own first line.
  const property =
    test.split("::").slice(1).join("::") ||
    words(
      (messagesOf(failure).at(-1) ?? "")
        .split("\n")[0]
        ?.replace(MATCHER_CALL, "")
        .trim() ?? "",
    );
  return {
    ops,
    invariant,
    delta,
    subsystem:
      unstructured && property !== "" ? `${owner}::${property}` : owner,
  };
};

export const rootCauseSignature = (cause: RootCause): string =>
  hash(
    [
      "root-cause/2",
      cause.invariant,
      UNNAMED.test(cause.invariant) ? cause.delta : "",
      cause.ops,
      cause.subsystem,
    ].join("\0"),
  );

export const withSignature = (cause: RootCause): RootCauseSignature => ({
  signature: rootCauseSignature(cause),
  ...cause,
});

/**
 * The exact case: the test, the seed and path, and the counterexample or
 * minimized flow by value. Two runs of one case share it; it is never the
 * bucket key.
 */
export const exactReproHash = ({
  test,
  seed,
  path,
  counterexample,
}: {
  test: string;
  seed: number;
  path: string | null;
  counterexample?: unknown;
}): string =>
  hash(
    [
      "exact/1",
      test,
      String(seed),
      path ?? "",
      counterexample === undefined ? "" : stableJson(counterexample),
    ].join("\0"),
  );

/** JSON with sorted keys, for digests that do not depend on key order. */
export const stableJson = (value: unknown): string =>
  JSON.stringify(value, (_key, item: unknown) => {
    if (typeof item === "bigint") return `${item.toString()}n`;
    if (typeof item === "object" && item !== null && !Array.isArray(item)) {
      return Object.fromEntries(
        Object.entries(item as Record<string, unknown>).toSorted(([a], [b]) =>
          // Code-unit order: a locale's collation could differ between machines.
          a < b ? -1 : Number(a > b),
        ),
      );
    }
    return item;
  }) ?? "undefined";

export const isRootCauseSignature = (
  value: unknown,
): value is RootCauseSignature => {
  if (typeof value !== "object" || value === null) return false;
  const record = value as Record<string, unknown>;
  return (
    typeof record["signature"] === "string" &&
    ROOT_CAUSE_SIGNATURE.test(record["signature"]) &&
    typeof record["ops"] === "string" &&
    typeof record["invariant"] === "string" &&
    typeof record["delta"] === "string" &&
    typeof record["subsystem"] === "string" &&
    rootCauseSignature({
      ops: record["ops"],
      invariant: record["invariant"],
      delta: record["delta"],
      subsystem: record["subsystem"],
    }) === record["signature"]
  );
};
