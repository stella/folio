import fc from "fast-check";

/**
 * Named symptoms for property tests.
 *
 * A bare `expect(actual).toEqual(expected)` fails with the matcher's name and
 * a value diff, so every defect a property finds files under one identity.
 * `expectInvariant` names the invariant that broke and lists where the values
 * differ as typed difference lines:
 *
 *     [invariant:review.accept-equals-direct] Accepting a tracked operation gives the direct result
 *     [2:insertion].author: "A" → undefined
 *
 * The first line is what the root-cause signature reads as the broken
 * invariant (test/consumer-scenarios/support/root-cause.ts); the difference
 * lines give its typed delta: which fields differ, between what kinds of
 * values and which entry types, with positions, ids and text left out there.
 */

/** Invariant ids: lower-case dotted or dashed words, never values. */
const INVARIANT_ID = /^[a-z0-9][a-z0-9.-]*$/u;
const MAX_DIFFERENCES = 8;
const MAX_VALUE = 200;

export class InvariantViolation extends Error {
  readonly invariant: string;
  readonly differences: readonly string[];

  constructor(
    invariant: string,
    title: string,
    differences: readonly string[],
    options?: ErrorOptions,
  ) {
    super(
      [`[invariant:${invariant}] ${title}`, ...differences].join("\n"),
      options,
    );
    this.name = "InvariantViolation";
    this.invariant = invariant;
    this.differences = differences;
  }
}

/** `:<type>` for an entry with a string `type` (a change, a block), else nothing. */
const typeTag = (value: unknown): string => {
  const type =
    typeof value === "object" && value !== null
      ? (value as { type?: unknown }).type
      : undefined;
  return typeof type === "string" ? `:${type}` : "";
};

const show = (value: unknown): string => {
  if (value === undefined) return "undefined";
  if (typeof value === "bigint") return `${value.toString()}n`;
  if (value instanceof Map) return show(Object.fromEntries(value));
  if (value instanceof Set) return show([...value]);
  const text = JSON.stringify(value) ?? String(value);
  return text.length > MAX_VALUE ? `${text.slice(0, MAX_VALUE)}…` : text;
};

const comparable = (value: unknown): unknown => {
  if (value instanceof Map) return Object.fromEntries(value);
  if (value instanceof Set) return [...value];
  return value;
};

/**
 * Every path where `expected` and `actual` differ (at most `limit`), as
 * `path: expected → actual`. An array entry with a `type` shows it in the
 * path (`[2:insertion].text`).
 */
export const describeDifferences = (
  expected: unknown,
  actual: unknown,
  limit = MAX_DIFFERENCES,
): string[] => {
  const out: string[] = [];
  const walk = (x: unknown, y: unknown, at: string): void => {
    if (out.length >= limit || Object.is(x, y)) return;
    const left = comparable(x);
    const right = comparable(y);
    if (
      typeof left === "object" &&
      left !== null &&
      typeof right === "object" &&
      right !== null &&
      Array.isArray(left) === Array.isArray(right)
    ) {
      const keys = [...new Set([...Object.keys(left), ...Object.keys(right)])];
      for (const key of keys) {
        const a = (left as Record<string, unknown>)[key];
        const b = (right as Record<string, unknown>)[key];
        const step = Array.isArray(left)
          ? `[${key}${typeTag(a) || typeTag(b)}]`
          : `.${key}`;
        walk(a, b, `${at}${step}`);
      }
      return;
    }
    out.push(`${at || "(root)"}: ${show(left)} → ${show(right)}`);
  };
  walk(expected, actual, "");
  return out;
};

const deepEqual = (actual: unknown, expected: unknown): boolean =>
  Bun.deepEquals(actual, expected, true);

const checkedId = (invariant: string): string => {
  if (!INVARIANT_ID.test(invariant))
    throw new Error(`Invalid invariant id ${JSON.stringify(invariant)}`);
  return invariant;
};

/**
 * Throw an `InvariantViolation` naming `invariant` when `actual` is not
 * strictly deep-equal to `expected`; the message lists where they differ.
 */
export const expectInvariant = (
  invariant: string,
  title: string,
  actual: unknown,
  expected: unknown,
): void => {
  checkedId(invariant);
  if (deepEqual(actual, expected)) return;
  const found = describeDifferences(expected, actual);
  throw new InvariantViolation(
    invariant,
    title,
    found.length > 0 ? found : ["(root): values differ → values differ"],
  );
};

/** Throw an `InvariantViolation` naming `invariant` unless `holds`; `detail` is printed, not diffed. */
export const expectHolds = (
  invariant: string,
  title: string,
  holds: boolean,
  detail: Readonly<Record<string, unknown>> = {},
): void => {
  checkedId(invariant);
  if (holds) return;
  throw new InvariantViolation(
    invariant,
    title,
    Object.entries(detail).map(([key, value]) => `${key} = ${show(value)}`),
  );
};

/** An assertion error that carries what it compared (node:assert's does). */
const compared = (
  error: unknown,
): { actual: unknown; expected: unknown } | undefined =>
  error instanceof Error &&
  Object.hasOwn(error, "actual") &&
  Object.hasOwn(error, "expected")
    ? (error as Error & { actual: unknown; expected: unknown })
    : undefined;

/**
 * `error` as this invariant's symptom. A named symptom stays as it is: the
 * innermost invariant is the first one that broke. An assertion that carries
 * its values gives typed difference lines; anything else keeps its message.
 * The original error stays the cause, so the failure's fingerprint, which
 * reads the deepest message, does not change.
 */
const named = (invariant: string, title: string, error: unknown): Error => {
  if (error instanceof InvariantViolation) return error;
  const values = compared(error);
  const message = error instanceof Error ? error.message : String(error);
  const lines =
    values === undefined
      ? message
          .split("\n")
          .filter((line) => line.trim() !== "")
          .slice(0, 40)
      : describeDifferences(values.expected, values.actual);
  return new InvariantViolation(invariant, title, lines, { cause: error });
};

/**
 * `property` with every failure named as `invariant`'s symptom (see `named`);
 * pass and precondition outcomes, generation and shrinking are unchanged.
 */
export function namedProperty<Ts>(
  invariant: string,
  title: string,
  property: fc.IAsyncProperty<Ts>,
): fc.IAsyncProperty<Ts>;
export function namedProperty<Ts>(
  invariant: string,
  title: string,
  property: fc.IProperty<Ts>,
): fc.IProperty<Ts>;
export function namedProperty<Ts>(
  invariant: string,
  title: string,
  property: fc.IRawProperty<Ts>,
): fc.IRawProperty<Ts> {
  checkedId(invariant);
  type Outcome = ReturnType<fc.IRawProperty<Ts>["run"]>;
  type Settled = Awaited<Outcome>;
  const rename = (outcome: Settled): Settled =>
    outcome === null || outcome instanceof fc.PreconditionFailure
      ? outcome
      : { ...outcome, error: named(invariant, title, outcome.error) };
  return {
    isAsync: () => property.isAsync(),
    generate: (mrng, runId) => property.generate(mrng, runId),
    shrink: (value) => property.shrink(value),
    runBeforeEach: () => property.runBeforeEach(),
    runAfterEach: () => property.runAfterEach(),
    run: (value) => {
      const outcome = property.run(value);
      return (
        outcome instanceof Promise ? outcome.then(rename) : rename(outcome)
      ) as Outcome;
    },
  };
}

/**
 * Run `body`, naming `invariant` on whatever it throws that is not already a
 * named symptom: an engine error or a bare `expect` failure inside a law keeps
 * its message and becomes this invariant's symptom. Synchronous for a
 * synchronous body.
 */
export function underInvariant<T>(
  invariant: string,
  title: string,
  body: () => T,
): T {
  checkedId(invariant);
  let result: T;
  try {
    result = body();
  } catch (error) {
    throw named(invariant, title, error);
  }
  if (result instanceof Promise) {
    return result.catch((error: unknown) => {
      throw named(invariant, title, error);
    }) as T;
  }
  return result;
}
