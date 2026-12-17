/**
 * Strict reading of the plain objects public entries take: the document
 * operation batch, XML patch proposals, and the options objects of the
 * reviewer's edit and review entries. An object is held to exactly the keys
 * its type declares; a key the entry does not read is refused rather than
 * ignored, because an ignored option silently changes what the call does
 * (a `mode` put in the options instead of the batch applies tracked changes).
 */

import { panic, TaggedError, type TaggedErrorClass } from "better-result";

export const isPlainObject = (
  value: unknown,
): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

/** The first own key of `value` outside `allowedKeys`. */
export const findUnexpectedKey = (
  value: Record<string, unknown>,
  allowedKeys: readonly string[],
): string | undefined =>
  Object.keys(value).find((key) => !allowedKeys.includes(key));

const InvalidFolioOptionsErrorBase: TaggedErrorClass<"InvalidFolioOptionsError"> =
  TaggedError("InvalidFolioOptionsError");

/**
 * An options object a public entry refused: an unknown key, a missing
 * required key, or a value outside its domain. Nothing was applied.
 */
export class InvalidFolioOptionsError extends InvalidFolioOptionsErrorBase<{
  message: string;
  /** The entry the options were passed to. */
  entry: string;
  path: string;
  reason: string;
}> {}

/** A value domain, and how a refusal names it. */
type FolioOptionRule =
  | {
      readonly kind: "value";
      readonly expected: string;
      readonly accepts: (value: unknown) => boolean;
    }
  | { readonly kind: "object"; readonly fields: FolioOptionFieldsShape };

type FolioOptionPresence = "required" | "optional";

type FolioOptionField<
  Presence extends FolioOptionPresence = FolioOptionPresence,
> = { readonly presence: Presence; readonly rule: FolioOptionRule };

type FolioOptionFieldsShape = Readonly<Record<string, FolioOptionField>>;

/** `"optional"` when any member of `T` may omit `K`. */
type PresenceOf<T, K extends PropertyKey> = "optional" extends (
  T extends unknown
    ? K extends keyof T
      ? Partial<Pick<T, K>> extends Pick<T, K>
        ? "optional"
        : "required"
      : "optional"
    : never
)
  ? "optional"
  : "required";

type KeysOfAnyMember<T> = T extends unknown ? keyof T : never;

/**
 * One field per key of `T`, each marked required or optional as `T` marks
 * it. Declare a spec's fields with `as const satisfies FolioOptionFields<T>`:
 * a key added to `T` without a field, a field for a key `T` lacks, and a
 * presence that disagrees with `T` all fail to compile.
 */
export type FolioOptionFields<T> = {
  readonly [K in KeysOfAnyMember<T>]-?: FolioOptionField<PresenceOf<T, K>>;
};

/** Where and why {@link FolioOptionsSpec.refine} refuses a combination. */
type FolioOptionsRefusal = { readonly path: string; readonly reason: string };

export type FolioOptionsSpec = {
  /** The entry as a refusal names it, e.g. `FolioDocxReviewer.save`. */
  readonly entry: string;
  readonly fields: FolioOptionFieldsShape;
  /** Keys that belong somewhere else, with what to do instead. */
  readonly misplaced?: Readonly<Record<string, string>>;
  /** A rule over several fields, run once every field passed. */
  readonly refine?: (
    value: Readonly<Record<string, unknown>>,
  ) => FolioOptionsRefusal | null;
};

export const requiredOption = (
  rule: FolioOptionRule,
): FolioOptionField<"required"> => ({ presence: "required", rule });

export const optionalOption = (
  rule: FolioOptionRule,
): FolioOptionField<"optional"> => ({ presence: "optional", rule });

export const valueRule = (
  expected: string,
  accepts: (value: unknown) => boolean,
): FolioOptionRule => ({ kind: "value", expected, accepts });

export const objectRule = (
  fields: FolioOptionFieldsShape,
): FolioOptionRule => ({
  kind: "object",
  fields,
});

/**
 * One of a string union's members. Pass the union's total map
 * (`as const satisfies Record<Union, true>`), so a member added to the union
 * must be added here.
 */
export const memberRule = (
  domain: Readonly<Record<string, true>>,
): FolioOptionRule => {
  const members = Object.keys(domain);
  return valueRule(
    members.map((member) => JSON.stringify(member)).join(" or "),
    (value) => typeof value === "string" && Object.hasOwn(domain, value),
  );
};

export const STRING_OPTION_RULE: FolioOptionRule = valueRule(
  "a string",
  (value) => typeof value === "string",
);

export const BOOLEAN_OPTION_RULE: FolioOptionRule = valueRule(
  "a boolean",
  (value) => typeof value === "boolean",
);

type AssertFieldsOptions = {
  spec: FolioOptionsSpec;
  fields: FolioOptionFieldsShape;
  value: unknown;
  path: string;
};

const refuse = (
  entry: string,
  { path, reason }: FolioOptionsRefusal,
): never => {
  throw new InvalidFolioOptionsError({
    message: `Invalid ${entry} options at ${path}: ${reason}.`,
    entry,
    path,
    reason,
  });
};

const assertFields = ({
  spec,
  fields,
  value,
  path,
}: AssertFieldsOptions): Readonly<Record<string, unknown>> => {
  if (!isPlainObject(value))
    return refuse(spec.entry, { path, reason: "expected an object" });
  const allowedKeys = Object.keys(fields);
  const unexpected = findUnexpectedKey(value, allowedKeys);
  if (unexpected !== undefined) {
    const misplaced = path === "$" ? spec.misplaced?.[unexpected] : undefined;
    return refuse(spec.entry, {
      path: `${path}.${unexpected}`,
      reason: `unexpected property; ${
        misplaced ?? `expected only ${allowedKeys.join(", ")}`
      }`,
    });
  }
  for (const [key, { presence, rule }] of Object.entries(fields)) {
    const fieldPath = `${path}.${key}`;
    const candidate = value[key];
    if (candidate === undefined) {
      if (presence === "required")
        refuse(spec.entry, {
          path: fieldPath,
          reason: `required; expected ${describeRule(rule)}`,
        });
      continue;
    }
    switch (rule.kind) {
      case "value":
        if (!rule.accepts(candidate))
          refuse(spec.entry, {
            path: fieldPath,
            reason: `expected ${rule.expected}`,
          });
        break;
      case "object":
        assertFields({
          spec,
          fields: rule.fields,
          value: candidate,
          path: fieldPath,
        });
        break;
      default: {
        const unreachable: never = rule;
        panic("Unknown option rule", { rule: unreachable });
      }
    }
  }
  return value;
};

const describeRule = (rule: FolioOptionRule): string => {
  switch (rule.kind) {
    case "value":
      return rule.expected;
    case "object":
      return `an object with ${Object.keys(rule.fields).join(", ")}`;
    default: {
      const unreachable: never = rule;
      return panic("Unknown option rule", { rule: unreachable });
    }
  }
};

/**
 * Refuse an options object that is not exactly what `spec` declares, with
 * an {@link InvalidFolioOptionsError} naming the path and what to pass.
 * Valid options are left as they are.
 */
export const assertFolioOptions = (
  spec: FolioOptionsSpec,
  value: unknown,
): void => {
  const checked = assertFields({ spec, fields: spec.fields, value, path: "$" });
  const refusal = spec.refine?.(checked);
  if (refusal) refuse(spec.entry, refusal);
};
