import {
  DOCUMENT_OP_SCHEMA_VERSION,
  validateDocumentBatch,
} from "@stll/docx-core/ops";

/** An undeclared child before the first schema slot. */
export const LEADING_CHILD = { index: -1, xml: "<w:keptBefore/>" } as const;

const DELETE = Symbol("delete");
/** One value of each JSON kind, plus removing the value outright. */
export const REPLACEMENTS = [DELETE, {}, [], "x", 1, true, null] as const;
type Replacement = (typeof REPLACEMENTS)[number];
type Path = readonly (string | number)[];

const kindOf = (value: unknown): string => {
  if (value === null) return "null";
  if (Array.isArray(value)) return "array";
  return typeof value;
};

/** The path to every value under `value`, records and lists included. */
export const pathsIn = (value: unknown, prefix: Path = []): Path[] => {
  const children: [string | number, unknown][] = [];
  if (Array.isArray(value)) children.push(...value.entries());
  else if (typeof value === "object" && value !== null)
    children.push(...Object.entries(value));
  const paths: Path[] = [];
  for (const [key, item] of children) {
    const path = prefix.concat(key);
    paths.push(path, ...pathsIn(item, path));
  }
  return paths;
};

type Malformed = {
  json: unknown;
  /** Whether the model has no value of the replacement's kind at the path. */
  ofAnotherKind: boolean;
};

type MalformedOptions = {
  value: unknown;
  path: Path;
  replacement: Replacement;
  /** Whether a null at this path is a model value, as a patch's top level is. */
  nullStates: boolean;
};

/**
 * `value` as JSON with the value at `path` replaced or removed. Removing a
 * value is not of another kind: the wire may still accept it, and then the
 * save has to succeed.
 */
export const malformed = ({
  value,
  path,
  replacement,
  nullStates,
}: MalformedOptions): Malformed => {
  const json: unknown = JSON.parse(JSON.stringify(value));
  let parent: unknown = json;
  for (const key of path.slice(0, -1))
    parent = Reflect.get(Object(parent), key);
  const last = path.at(-1) ?? "";
  const original: unknown = Reflect.get(Object(parent), last);
  if (replacement === DELETE) {
    if (Array.isArray(parent) && typeof last === "number")
      parent.splice(last, 1);
    else Reflect.deleteProperty(Object(parent), last);
    return { json, ofAnotherKind: false };
  }
  Reflect.set(Object(parent), last, replacement);
  return {
    json,
    ofAnotherKind:
      replacement === null
        ? !nullStates
        : kindOf(replacement) !== kindOf(original),
  };
};

/** A one-operation batch from a peer, decoded as the wire decodes it. */
export const peerBatch = (opId: string, op: unknown) =>
  validateDocumentBatch(
    JSON.parse(
      JSON.stringify({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId,
        actor: "peer",
        baseRev: 0,
        ops: [op],
      }),
    ),
  );

/** Signed OOXML ids at and just outside the writer's two limits. */
export const WIRE_ID_BOUNDARIES = [
  [-2147483648, true],
  [2147483647, true],
  [-2147483649, false],
  [2147483648, false],
] as const;
