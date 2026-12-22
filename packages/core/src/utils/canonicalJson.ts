/**
 * JSON with object keys in a fixed order, for comparing two values that were
 * built by different code paths.
 *
 * `JSON.stringify` writes keys in insertion order, so two objects holding the
 * same properties compare unequal whenever one was assembled in a different
 * sequence — which is what happens whenever a parsed record is compared with a
 * rebuilt one. `undefined` members are omitted, so an absent property and one
 * explicitly set to `undefined` read alike.
 */
export const canonicalJson = (value: unknown): string => {
  if (value === null || value === undefined) {
    return "null";
  }
  if (Array.isArray(value)) {
    return `[${value.map(canonicalJson).join(",")}]`;
  }
  if (typeof value !== "object") {
    return JSON.stringify(value) ?? "null";
  }
  const entries = Object.entries(value)
    .filter(([, entry]) => entry !== undefined)
    .toSorted(([left], [right]) => left.localeCompare(right));
  return `{${entries
    .map(([key, entry]) => `${JSON.stringify(key)}:${canonicalJson(entry)}`)
    .join(",")}}`;
};

/** Whether two values have the same {@link canonicalJson}, without writing it. */
export const sameCanonicalJson = (left: unknown, right: unknown): boolean => {
  if (left === right) return true;
  if (
    typeof left !== "object" ||
    typeof right !== "object" ||
    left === null ||
    right === null
  )
    return canonicalJson(left) === canonicalJson(right);
  if (Array.isArray(left) || Array.isArray(right))
    return (
      Array.isArray(left) &&
      Array.isArray(right) &&
      left.length === right.length &&
      left.every((item, index) => sameCanonicalJson(item, right[index]))
    );
  let unmatched = 0;
  for (const key of Object.keys(right))
    if (Reflect.get(right, key) !== undefined) unmatched += 1;
  for (const key of Object.keys(left)) {
    const value: unknown = Reflect.get(left, key);
    if (value === undefined) continue;
    if (!Object.hasOwn(right, key)) return false;
    const other: unknown = Reflect.get(right, key);
    if (other === undefined || !sameCanonicalJson(value, other)) return false;
    unmatched -= 1;
  }
  return unmatched === 0;
};
