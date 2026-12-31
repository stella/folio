/** Small pieces cost more than the text they make, so few are kept. */
const PARTS_PER_JOIN = 4096;

/**
 * JSON with object keys in a fixed order, for comparing two values that were
 * built by different code paths.
 *
 * `JSON.stringify` writes keys in insertion order, so two objects holding the
 * same properties compare unequal whenever one was assembled in a different
 * sequence — which is what happens whenever a parsed record is compared with a
 * rebuilt one. `undefined` members are omitted, so an absent property and one
 * explicitly set to `undefined` read alike. `blankKeysOf` names the members of
 * an object that are written as `null`.
 */
export const canonicalJson = (
  value: unknown,
  blankKeysOf?: (value: object) => RegExp | undefined,
): string => {
  // One list for the whole value: joining at each level would copy a long
  // string once for every object around it.
  let text = "";
  let parts: string[] = [];
  const write = (item: unknown): void => {
    if (parts.length > PARTS_PER_JOIN) {
      text += parts.join("");
      parts = [];
    }
    if (
      item === null ||
      item === undefined ||
      typeof item === "function" ||
      typeof item === "symbol"
    ) {
      parts.push("null");
    } else if (Array.isArray(item)) {
      parts.push("[");
      for (let index = 0; index < item.length; index += 1) {
        if (index > 0) parts.push(",");
        if (index in item) write(item[index]);
      }
      parts.push("]");
    } else if (typeof item === "object") {
      const blank = blankKeysOf?.(item);
      const entries = Object.entries(item)
        .map(([key, entry]) => [key, blank?.test(key) ? null : entry] as const)
        .filter(([, entry]) => entry !== undefined)
        .toSorted(([left], [right]) => left.localeCompare(right));
      parts.push("{");
      for (const [index, [key, entry]] of entries.entries()) {
        parts.push(`${index > 0 ? "," : ""}${JSON.stringify(key)}:`);
        write(entry);
      }
      parts.push("}");
    } else {
      parts.push(JSON.stringify(item));
    }
  };
  write(value);
  return text + parts.join("");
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
