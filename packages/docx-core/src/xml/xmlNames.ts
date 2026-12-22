/**
 * What folio takes for an element or attribute name, decided once: the reader
 * refuses what it refuses, admission admits only what a save can write, and
 * the save's output check passes what admission admitted.
 */

/** XML 1.0 (Fifth Edition) §2.3 `NameStartChar` and `NameChar`. */
const NAME_START_CHARACTER = String.raw`:A-Z_a-z\u{C0}-\u{D6}\u{D8}-\u{F6}\u{F8}-\u{2FF}\u{370}-\u{37D}\u{37F}-\u{1FFF}\u{200C}-\u{200D}\u{2070}-\u{218F}\u{2C00}-\u{2FEF}\u{3001}-\u{D7FF}\u{F900}-\u{FDCF}\u{FDF0}-\u{FFFD}\u{10000}-\u{EFFFF}`;
const NAME_CHARACTER = String.raw`${NAME_START_CHARACTER}\-.0-9\u{B7}\u{300}-\u{36F}\u{203F}-\u{2040}`;
const XML_NAME = new RegExp(
  `^[${NAME_START_CHARACTER}][${NAME_CHARACTER}]*$`,
  "u",
);

/** XML 1.0 §2.3 `Name`. */
export const isXmlName = (name: string): boolean => XML_NAME.test(name);

/** Namespaces in XML 1.0 §3 `NCName`: a `Name` with no colon, so a prefix or a local name. */
export const isXmlNcName = (name: string): boolean =>
  !name.includes(":") && XML_NAME.test(name);

/**
 * Whether folio refuses a name XML allows: one named like a built-in object
 * property. Every folio reader keys plain objects by name, so a part holding
 * one is a part none of them can read. Only a whole written name can be one;
 * a prefixed name never is.
 */
export const isReservedXmlName = (name: string): boolean => {
  switch (name) {
    case "__defineGetter__":
    case "__defineSetter__":
    case "__lookupGetter__":
    case "__lookupSetter__":
    case "__proto__":
    case "constructor":
    case "hasOwnProperty":
    case "prototype":
    case "toString":
    case "valueOf":
      return true;
    default:
      return false;
  }
};
