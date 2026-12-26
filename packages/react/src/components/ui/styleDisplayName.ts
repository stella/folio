/**
 * The name Word shows for a built-in style. A file holds some built-in names
 * in lower case (`heading 1`, `footnote text`) or under an older word
 * (`annotation text`); Word shows them as "Heading 1" and "Comment Text". Any
 * other name is shown as the file writes it.
 */

const SHOWN_NAMES: Readonly<Record<string, string>> = {
  "annotation reference": "Comment Reference",
  "annotation subject": "Comment Subject",
  "annotation text": "Comment Text",
  caption: "Caption",
  "endnote reference": "Endnote Reference",
  "endnote text": "Endnote Text",
  "envelope address": "Envelope Address",
  "envelope return": "Envelope Return",
  footer: "Footer",
  "footnote reference": "Footnote Reference",
  "footnote text": "Footnote Text",
  header: "Header",
  "index heading": "Index Heading",
  "line number": "Line Number",
  macro: "Macro Text",
  "page number": "Page Number",
  "table of authorities": "Table of Authorities",
  "table of figures": "Table of Figures",
  "toa heading": "TOA Heading",
};

const NUMBERED_NAME = /^(?<kind>heading|index|toc) (?<level>[1-9])$/u;
const SHOWN_KINDS: Readonly<Record<string, string>> = {
  heading: "Heading",
  index: "Index",
  toc: "TOC",
};

export const styleDisplayName = (name: string): string => {
  const numbered = NUMBERED_NAME.exec(name)?.groups;
  const kind = SHOWN_KINDS[numbered?.["kind"] ?? ""];
  if (kind !== undefined) return `${kind} ${numbered?.["level"]}`;
  return Object.hasOwn(SHOWN_NAMES, name) ? (SHOWN_NAMES[name] ?? name) : name;
};
