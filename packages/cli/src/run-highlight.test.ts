import { expect, test } from "bun:test";

import { elementToXml, parseXml } from "@stll/folio-core/docx/xmlParser";

import { childElements, type XmlElement } from "./ooxml-package";
import { dropRunHighlight } from "./run-highlight";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const runOf = (properties: string): XmlElement => {
  const root = parseXml(
    `<w:r xmlns:w="${W}"><w:rPr>${properties}</w:rPr><w:t>x</w:t></w:r>`,
  );
  const run = childElements(root).at(0);
  if (run === undefined) throw new Error("no run");
  return run;
};

test("drops a highlight and light highlighter shading, keeping other formatting", () => {
  const run = runOf(
    '<w:b/><w:highlight w:val="cyan"/><w:shd w:val="clear" w:color="auto" w:fill="C0C0C0"/><w:sz w:val="22"/>',
  );
  expect(dropRunHighlight(run)).toBe(true);
  expect(elementToXml(run)).toContain(
    '<w:rPr><w:b/><w:sz w:val="22"/></w:rPr>',
  );
  expect(dropRunHighlight(run)).toBe(false);
});

test.each([
  ['<w:highlight w:val="none"/>', "an explicit no-highlight"],
  ['<w:shd w:val="clear" w:fill="000080"/>', "a dark fill"],
  [
    '<w:shd w:val="clear" w:fill="FFFF00" w:themeFill="accent1"/>',
    "a theme fill",
  ],
  ['<w:shd w:val="pct25" w:color="auto" w:fill="FFFF00"/>', "a patterned fill"],
  [
    '<w:rPrChange w:id="1" w:author="A"><w:rPr><w:highlight w:val="yellow"/></w:rPr></w:rPrChange>',
    "a tracked change's old properties",
  ],
])("keeps %s (%s)", (properties) => {
  const run = runOf(properties);
  expect(dropRunHighlight(run)).toBe(false);
  expect(elementToXml(run)).toContain(properties);
});
