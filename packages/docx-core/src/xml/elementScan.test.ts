import { expect, test } from "bun:test";

import {
  getXmlSourceRange,
  scanStreamingXmlElements,
  type XmlElement,
} from "./streamingXmlParser";

test("a scan retains only requested ranges, including nested and empty elements", () => {
  const inner = '<keep a="1"/>';
  const outer = `<keep>α${inner}<skip/></keep>`;
  const xml = `<root>${outer}</root>`;
  const elements: XmlElement[] = [];
  const result = scanStreamingXmlElements(
    xml,
    ({ element, trackSourceRange }) => {
      elements.push(element);
      if (element.name === "keep") trackSourceRange();
    },
  );
  expect(result.status).toBe("scanned");
  expect(
    elements.map((element) => {
      const range = getXmlSourceRange(element);
      return range && xml.slice(range.start, range.end);
    }),
  ).toEqual([undefined, outer, inner, undefined]);
});
