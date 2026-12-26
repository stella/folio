import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { wellFormedXmlIssues } from "@stll/docx-core/xml";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { scanWrittenDocument } from "./writtenDocument";

test(
  "collecting spelling never turns a bounded XML verdict into an exception",
  async () => {
    const name = fc.oneof(
      fc.constantFrom("p", ":a", "w:p", "x:", "x:y:z", "xmlns:w", "a:b"),
      fc.string({ maxLength: 12 }),
    );
    const fragment = fc.oneof(
      name.map((tag) => `<${tag}/>`),
      name.map((attr) => `<w:p ${attr}="1"/>`),
      fc.string({ maxLength: 48 }),
    );
    await fc.assert(
      fc.property(fc.array(fragment, { maxLength: 8 }), (parts) => {
        const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${parts.join("")}</w:document>`;
        const expected = wellFormedXmlIssues(xml, {
          namespaces: "require-bound-prefixes",
        });
        expect(scanWrittenDocument(xml).issues).toEqual(expected);
      }),
      propertyConfig({ numRuns: 100 }),
    );
  },
  propertyTestTimeout(5000),
);
