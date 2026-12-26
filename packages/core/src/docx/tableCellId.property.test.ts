/** A table cell's authored identifier survives every editor projection. */

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document, Table } from "../types/document";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import {
  serializeTable,
  serializeTableCell,
} from "./serializer/tableSerializer";
import { parseTable } from "./tableParser";
import { parseXmlDocument } from "./xmlParser";

const WORD_NAMESPACE =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT_WORD_NAMESPACE =
  "http://purl.oclc.org/ooxml/wordprocessingml/main";

const cellId = fc
  .array(
    fc.constantFrom(
      ..."ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-",
    ),
    {
      minLength: 1,
      maxLength: 32,
    },
  )
  .map((characters) => characters.join(""));
const namespacePrefix = fc.constantFrom("w", "word");
const namespaceProfile = fc.constantFrom(WORD_NAMESPACE, STRICT_WORD_NAMESPACE);

const tableHolding = (id: string, prefix: string, namespace: string): Table => {
  const root = parseXmlDocument(
    `<${prefix}:tbl xmlns:${prefix}="${namespace}">` +
      `<${prefix}:tblGrid><${prefix}:gridCol/></${prefix}:tblGrid>` +
      `<${prefix}:tr><${prefix}:tc ${prefix}:id="${id}">` +
      `<${prefix}:p/></${prefix}:tc></${prefix}:tr></${prefix}:tbl>`,
  );
  if (!root) {
    panic("The table-cell identity fixture XML did not parse.");
  }
  const table = parseTable(root, null, null, null, null, null);
  if (!table) {
    panic("The table-cell identity fixture did not parse.");
  }
  return table;
};

const documentHolding = (table: Table): Document => ({
  package: { document: { content: [table] } },
});

describe("table-cell identifiers", () => {
  test(
    "every authored identifier survives the editor projection and save",
    async () => {
      await fc.assert(
        fc.property(
          cellId,
          namespacePrefix,
          namespaceProfile,
          (id, prefix, namespace) => {
            const source = documentHolding(tableHolding(id, prefix, namespace));
            const prose = toProseDoc(source);
            const cloned = prose.type.schema.nodeFromJSON(prose.toJSON());
            const projectedDocument = fromProseDoc(cloned, source, {
              reuse: "none",
              stylesheetSource: { type: "package" },
            });
            const projected = projectedDocument.package.document.content.at(0);
            if (projected?.type !== "table") {
              panic("The editor projection lost the table.");
            }

            expect(projected.rows.at(0)?.cells.at(0)?.id).toBe(id);
            expect(serializeTable(projected, serializeParagraph)).toContain(
              `<w:tc w:id="${id}">`,
            );
          },
        ),
        propertyConfig({ numRuns: 100 }),
      );
    },
    propertyTestTimeout(30_000),
  );

  test("escapes an authored identifier at the XML boundary", () => {
    expect(
      serializeTableCell(
        {
          type: "tableCell",
          id: 'cell&"id',
          content: [{ type: "paragraph", content: [] }],
        },
        serializeParagraph,
      ),
    ).toContain('w:id="cell&amp;&quot;id"');
  });
});
