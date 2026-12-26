/**
 * A grid change's snapshot keeps its unstated columns across the wire.
 *
 * `w:w` is optional on a `w:gridCol`, and a snapshot column that stated no
 * width is written back without one. A table sent to a peer crosses JSON, so
 * the property sends a table whose `w:tblGridChange` mixes stated and
 * unstated columns through the wire, applies it, saves, and reads the
 * snapshot back column for column.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  applyDocumentOps,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  validateDocumentBatch,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Document } from "../types/document";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
].join(" ");

const documentOf = async (body: string): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body>${body}<w:sectPr/></w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

const gridColumn = (width: number | undefined) =>
  width === undefined ? "<w:gridCol/>" : `<w:gridCol w:w="${width}"/>`;

/** A one-row table whose grid change snapshots `snapshot`. */
const tableXml = (snapshot: readonly (number | undefined)[]) => {
  const cells = snapshot
    .map(
      (_, index) =>
        `<w:tc><w:p w14:paraId="2000000${index}"><w:r><w:t>c</w:t></w:r></w:p></w:tc>`,
    )
    .join("");
  const live = snapshot.map(() => '<w:gridCol w:w="1000"/>').join("");
  return `<w:tbl><w:tblPr/><w:tblGrid>${live}<w:tblGridChange w:id="7"><w:tblGrid>${snapshot.map(gridColumn).join("")}</w:tblGrid></w:tblGridChange></w:tblGrid><w:tr>${cells}</w:tr></w:tbl>`;
};

const PARAGRAPH = '<w:p w14:paraId="10000001"><w:r><w:t>a</w:t></w:r></w:p>';

/** The `w:gridCol`s of the saved `w:tblGridChange`, as written. */
const savedSnapshot = async (saved: ArrayBuffer | Uint8Array) => {
  const zip = await ZipArchive.read(saved);
  const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
  const change = /<w:tblGridChange\b[^>]*>([\s\S]*?)<\/w:tblGridChange>/u.exec(
    xml,
  );
  return [...(change?.[1] ?? "").matchAll(/<w:gridCol\b[^>]*\/>/gu)].map(
    ([column]) => column,
  );
};

test("a grid change sent over the wire keeps each snapshot column's stated or unstated width", async () => {
  await assertProperty(
    fc.property(
      fc.array(
        fc.option(fc.integer({ min: 1, max: 9000 }), { nil: undefined }),
        {
          minLength: 1,
          maxLength: 4,
        },
      ),
      async (snapshot) => {
        const source = await documentOf(tableXml(snapshot) + PARAGRAPH);
        const table = source.package.document.content.find(
          (block) => block.type === "table",
        );
        if (table?.type !== "table")
          throw new Error("The source has no table.");
        const target = await documentOf(PARAGRAPH);
        const batch = (sent: unknown) =>
          validateDocumentBatch(
            JSON.parse(
              JSON.stringify({
                schema: DOCUMENT_OP_SCHEMA_VERSION,
                opId: "insert-table",
                actor: "peer",
                baseRev: 0,
                ops: [
                  {
                    type: DOCUMENT_OP_TYPES.INSERT_TABLE,
                    story: OP_STORIES.MAIN,
                    at: { type: "before", blockId: "10000001" },
                    table: sent,
                  },
                ],
              }),
            ),
          );
        // A null column, what JSON makes of an `undefined` entry, is refused.
        const nulled: unknown = JSON.parse(JSON.stringify(table));
        Reflect.set(
          Reflect.get(
            Reflect.get(
              Reflect.get(Object(nulled), "formatting"),
              "gridChange",
            ),
            "columns",
          ),
          0,
          null,
        );
        expect(batch(nulled).isErr()).toBe(true);
        const decoded = batch(table);
        if (decoded.isErr())
          throw new Error(`wire refused: ${decoded.error.message}`);
        const applied = applyDocumentOps(target, decoded.value.ops);
        if (applied.isErr())
          throw new Error(`apply refused: ${applied.error.message}`);
        const saved = await repackDocx(applied.value.document, {
          updateModifiedDate: false,
        });
        expect(await savedSnapshot(saved)).toEqual(snapshot.map(gridColumn));
      },
    ),
    {
      id: "a grid change sent over the wire keeps each snapshot column's stated or unstated width",
      examples: [[[undefined]], [[1200, undefined, 800]]],
    },
  );
});
