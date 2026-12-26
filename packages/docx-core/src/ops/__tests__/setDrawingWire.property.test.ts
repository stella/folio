/**
 * A `setDrawing` crosses the wire only with images serialization can write:
 * the batch decoder refuses one whose `expected` or replacement image lacks
 * its size or wrap, or states either with the wrong type, before apply.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { fixtureRelationshipId } from "../../../../../test/relationshipId";
import type { Image } from "../../model/document";
import {
  BATCH_REJECTION_REASONS,
  validateDocumentBatch,
} from "../sequencing/envelope";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  type SetDrawingOp,
} from "../types";

const picture: Image = {
  type: "image",
  rId: fixtureRelationshipId("rId5"),
  size: { width: 914_400, height: 457_200 },
  wrap: { type: "square", wrapText: "bothSides" },
  docPrName: "Picture 1",
};

const MALFORMATIONS = {
  "no size": ({ size: _size, ...rest }: Image) => rest,
  "no wrap": ({ wrap: _wrap, ...rest }: Image) => rest,
  "a size in words": (image: Image) => ({
    ...image,
    size: { width: "wide", height: image.size.height },
  }),
  "a size without a height": (image: Image) => ({
    ...image,
    size: { width: image.size.width },
  }),
  "a wrap of no kind": (image: Image) => ({
    ...image,
    wrap: { type: "sideways" },
  }),
  "another record's kind": (image: Image) => ({ ...image, type: "shape" }),
  "a field images do not have": (image: Image) => ({ ...image, colour: "red" }),
} satisfies Record<string, (image: Image) => Record<string, unknown>>;

const batchOf = (op: Record<string, unknown>) =>
  validateDocumentBatch(
    JSON.parse(
      JSON.stringify({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: "set-drawing",
        actor: "peer",
        baseRev: 0,
        ops: [op],
      }),
    ),
  );

const wellFormed: SetDrawingOp = {
  type: DOCUMENT_OP_TYPES.SET_DRAWING,
  at: { story: OP_STORIES.MAIN, blockId: "0000B001", offset: 5 },
  expected: picture,
  image: { ...picture, size: { width: 457_200, height: 228_600 } },
};

test("a setDrawing with well-formed images crosses the wire", () => {
  expect(batchOf(wellFormed).isOk()).toBe(true);
});

test(
  "a setDrawing whose expected or replacement image is malformed is refused on the wire",
  async () => {
    await assertProperty(
      fc.property(
        fc.constantFrom(...Object.values(MALFORMATIONS)),
        fc.constantFrom("expected", "image"),
        (malform, field) => {
          const decoded = batchOf({
            ...wellFormed,
            [field]: malform(wellFormed[field]),
          });
          expect(decoded.isErr()).toBe(true);
          if (decoded.isErr())
            expect(decoded.error.reason).toBe(
              BATCH_REJECTION_REASONS.INVALID_OPERATION,
            );
        },
      ),
      {
        numRuns: 40,
        id: "a setDrawing whose expected or replacement image is malformed is refused on the wire",
      },
    );
  },
  propertyTestTimeout(10_000),
);
