import { beforeAll, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import * as v from "valibot";

import {
  DOCUMENT_OP_SCHEMA_VERSION,
  ID_KIND_LIMITS,
  ID_LEASE_KINDS,
} from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Document } from "../types/document";
import {
  createRoomPeers,
  emptyRoomCoverage,
} from "./__tests__/canonicalRoomPeers";
import {
  type CanonicalRoomRecord,
  decodeRoomRecord,
  restoreCanonicalRoomAuthority,
} from "./canonicalRoomAuthority";
import { createCanonicalMemoryRoom } from "./canonicalRoomTransport";

setDefaultTimeout(propertyTestTimeout(30_000));

/*
 * A store that checks what it takes with `decodeRoomRecord` never takes a
 * record that cannot be restored: a leased block the decoder accepts is one
 * the lease table takes, alone over a fresh document. Whether it overlaps
 * another block is the restore's to refuse. The candidates are blocks of
 * every kind, a bogus one included, with ids around 1 and around each kind's
 * limit, and numbers that are not ids at all.
 */

const KINDS = Object.values(ID_LEASE_KINDS);
const LIMITS = KINDS.map((kind) => ID_KIND_LIMITS[kind]);

const idCandidate = fc.oneof(
  fc.integer({ min: -2, max: 20 }),
  fc.constantFrom(
    ...LIMITS.flatMap((limit) => [limit - 1, limit, limit + 1]),
    Number.MAX_SAFE_INTEGER,
    Number.MAX_SAFE_INTEGER + 2,
    Number.NaN,
    Number.POSITIVE_INFINITY,
    -0,
    1.5,
  ),
  fc.double(),
);

const leasedCandidate = fc.record({
  type: fc.constant("leased"),
  grant: fc.record({
    actor: fc.oneof(fc.constant(""), fc.string({ maxLength: 8 })),
    block: fc.record({
      kind: fc.constantFrom(...KINDS, "bogus"),
      start: idCandidate,
      end: idCandidate,
    }),
  }),
});

let document: Document;
beforeAll(async () => {
  document = (await createRoomPeers(emptyRoomCoverage())).base;
});

const restoresAlone = (record: CanonicalRoomRecord): boolean =>
  restoreCanonicalRoomAuthority({ document, records: [record] }).isOk();

type Decoder = (value: unknown) => CanonicalRoomRecord | undefined;

const decodedRestoresAlone = (decode: Decoder) =>
  fc.property(leasedCandidate, (value) => {
    const record = decode(value);
    if (record !== undefined) expect(restoresAlone(record)).toBe(true);
  });

/** The defect: a block of any numbers is taken, as its shape allows. */
const SHAPE = v.object({
  type: v.literal("leased"),
  grant: v.object({
    actor: v.pipe(v.string(), v.minLength(1)),
    block: v.object({
      kind: v.picklist(KINDS),
      start: v.number(),
      end: v.number(),
    }),
  }),
});
const shapeOnly: Decoder = (value) => {
  const parsed = v.safeParse(SHAPE, value);
  return parsed.success ? parsed.output : undefined;
};

test("a leased record the decoder accepts restores alone over a fresh document", () => {
  assertProperty(decodedRestoresAlone(decodeRoomRecord), {
    numRuns: 500,
    id: "canonical room records restore alone",
  });
});

test("the property catches a decoder that checks only a record's shape", () => {
  const result = fc.check(
    decodedRestoresAlone(shapeOnly),
    propertyConfig({ numRuns: 500, endOnFailure: true }),
  );
  expect(result.failed).toBe(true);
});

const inRange = fc.constantFrom(...KINDS).chain((kind) =>
  fc.integer({ min: 1, max: ID_KIND_LIMITS[kind] - 1 }).chain((start) =>
    fc.record({
      kind: fc.constant(kind),
      start: fc.constant(start),
      end: fc.integer({ min: start + 1, max: ID_KIND_LIMITS[kind] }),
    }),
  ),
);

test("the decoder takes every block in range", () => {
  assertProperty(
    fc.property(inRange, (block) => {
      const record = decodeRoomRecord({
        type: "leased",
        grant: { actor: "actor-0", block },
      });
      expect(record).toBeDefined();
      if (record !== undefined) expect(restoresAlone(record)).toBe(true);
    }),
    { numRuns: 200, id: "canonical room records in range" },
  );
});

test("a room built from a package that states no reader captures refuses at construction", () => {
  const { readerCaptures, ...unread } = document.package;
  expect(readerCaptures).toBeDefined();
  const without: Document = { ...document, package: unread };
  expect(() =>
    restoreCanonicalRoomAuthority({ document: without, records: [] }),
  ).toThrow("reader's captures");
  expect(() =>
    createCanonicalMemoryRoom({ document: without, snapshot: "base" }),
  ).toThrow("reader's captures");
  expect(restoreCanonicalRoomAuthority({ document, records: [] }).isOk()).toBe(
    true,
  );
});

test("the decoder refuses a batch numbered below revision 1", () => {
  const batch = {
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    opId: "op",
    actor: "actor-0",
    baseRev: 0,
    ops: [],
  };
  expect(
    decodeRoomRecord({ type: "sequenced", batch: { ...batch, revision: 0 } }),
  ).toBeUndefined();
  expect(
    decodeRoomRecord({ type: "sequenced", batch: { ...batch, revision: 1 } }),
  ).toBeDefined();
});
