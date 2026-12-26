/** Foreign namespace admission: deterministic across replicas, never mutating what it was given. */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, Paragraph } from "../../model/document";
import {
  claimForeignNamespaces,
  foreignAttributesOf,
  type ForeignNamespaces,
} from "../../model/foreignNamespaces";
import { OOXML_NS } from "../../xml/xmlNamespaceContext";
import { applyDocumentOp } from "../apply";
import { DOCUMENT_OP_TYPES, type InsertBlocksOp, OP_STORIES } from "../types";

setDefaultTimeout(propertyTestTimeout(120_000));

const URIS = [
  "urn:example:a",
  "urn:example:b",
  "urn:example:c",
  "urn:example:d",
] as const;
// Preferences that collide with one another, with a numbered variant, with a
// fixed-table prefix, with the prefixes XML reserves in any case, and one
// that is no XML name at all.
const PREFERRED = [
  "x",
  "y",
  "x2",
  "w",
  "xml",
  "xmlns",
  "XMLfoo",
  "1bad",
] as const;

const foreignArbitrary = fc.record({
  uri: fc.constantFrom(...URIS),
  preferredPrefix: fc.constantFrom(...PREFERRED),
  compatibility: fc.constantFrom("ignorable", "required"),
  value: fc.string({ unit: fc.constantFrom("a", "&", '"'), maxLength: 4 }),
});

const opArbitrary = fc.array(
  fc.array(foreignArbitrary, { minLength: 0, maxLength: 3 }),
  { minLength: 1, maxLength: 3 },
);

const caseArbitrary = fc.record({
  // What the read assigned: prefixes the document already writes.
  existing: fc.uniqueArray(
    fc.record({
      prefix: fc.constantFrom("x", "y", "x3"),
      uri: fc.constantFrom(...URIS),
      compatibility: fc.constantFrom("ignorable", "required"),
    }),
    { selector: ({ prefix }) => prefix, maxLength: 2 },
  ),
  // What kept roots bind: a prefix bound to several URIs is free for none.
  rootBindings: fc.array(
    fc.record({
      prefix: fc.constantFrom("x", "y", "z", "x2"),
      uri: fc.constantFrom(...URIS),
    }),
    { maxLength: 3 },
  ),
  ops: fc.array(opArbitrary, { minLength: 1, maxLength: 4 }),
});

type Case =
  typeof caseArbitrary extends fc.Arbitrary<infer Value> ? Value : never;

const documentOf = ({ existing }: Case): Document => {
  const prefixes = new Map(
    existing
      .filter(
        (entry, index) =>
          existing.findIndex(({ uri }) => uri === entry.uri) === index,
      )
      .map(({ prefix, uri, compatibility }) => [
        prefix,
        { uri, compatibility },
      ]),
  );
  const foreignNamespaces: ForeignNamespaces = { prefixes };
  return {
    package: {
      document: {
        content: [{ type: "paragraph", paraId: "00000001", content: [] }],
      },
      foreignNamespaces,
    },
  };
};

const insertOf = (
  paragraphs: Case["ops"][number],
  index: number,
): InsertBlocksOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
  story: OP_STORIES.MAIN,
  at: { type: "after", blockId: "00000001" },
  blocks: paragraphs.map((attributes, offset): Paragraph => ({
    type: "paragraph",
    paraId: (0x100 + index * 16 + offset).toString(16).padStart(8, "0"),
    content: [],
    preservedAttributes: attributes.map(
      ({ uri, preferredPrefix, compatibility, value }, position) => ({
        namespace: uri,
        name: `a${position}`,
        value,
        foreignNamespace: { preferredPrefix, compatibility },
      }),
    ),
  })),
});

const apply = (document: Document, op: InsertBlocksOp) => {
  const applied = applyDocumentOp(document, op);
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

const snapshot = (value: ForeignNamespaces | undefined) =>
  value === undefined
    ? undefined
    : {
        prefixes: [...value.prefixes],
      };

const RESERVED = new Set([...Object.keys(OOXML_NS), "xml", "xmlns"]);

test("foreign namespace admission is deterministic and leaves its inputs alone", async () => {
  await assertProperty(
    fc.property(caseArbitrary, (testCase) => {
      const initial = documentOf(testCase);
      let left = initial;
      let right = structuredClone(initial);
      for (const [index, paragraphs] of testCase.ops.entries()) {
        const op = insertOf(paragraphs, index);
        const sentOp = structuredClone(op);
        const before = left;
        const beforeMap = before.package.foreignNamespaces;
        const beforeSnapshot = snapshot(beforeMap);
        left = apply(left, op);
        right = apply(right, structuredClone(op));
        // An op never writes into the map or payload it was handed: undo
        // snapshots and peers share them.
        expect(before.package.foreignNamespaces).toBe(beforeMap);
        expect(snapshot(beforeMap)).toEqual(beforeSnapshot);
        expect(op).toEqual(sentOp);
        // Two replicas of the same ops agree on every prefix.
        expect(snapshot(right.package.foreignNamespaces)).toEqual(
          snapshot(left.package.foreignNamespaces),
        );
        expect(right).toEqual(left);
      }
      const finalMap = left.package.foreignNamespaces;
      const prefixes = finalMap?.prefixes ?? new Map();
      const initialPrefixes =
        initial.package.foreignNamespaces?.prefixes ?? new Map();
      // Prefixes the read assigned keep their namespace.
      for (const [prefix, { uri }] of initialPrefixes)
        expect(prefixes.get(prefix)?.uri).toBe(uri);
      // One prefix per namespace, none reserved, none a kept root binds to
      // another namespace.
      const uris = [...prefixes.values()].map(({ uri }) => uri);
      expect(new Set(uris).size).toBe(uris.length);
      for (const prefix of prefixes.keys()) {
        // XML reserves every prefix starting with `xml`, in any case.
        expect(prefix).not.toMatch(/^xml/iu);
        if (initialPrefixes.has(prefix)) continue;
        expect(RESERVED.has(prefix)).toBe(false);
        expect(prefix).toMatch(/^[A-Za-z_][\w.-]*$/u);
      }
      const saved = structuredClone(left.package.document);
      claimForeignNamespaces({
        records: saved,
        conflicts: (prefix, uri) =>
          testCase.rootBindings.some(
            (entry) => entry.prefix === prefix && entry.uri !== uri,
          ),
      });
      for (const { namespace, foreignNamespace } of foreignAttributesOf(
        saved,
      )) {
        for (const bound of testCase.rootBindings)
          if (bound.prefix === foreignNamespace.preferredPrefix)
            expect(namespace).toBe(bound.uri);
      }
      // Every admitted record spells its namespace's prefix, and the map says
      // ignorable when any record did.
      for (const attribute of foreignAttributesOf(left.package.document)) {
        const binding = prefixes.get(
          attribute.foreignNamespace.preferredPrefix,
        );
        expect(binding?.uri).toBe(attribute.namespace);
        if (attribute.foreignNamespace.compatibility === "ignorable")
          expect(binding?.compatibility).toBe("ignorable");
      }
    }),
    {
      id: "foreign namespace admission is deterministic across replicas and leaves its inputs alone",
      numRuns: 200,
    },
  );
});

test("a pasted namespace under a prefix the document writes for another one is renumbered", () => {
  const rootBindings = [
    { prefix: "x2", uri: URIS[2] },
  ] satisfies Case["rootBindings"];
  const bound = (prefix: string) =>
    rootBindings.some((entry) => entry.prefix === prefix);
  const document = documentOf({
    existing: [{ prefix: "x", uri: URIS[0], compatibility: "required" }],
    rootBindings,
    ops: [],
  });
  const pasted = apply(
    document,
    insertOf(
      [
        [
          {
            uri: URIS[1],
            preferredPrefix: "x",
            compatibility: "ignorable",
            value: "v",
          },
        ],
      ],
      0,
    ),
  );
  expect(pasted.package.foreignNamespaces?.prefixes.get("x2")?.uri).toBe(
    URIS[1],
  );
  const saved = claimForeignNamespaces({
    records: structuredClone(pasted.package.document),
    prefixes: document.package.foreignNamespaces?.prefixes ?? new Map(),
    conflicts: bound,
  });
  // Save numbers from the admitted spelling x2.
  expect(bound("x2")).toBe(true);
  expect(bound("x22")).toBe(false);
  expect(pasted.package.foreignNamespaces?.prefixes.has("x22")).toBe(false);
  expect(snapshot(saved)?.prefixes).toEqual([
    ["x", { uri: URIS[0], compatibility: "required" }],
    ["x22", { uri: URIS[1], compatibility: "ignorable" }],
  ]);
  expect(document.package.foreignNamespaces?.prefixes.size).toBe(1);
});
