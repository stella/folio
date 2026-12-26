import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createCanonicalSession } from "../canonical/canonicalSession";
import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import type { Document, ParagraphContent, RunContent } from "../types/document";

const omittedLeaves = [
  { type: "instrText", text: "PAGE" },
  { type: "fieldChar", charType: "begin" },
  { type: "fieldChar", charType: "separate" },
  { type: "fieldChar", charType: "end" },
] as const satisfies readonly RunContent[];

const source = (content: ParagraphContent[]): Document => ({
  package: {
    document: { content: [{ type: "paragraph", paraId: "12345678", content }] },
  },
});

test(
  "generated omitted run leaves refuse activation without throwing or mutating their source",
  async () => {
    await assertProperty(
      fc.property(
        fc.constantFrom("", "prefix", "😀"),
        fc.constantFrom("", "suffix", "東京"),
        (before, after) => {
          for (const leaf of omittedLeaves) {
            for (const wrapped of [false, true]) {
              const content: ParagraphContent[] = [
                {
                  type: "run",
                  content: [
                    ...(before === ""
                      ? []
                      : [{ type: "text", text: before } as const]),
                    leaf,
                    ...(after === ""
                      ? []
                      : [{ type: "text", text: after } as const]),
                  ],
                },
              ];
              const document = source(
                wrapped
                  ? [
                      {
                        type: "hyperlink",
                        href: "https://example.com/",
                        children: content,
                      },
                    ]
                  : content,
              );
              const unchanged = structuredClone(document);
              const result = createCanonicalSession(document);
              expect(result.isErr()).toBe(true);
              if (result.isErr())
                expect(result.error).toMatchObject({
                  name: "CanonicalSessionError",
                  ground: { condition: CANONICAL_CONDITION.invalidRequest },
                  reason: "refused",
                  message:
                    "Canonical editing cannot preserve unstructured field instructions; a structured field is required.",
                });
              expect(document).toEqual(unchanged);
            }
          }
        },
      ),
      {
        numRuns: 12,
        id: "generated omitted run leaves refuse activation without throwing or mutating their source",
      },
    );
  },
  propertyTestTimeout(30_000),
);

test(
  "generated hyphen leaves retain their strict projection and address roundtrip",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(fc.constantFrom("softHyphen", "noBreakHyphen"), {
          minLength: 1,
          maxLength: 6,
        }),
        (types) => {
          const document = source([
            { type: "run", content: types.map((type) => ({ type })) },
          ]);
          const unchanged = structuredClone(document);
          const session = createCanonicalSession(document).unwrap();
          expect(session.projection.doc.textContent).toBe(
            types
              .map((type) => (type === "softHyphen" ? "\u00ad" : "\u2011"))
              .join(""),
          );
          for (let offset = 0; offset <= types.length; offset++) {
            const address = {
              story: "main",
              blockId: "12345678",
              offset,
            } as const;
            const position = session.projection.positionAt(address).unwrap();
            expect(
              session.projection.addressAt(position).unwrap(),
            ).toMatchObject(address);
          }
          expect(document).toEqual(unchanged);
        },
      ),
      {
        numRuns: 12,
        id: "generated hyphen leaves retain their strict projection and address roundtrip",
      },
    );
  },
  propertyTestTimeout(30_000),
);
