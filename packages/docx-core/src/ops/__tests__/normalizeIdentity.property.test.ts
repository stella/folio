import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { isDeepStrictEqual } from "node:util";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { BlockContent, Document, Paragraph } from "../../model/document";
import { normalizeForOps } from "../contract";

const freeze = (value: unknown): void => {
  if (!value || typeof value !== "object") return;
  for (const child of Object.values(value)) freeze(child);
  Object.freeze(value);
};

const checkSharing = (before: unknown, after: unknown): void => {
  if (
    !before ||
    typeof before !== "object" ||
    !after ||
    typeof after !== "object"
  )
    return;
  expect(before === after).toBe(isDeepStrictEqual(before, after));
  if (before === after) return;
  for (const key of Object.keys(before))
    checkSharing(Reflect.get(before, key), Reflect.get(after, key));
};

test(
  "normalization copies exactly the changed paths of a frozen table",
  async () => {
    const rows = fc.array(
      fc.array(fc.boolean(), { minLength: 1, maxLength: 4 }),
      { minLength: 1, maxLength: 4 },
    );
    await fc.assert(
      fc.property(rows, (flags) => {
        const blocks = (clean: boolean): BlockContent[] => [
          {
            type: "blockSdt",
            properties: { sdtType: "richText" },
            content: [
              {
                type: "table",
                rows: flags.map((row, r) => ({
                  type: "tableRow",
                  cells: row.map((empty, i) => {
                    const paragraph: Paragraph = {
                      type: "paragraph",
                      paraId: (r * 4 + i + 1).toString(16).padStart(8, "0"),
                      content: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "kept" }],
                        },
                      ],
                    };
                    if (empty && !clean)
                      paragraph.content.push({
                        type: "run",
                        content: [{ type: "text", text: "" }],
                      });
                    return {
                      type: "tableCell",
                      content: [
                        {
                          type: "blockCustomXml",
                          openingXml: '<w:customXml w:element="item">',
                          closingXml: "</w:customXml>",
                          content: [paragraph],
                        },
                      ],
                    };
                  }),
                })),
              },
            ],
          },
        ];
        const source = {
          package: { document: { content: blocks(false) } },
        } satisfies Document;
        freeze(source);
        const output = normalizeForOps(source);
        expect(output.package.document.content).toEqual(blocks(true));
        checkSharing(
          source.package.document.content,
          output.package.document.content,
        );
        freeze(output);
        expect(normalizeForOps(output).package.document.content).toBe(
          output.package.document.content,
        );
      }),
      propertyConfig({ numRuns: 40 }),
    );
  },
  propertyTestTimeout(5000),
);
