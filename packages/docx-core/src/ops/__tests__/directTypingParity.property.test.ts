import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document } from "../../model/document";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  TYPED_TEXT_FORMATTING,
} from "../editorIntent";
import { OP_STORIES } from "../types";
import { textFormattingArbitrary } from "./documentArbitraries";

setDefaultTimeout(propertyTestTimeout(30_000));

const token = fc.constantFrom("a", " ", "é", "ř", "文", "😀");
const tokens = fc.array(token, { maxLength: 8 });

test("plain typing and general replacement agree on the operation, application, inverse and caret", async () => {
  await assertProperty(
    fc.property(
      fc.record({
        left: tokens,
        right: tokens,
        typed: fc.array(fc.oneof(token, fc.constantFrom("\n", "\r", "\t")), {
          minLength: 1,
          maxLength: 4,
        }),
        typedFormatting: fc.constantFrom(
          TYPED_TEXT_FORMATTING.CARET,
          TYPED_TEXT_FORMATTING.BODY_TEXT,
        ),
        explicitEnd: fc.boolean(),
        offset: fc.option(fc.integer({ min: -1, max: 18 }), { nil: undefined }),
        formatting: fc.option(textFormattingArbitrary, { nil: undefined }),
        explicitGap: fc.boolean(),
        supplyIds: fc.boolean(),
      }),
      ({
        left,
        right,
        typed,
        formatting,
        explicitGap,
        supplyIds,
        typedFormatting,
        explicitEnd,
        offset,
      }) => {
        const prefix = left.join("");
        const text = prefix + (right.join("") || (prefix ? "" : "a"));
        const blockId = "00000002";
        const document: Document = {
          package: {
            document: {
              content: [
                { type: "paragraph", paraId: "00000001", content: [] },
                {
                  type: "paragraph",
                  paraId: blockId,
                  content: [
                    {
                      type: "run",
                      ...(formatting === undefined ? {} : { formatting }),
                      content: [{ type: "text", text }],
                    },
                  ],
                },
              ],
            },
          },
        };
        const at = {
          story: OP_STORIES.MAIN,
          blockId,
          offset: offset ?? prefix.length,
        } as const;
        const intent = {
          type: "replaceText",
          from: explicitGap ? { ...at, zeroWidthBefore: 0 } : at,
          to: explicitEnd ? { ...at, zeroWidthBefore: 0 } : at,
          text: typed.join(""),
        } as const;
        const mode = {
          type: "editing",
          ...(supplyIds
            ? {
                newIds: allocateEditorIntentIds(document, intent).unwrap()
                  .newIds,
              }
            : {}),
        } as const;
        const direct = compileEditorIntent(document, {
          intent,
          mode,
          typedFormatting,
        });
        // An explicit allocator uses the general planner. Typing consumes no block IDs.
        const general = compileEditorIntent(document, {
          intent,
          mode,
          typedFormatting,
          firstBlockId: 1,
        });
        if (general.isErr()) {
          expect(direct.isErr() && direct.error).toEqual(general.error);
          return;
        }
        expect(direct.unwrap()).toEqual(general.value);
      },
    ),
    { id: "single-run typing agrees with general replacement", numRuns: 150 },
  );
});
