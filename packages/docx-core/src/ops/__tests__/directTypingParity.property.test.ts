import { expect, test } from "bun:test";
import fc from "fast-check";

import { assertProperty } from "../../../../../test/property-testing";
import type { Document } from "../../model/document";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import { OP_STORIES } from "../types";
import { textFormattingArbitrary } from "./documentArbitraries";

const tokens = fc.array(fc.constantFrom("a", " ", "é", "ř", "文", "😀"), {
  maxLength: 8,
});

test("plain typing and general replacement agree on the operation, application, inverse and caret", () => {
  assertProperty(
    fc.property(
      fc.record({
        left: tokens,
        right: tokens,
        typed: tokens,
        formatting: fc.option(textFormattingArbitrary, { nil: undefined }),
        explicitGap: fc.boolean(),
        supplyIds: fc.boolean(),
      }),
      ({ left, right, typed, formatting, explicitGap, supplyIds }) => {
        const prefix = left.join("");
        const text = prefix + right.join("");
        const blockId = "00000002";
        const document: Document = {
          package: {
            document: {
              content: [
                { type: "paragraph", paraId: "00000001", content: [] },
                {
                  type: "paragraph",
                  paraId: blockId,
                  content:
                    text.length === 0
                      ? []
                      : [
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
          offset: prefix.length,
          ...(explicitGap ? { zeroWidthBefore: 0 } : {}),
        } as const;
        const intent = {
          type: "replaceText",
          from: at,
          to: at,
          text: typed.join(""),
        } as const;
        const mode = {
          type: "editing",
          ...(supplyIds
            ? { newIds: allocateEditorIntentIds(document, intent).newIds }
            : {}),
        } as const;
        const direct = compileEditorIntent(document, { intent, mode });
        // An explicit allocator uses the general planner. Typing consumes no block IDs.
        const general = compileEditorIntent(document, {
          intent,
          mode,
          firstBlockId: 1,
        });
        if (general.isErr()) {
          expect(direct.isErr() && direct.error.reason).toBe(
            general.error.reason,
          );
          return;
        }
        expect(direct.unwrap()).toEqual(general.value);
      },
    ),
    { id: "single-run typing agrees with general replacement", numRuns: 150 },
  );
});
