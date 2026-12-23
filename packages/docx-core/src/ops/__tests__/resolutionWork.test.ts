import { expect, spyOn, test } from "bun:test";

import type { Document } from "../../model/document";
import { applyDocumentOp } from "../apply";
import * as equality from "../equality";
import type { TrackedWrapper } from "../review";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const change = (
  type: "insertion" | "deletion",
  id: number,
): TrackedWrapper => ({
  type,
  info: {
    id,
    author: "A",
    date: new Date(Date.UTC(2026, 0, 1, 0, 0, id)).toISOString(),
  },
  content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
});

const removals: ["insertion" | "deletion", RevisionDecision][] = [
  ["insertion", REVISION_DECISIONS.REJECT],
  ["deletion", REVISION_DECISIONS.ACCEPT],
];

test.each(removals)(
  "removing four times as many changes (%s, %s) from a paragraph takes linear comparisons",
  (type, decision) => {
    const compared = spyOn(equality, "structurallyEqual");
    const work = (count: number): number => {
      const document: Document = {
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                paraId: "00000001",
                content: Array.from({ length: count }, (_, index) =>
                  change(type, index + 1),
                ),
              },
            ],
          },
        },
      };
      compared.mockClear();
      const applied = applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: Array.from({ length: count }, (_, index) => index + 1),
        decision,
      });
      if (applied.isErr()) throw applied.error;
      const [paragraph] = applied.value.document.package.document.content;
      expect(paragraph).toMatchObject({ type: "paragraph", content: [] });
      return compared.mock.calls.length;
    };
    try {
      const small = work(32);
      expect(work(128)).toBeLessThanOrEqual(5 * small + 5);
    } finally {
      compared.mockRestore();
    }
  },
);
