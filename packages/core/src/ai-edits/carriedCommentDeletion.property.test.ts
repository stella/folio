import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { paragraphsDocx, textRun } from "../__tests__/operationBatchDocuments";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { FolioDocxReviewer } from "./headless";

const words = fc
  .array(fc.constantFrom("A", "B", "C", "🚀"), { minLength: 1, maxLength: 8 })
  .map((letters) => letters.join(""));

test(
  "deleting a split comment's tail and the final paragraph keeps only the commented prefix",
  async () => {
    await assertProperty(
      fc.property(
        words,
        words,
        words,
        fc.boolean(),
        async (prefix, tail, last, reverse) => {
          const reviewer = await FolioDocxReviewer.fromBuffer(
            await paragraphsDocx([[textRun(prefix + tail)], [textRun(last)]]),
            { session: "canonical" },
          );
          const apply = (operations: FolioDocumentOperation[]) => {
            const result = reviewer.applyDocumentOperations(
              {
                version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                mode: "direct",
                operations,
              },
              { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
            );
            expect(result.skipped).toEqual([]);
          };
          const blockId = "10000000";
          apply([
            {
              type: "commentOnBlock",
              id: "comment",
              blockId,
              comment: { text: "Check" },
            },
          ]);
          apply([
            { type: "splitBlock", id: "split", blockId, offset: prefix.length },
          ]);
          const deleted = reviewer
            .snapshot()
            .blocks.slice(1)
            .map(({ id }): FolioDocumentOperation => ({
              type: "deleteBlock",
              id,
              blockId: id,
            }));
          expect(deleted).toHaveLength(2);
          apply(reverse ? deleted.toReversed() : deleted);
          const saved = await FolioDocxReviewer.fromBuffer(
            await reviewer.toBuffer(),
            { session: "canonical" },
          );
          expect(saved.getContent().map(({ text }) => text)).toEqual([prefix]);
          expect(
            saved.getComments().map(({ anchoredText }) => anchoredText),
          ).toEqual([prefix]);
        },
      ),
      {
        id: "deleting a split comment's tail and the final paragraph keeps only the commented prefix",
        numRuns: 32,
        // #4596, seed 966588524, minimized by value (digest ea1318b9).
        examples: [["A", "B", "C", false]],
      },
    );
  },
  propertyTestTimeout(30_000),
);
