import { expect, spyOn, test } from "bun:test";

import { type Document, NO_READER_CAPTURES } from "../../../model/document";
import { DOCUMENT_OP_SCHEMA_VERSION } from "../../types";
import * as envelope from "../envelope";
import { SEQUENCING_KERNEL } from "../kernel";
import { sequencerOver } from "../sequencerOver";
import type { TransformOptions } from "../transform";

const blockId = "00000001";
const document: Document = {
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        {
          type: "paragraph",
          paraId: blockId,
          content: [{ type: "run", content: [{ type: "text", text: "abc" }] }],
        },
      ],
    },
  },
};
for (const stage of ["validate", "transform", "apply", "leases", "wire"]) {
  test(`a failure during ${stage} leaves the next split its lease and the original history`, () => {
    const error = new Error("private input");
    const fail = (): never => {
      throw error;
    };
    let enabled = true;
    const seen: TransformOptions[] = [];
    const room = sequencerOver(document, {
      kernel: {
        transformBatch(batch, over, options) {
          if (enabled && stage === "transform") fail();
          if (options) seen.push(options);
          return SEQUENCING_KERNEL.transformBatch(batch, over, options);
        },
        applyBatch(d, ops) {
          if (enabled && stage === "apply") fail();
          return SEQUENCING_KERNEL.applyBatch(d, ops).map((applied) => {
            if (!enabled || stage !== "leases") return applied;
            return {
              ...applied,
              get document(): Document {
                return fail();
              },
            };
          });
        },
      },
    });
    const actor = "editor";
    const start = room
      .grantIdLease(actor)
      .unwrap()
      .blocks.find((b) => b.kind === "paragraph")?.start;
    if (start === undefined) throw new Error("Expected paragraph lease");
    const split: envelope.DocumentBatch = {
      actor,
      opId: "first",
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      baseRev: 0,
      ops: [
        {
          type: "splitBlock",
          at: { story: "main", blockId, offset: 1 },
          newBlockId: start.toString(16).padStart(8, "0").toUpperCase(),
          newHalf: "second",
        },
      ],
    };
    const lease = room.idLeases;
    const spy =
      stage === "validate"
        ? spyOn(envelope, "validateDocumentBatch").mockImplementation(fail)
        : undefined;
    const wire =
      stage === "wire"
        ? spyOn(envelope, "validateSequencedBatch").mockImplementation(fail)
        : undefined;
    try {
      const answer = room.submit(split);
      expect(answer.type).toBe("reject");
      if (answer.type !== "reject") throw error;
      expect(answer.reason.reason).toBe("invalidOperation");
      expect(answer.reason.message).toBe(`Submission failed during ${stage}.`);
      expect(answer.reason.cause).toBe(error);
      expect(room.submit(split)).toBe(answer);
      expect(room.document).toEqual(document);
      expect(room.idLeases).toEqual(lease);
      expect(room.headRev).toBe(0);
      expect(room.broadcasts).toEqual([]);
    } finally {
      spy?.mockRestore();
      wire?.mockRestore();
    }
    enabled = false;
    expect(room.submit({ ...split, opId: "second" })).toEqual({
      type: "ack",
      rev: 1,
      opId: "second",
    });
    expect(seen.at(-1)).toEqual({ absorbedRevisions: [], splitLengths: [] });
    expect(room.broadcasts).toHaveLength(1);
  });
}
