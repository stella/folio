import { expect, spyOn, test } from "bun:test";
import * as Y from "yjs";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";

import type { Document } from "../../types/document";
import {
  openCanonicalYjsRoom,
  serveCanonicalYjsRoom,
} from "../canonicalYjsRoom";
import { typing } from "./submissionFailure";

const blockId = "00000001";
const document: Document = {
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [{ type: "paragraph", paraId: blockId, content: [] }],
    },
  },
};
for (const stage of ["journal", "answer"]) {
  test(`Yjs stops once on a failed ${stage} write and restores the unanswered request once`, async () => {
    const doc = new Y.Doc();
    const snapshot = "base";
    const errors: string[] = [];
    const serve = () =>
      serveCanonicalYjsRoom({
        doc,
        document,
        snapshot,
        onError(error) {
          errors.push(error.reason);
          throw new Error("reporter");
        },
      });
    const room = serve().unwrap();
    const peer = openCanonicalYjsRoom({ doc, snapshot });
    const journal = doc.getArray("folio.canonical.journal"),
      inbox = doc.getArray("folio.canonical.inbox"),
      answers = doc.getMap("folio.canonical.answers");
    const fail = (): never => {
      throw new Error("private failure");
    };
    const fault =
      stage === "journal"
        ? spyOn(journal, "push").mockImplementation(fail)
        : spyOn(answers, "set").mockImplementation(fail);
    try {
      const first = peer.submit(typing(blockId, "one"));
      expect(errors).toEqual(["authorityStopped"]);
      expect(answers.size).toBe(0);
      expect(inbox.length).toBe(1);
      expect(journal.length).toBe(stage === "answer" ? 1 : 0);
      const second = peer.submit(typing(blockId, "two"));
      expect(inbox.length).toBe(2);
      expect(errors).toHaveLength(1);
      const failed = serve();
      expect(failed).toMatchObject({ error: { reason: "authorityStopped" } });
      expect(errors).toEqual(["authorityStopped", "authorityStopped"]);
      expect(inbox.length).toBe(2);
      fault.mockRestore();
      const restored = serve().unwrap();
      expect(await first).toMatchObject({ type: "ack", rev: 1 });
      expect(await second).toMatchObject({ type: "ack", rev: 2 });
      expect(restored.journal.map((b) => b.opId)).toEqual(["one", "two"]);
      expect(inbox.length).toBe(0);
      expect(errors).toHaveLength(2);
      restored.stop();
    } finally {
      fault.mockRestore();
      peer.close();
      room.stop();
      doc.destroy();
    }
  });
}
