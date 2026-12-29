import { Result } from "better-result";
import { expect, spyOn } from "bun:test";
import * as Y from "yjs";

import {
  DOCUMENT_OP_SCHEMA_VERSION,
  type DocumentBatch,
} from "@stll/docx-core/ops";

import type { Document } from "../../types/document";
import { leadCanonicalRoom } from "../canonicalRoomHost";
import {
  openCanonicalYjsRoom,
  serveCanonicalYjsRoom,
} from "../canonicalYjsRoom";

export const typing = (blockId: string, opId: string): DocumentBatch => ({
  actor: "editor",
  opId,
  baseRev: 0,
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  ops: [
    {
      type: "insertText",
      at: { story: "main", blockId, offset: 0 },
      text: "x",
      runProps: {},
    },
  ],
});

export const withHostReports = async (
  run: (reports: unknown[]) => Promise<void>,
) => {
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, "reportError");
  for (const browser of [true, false]) {
    const reports: unknown[] = [];
    const capture = (error: unknown) => {
      reports.push(error);
    };
    const fallback = spyOn(console, "error").mockImplementation(capture);
    try {
      Object.defineProperty(globalThis, "reportError", {
        configurable: true,
        value: browser ? capture : undefined,
      });
      await run(reports);
      expect(fallback).toHaveBeenCalledTimes(browser ? 0 : reports.length);
    } finally {
      fallback.mockRestore();
      if (descriptor)
        Object.defineProperty(globalThis, "reportError", descriptor);
      else Reflect.deleteProperty(globalThis, "reportError");
    }
  }
};

// Fail when application first reads its input. The transport has already
// validated the request, so it must deliver a decision to the caller.
export const expectSubmissionRefusal = async (
  base: Document,
  batch: DocumentBatch,
  blockId: string,
) =>
  withHostReports(async (reports) => {
    const thrown = new Error("reporter");
    let fail = false;
    const document = new Proxy(base, {
      get(target, key, receiver): unknown {
        if (fail && key === "package") throw new Error("private input");
        return Reflect.get(target, key, receiver);
      },
    });
    const errors: string[] = [];
    const onError = (error: { reason: string; message: string }) => {
      errors.push(error.reason + " " + error.message);
      throw thrown;
    };
    const later = typing(blockId, "next");
    const expected = "submissionFailed Submission failed during apply.";
    const rejection = {
      type: "reject",
      reason: {
        reason: "invalidOperation",
        message: "Submission failed during apply.",
      },
    };
    const doc = new Y.Doc();
    const snapshot = "base";
    const authority = serveCanonicalYjsRoom({
      doc,
      snapshot,
      document,
      onError,
    }).unwrap();
    const room = openCanonicalYjsRoom({ doc, snapshot });
    try {
      fail = true;
      const answer = await room.submit(batch);
      fail = false;
      expect(answer).toMatchObject(rejection);
      expect(errors).toEqual([expected]);
      expect(reports).toHaveLength(1);
      expect(reports[0]).toBe(thrown);
      expect(authority.headRev).toBe(0);
      expect(doc.getArray("folio.canonical.inbox").length).toBe(0);
      expect(await room.submit(later)).toMatchObject({ type: "ack", rev: 1 });
    } finally {
      room.close();
      authority.stop();
      doc.destroy();
    }

    const answers: unknown[] = [];
    const host = (
      await leadCanonicalRoom({
        document,
        store: {
          takeOver: () => Promise.resolve({ term: 1, records: [] }),
          append: () => Promise.resolve(Result.ok(undefined)),
        },
        onError,
        send(frame) {
          if (frame.type === "answer") answers.push(frame.outcome);
        },
      })
    ).unwrap();
    try {
      const submit = async (request: DocumentBatch) => {
        host.receive({
          type: "submit",
          from: "peer",
          term: host.term,
          batch: request,
        });
        await new Promise<void>((resolve) => setTimeout(resolve, 0));
      };
      fail = true;
      await submit(batch);
      fail = false;
      expect(answers.at(0)).toMatchObject(rejection);
      expect(errors).toEqual([expected, expected]);
      expect(host.serving).toBe(true);
      host.receive({
        type: "submit",
        from: "peer",
        term: host.term,
        batch: null,
      });
      host.receive({
        type: "lease",
        from: "peer",
        term: host.term,
        request: "empty",
        actor: "",
      });
      await submit(later);
      expect(
        errors.slice(2).map((message) => message.split(" ").at(0)),
      ).toEqual(["invalidRequest", "invalidRequest"]);
      expect(host.serving).toBe(true);
      expect(reports).toHaveLength(4);
      for (const error of reports) expect(error).toBe(thrown);
      expect(answers.at(1)).toMatchObject({ type: "ack", rev: 1 });
    } finally {
      host.stop();
    }
  });
