import { panic, Result } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import * as Y from "yjs";

import {
  captureDocumentOp,
  DOCUMENT_OP_SCHEMA_VERSION,
  INHERIT_RUN_PROPS,
  type SequencedBatch,
} from "@stll/docx-core/ops";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import type { Document } from "../types/document";
import { readModel } from "../types/documentModel";
import { at, homeState, paragraphs } from "./__tests__/canonicalPeerEdits";
import {
  createRoomPeers,
  emptyRoomCoverage,
} from "./__tests__/canonicalRoomPeers";
import { createCanonicalRoomClient } from "./canonicalRoomClient";
import type { CanonicalRoomTransport } from "./canonicalRoomTransport";
import { toWireJson } from "./canonicalRoomWire";
import {
  type CanonicalYjsRoomError,
  openCanonicalYjsRoom,
  serveCanonicalYjsRoom,
} from "./canonicalYjsRoom";

setDefaultTimeout(propertyTestTimeout(60_000));

/*
 * A batch is recorded before its subscribers hear of it, and no one delivers
 * it again on the same connection. So one subscriber that throws, on any
 * batch, must keep no other from hearing every batch in order, and its error
 * still reaches whoever delivered the batch.
 */

const FAILURE = "The subscriber failed.";

/** For each subscriber, the revisions it throws on. */
const subscribersArbitrary = fc.array(
  fc.uniqueArray(fc.integer({ min: 1, max: 4 }), { maxLength: 4 }),
  { minLength: 2, maxLength: 4 },
);

const subscribeAll = (
  transport: CanonicalRoomTransport,
  throwsOn: readonly (readonly number[])[],
): number[][] =>
  throwsOn.map((revisions) => {
    const heard: number[] = [];
    transport.subscribe(0, ({ revision }) => {
      heard.push(revision);
      if (revisions.includes(revision)) panic(FAILURE);
    });
    return heard;
  });

/** Deliver, and say whether a subscriber's error came back out. */
const failedDelivering = (deliver: () => void): boolean => {
  const delivered = Result.try({
    try: deliver,
    catch: (error: unknown) => error,
  });
  if (delivered.isOk()) return false;
  expect(String(delivered.error)).toContain(FAILURE);
  return true;
};

const revisionsTo = (count: number): number[] =>
  Array.from({ length: count }, (_, index) => index + 1);

/** A served Yjs document whose authority sequenced `count` typed characters. */
const servedJournal = (
  { base, snapshot }: { base: Document; snapshot: string },
  count: number,
): { doc: Y.Doc; journal: readonly SequencedBatch[] } => {
  const doc = new Y.Doc();
  const authority = serveCanonicalYjsRoom({
    doc,
    snapshot,
    document: base,
  }).unwrap();
  const blockId =
    paragraphs(base).at(0)?.paraId ?? panic("The base has a paragraph.");
  const inbox = doc.getArray<unknown>("folio.canonical.inbox");
  for (const revision of revisionsTo(count))
    inbox.push([
      toWireJson({
        type: "submit",
        batch: {
          schema: DOCUMENT_OP_SCHEMA_VERSION,
          opId: `typed-${revision}`,
          actor: "author",
          baseRev: revision - 1,
          ops: [
            captureDocumentOp({
              type: "insertText",
              at: at(blockId, 0),
              text: "x",
              runProps: INHERIT_RUN_PROPS,
            }),
          ],
        },
      }),
    ]);
  expect(authority.headRev).toBe(count);
  return { doc, journal: authority.journal };
};

test("a throwing subscriber of a Yjs room keeps no batch from the others", async () => {
  const room = await createRoomPeers(emptyRoomCoverage());
  await assertProperty(
    fc.property(
      subscribersArbitrary,
      fc.integer({ min: 1, max: 4 }),
      fc.constantFrom("listens", "throws"),
      (throwsOn, count, errorHandler) => {
        const { doc: server } = servedJournal(room, count);
        const doc = new Y.Doc();
        const errors: CanonicalYjsRoomError[] = [];
        const transport = openCanonicalYjsRoom({
          doc,
          snapshot: room.snapshot,
          onError: (error) => {
            errors.push(error);
            if (errorHandler === "throws") panic(FAILURE);
          },
        });
        const heard = subscribeAll(transport, throwsOn);
        // An entry only the authority may write, which the room reports.
        const foreign = new Y.Doc();
        foreign.getArray("folio.canonical.journal").push(["foreign"]);
        Y.applyUpdate(server, Y.encodeStateAsUpdate(foreign));
        const failed = failedDelivering(() => {
          Y.applyUpdate(doc, Y.encodeStateAsUpdate(server));
        });
        for (const revisions of heard)
          expect(revisions).toEqual(revisionsTo(count));
        expect(transport.headRev).toBe(count);
        expect(errors.map(({ reason }) => reason)).toEqual([
          "foreignJournalEntry",
        ]);
        expect(failed).toBe(
          errorHandler === "throws" ||
            throwsOn.flat().some((revision) => revision <= count),
        );
        transport.close();
      },
    ),
    { numRuns: 40, id: "throwing yjs room subscribers" },
  );
});

test("a throwing subscriber of a framed room keeps no batch from the others", async () => {
  const room = await createRoomPeers(emptyRoomCoverage());
  const { journal } = servedJournal(room, 4);
  await assertProperty(
    fc.property(
      subscribersArbitrary,
      fc.integer({ min: 1, max: 4 }),
      (throwsOn, count) => {
        const client = createCanonicalRoomClient({
          snapshot: room.snapshot,
          self: "reader",
          post: () => {},
          presenceRefreshMs: 0,
          onInvalid: (message) => panic(message),
        });
        client.receive({ type: "leader", term: 1, headRev: 0 });
        const heard = subscribeAll(client.transport, throwsOn);
        const failed = failedDelivering(() => {
          client.receive({
            type: "sequenced",
            term: 1,
            batches: journal.slice(0, count),
          });
        });
        for (const revisions of heard)
          expect(revisions).toEqual(revisionsTo(count));
        expect(failed).toBe(
          throwsOn.flat().some((revision) => revision <= count),
        );
        client.close();
      },
    ),
    { numRuns: 40, id: "throwing framed room subscribers" },
  );
});

test("a throwing connection listener keeps no lease call from the next authority", async () => {
  const posted: string[] = [];
  const client = createCanonicalRoomClient({
    snapshot: "snapshot",
    self: "reader",
    post: ({ type }) => posted.push(type),
    presenceRefreshMs: 0,
    onInvalid: (message) => panic(message),
  });
  const heard: boolean[] = [];
  client.transport.onConnection(() => panic(FAILURE));
  client.transport.onConnection((connected) => heard.push(connected));
  const lease = client.transport.grantIdLease("actor");
  for (const term of [1, 2])
    expect(
      failedDelivering(() => {
        client.receive({ type: "leader", term, headRev: 0 });
      }),
    ).toBe(true);
  expect(client.term).toBe(2);
  expect(heard).toEqual([true, false, true]);
  expect(posted).toEqual(["lease", "lease"]);
  failedDelivering(() => client.close());
  expect((await lease).isErr()).toBe(true);
});

test("a subscriber's change of leader ends the old leader's delivery", async () => {
  const room = await createRoomPeers(emptyRoomCoverage());
  const { journal } = servedJournal(room, 2);
  const client = createCanonicalRoomClient({
    snapshot: room.snapshot,
    self: "reader",
    post: () => {},
    presenceRefreshMs: 0,
    onInvalid: (message) => panic(message),
  });
  const { transport } = client;
  client.receive({ type: "leader", term: 1, headRev: 0 });
  const heard: string[] = [];
  transport.onConnection((connected) => {
    if (connected)
      transport.subscribe(0, ({ revision }) => heard.push(`new ${revision}`));
  });
  transport.subscribe(0, ({ revision }) => {
    heard.push(`old ${revision}`);
    client.receive({ type: "leader", term: 2, headRev: 0 });
  });
  client.receive({ type: "sequenced", term: 1, batches: [...journal] });
  expect(heard).toEqual(["old 1"]);
  client.receive({ type: "sequenced", term: 2, batches: [...journal] });
  expect(heard).toEqual(["old 1", "new 1", "new 2"]);
  client.close();
});

test("a throwing commit listener keeps no commit from a room's binding", async () => {
  const { base } = await createRoomPeers(emptyRoomCoverage());
  const session = createCanonicalSession(base).unwrap();
  const home =
    paragraphs(readModel(session.document)).at(0)?.paraId ??
    panic("The base has a paragraph.");
  const committed: number[] = [];
  session.onCommitted(() => panic(FAILURE));
  session.onCommitted(({ version }) => committed.push(version));
  const state = homeState(session, home);
  const commit = session
    .prepareIntent(state, {
      type: "replaceText",
      from: at(home, 0),
      to: at(home, 0),
      text: "x",
    })
    .unwrap();
  expect(
    failedDelivering(() => {
      publishCanonicalProjection({ state, commit, session });
    }),
  ).toBe(true);
  expect(committed).toEqual([session.version]);
});
