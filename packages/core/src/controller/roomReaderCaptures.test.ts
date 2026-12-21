import { panic } from "better-result";
import { beforeAll, expect, test } from "bun:test";
import * as Y from "yjs";

import { canonicalSnapshotId } from "../canonical/canonicalRoomBase";
import { createCanonicalSession } from "../canonical/canonicalSession";
import { parseDocx } from "../docx/parser";
import type { Document } from "../types/document";
import { peerSeed } from "./__tests__/canonicalPeerEdits";
import {
  type CanonicalCollaborationEditor,
  connectCanonicalRoom,
} from "./canonicalCollaboration";
import { restoreCanonicalRoomAuthority } from "./canonicalRoomAuthority";
import { openCanonicalRoomEditor } from "./canonicalRoomEditor";
import { leadCanonicalRoom } from "./canonicalRoomHost";
import { createCanonicalMemoryRoom } from "./canonicalRoomTransport";
import { openCanonicalTabRoom } from "./canonicalTabRoom";
import { serveCanonicalYjsRoom } from "./canonicalYjsRoom";

/*
 * A document becomes shared only with the markup its reader captured: every
 * entry point that shares one refuses a package stating no captures before
 * it touches a store, a lease, a lock, a channel or a connection.
 */

const UNREAD = "reader's captures";

let read: Document;
let unread: Document;
let snapshot: string;
beforeAll(async () => {
  const bytes = await peerSeed();
  snapshot = await canonicalSnapshotId(bytes);
  read = await parseDocx(bytes, {
    preloadFonts: false,
    detectVariables: false,
  });
  const { readerCaptures, ...rest } = read.package;
  expect(readerCaptures).toBeDefined();
  unread = { ...read, package: rest };
});

const unusedEditor: CanonicalCollaborationEditor = {
  state: () => panic("The join is refused before the editor is read."),
  publish: () => panic("The join is refused before the editor publishes."),
};

test("restoring an authority refuses before the sequencer", () => {
  expect(() =>
    restoreCanonicalRoomAuthority({ document: unread, records: [] }),
  ).toThrow(UNREAD);
  expect(
    restoreCanonicalRoomAuthority({ document: read, records: [] }).isOk(),
  ).toBe(true);
});

test("a memory room refuses at construction", () => {
  expect(() =>
    createCanonicalMemoryRoom({ document: unread, snapshot }),
  ).toThrow(UNREAD);
});

test("leading a room refuses before taking the store over", async () => {
  let takeOvers = 0;
  let appends = 0;
  await expect(
    leadCanonicalRoom({
      document: unread,
      store: {
        takeOver: () => {
          takeOvers += 1;
          return Promise.resolve({ term: 1, records: [] });
        },
        append: () => {
          appends += 1;
          return panic("A refused leader appends nothing.");
        },
      },
      send: () => panic("A refused leader sends nothing."),
    }),
  ).rejects.toThrow(UNREAD);
  expect({ takeOvers, appends }).toEqual({ takeOvers: 0, appends: 0 });
});

test("serving a Yjs room refuses before the shared document changes", () => {
  const doc = new Y.Doc();
  let updates = 0;
  doc.on("update", () => {
    updates += 1;
  });
  expect(() =>
    serveCanonicalYjsRoom({ doc, snapshot, document: unread }),
  ).toThrow(UNREAD);
  expect(updates).toBe(0);
});

test("a tab room refuses before its channel and lock", () => {
  let channels = 0;
  let locks = 0;
  let journalCalls = 0;
  expect(() =>
    openCanonicalTabRoom({
      room: "room",
      snapshot,
      document: unread,
      journal: {
        load: () => {
          journalCalls += 1;
          return Promise.resolve({ records: [], term: 0 });
        },
        storeTerm: () => {
          journalCalls += 1;
          return Promise.resolve();
        },
        append: () => {
          journalCalls += 1;
          return Promise.resolve();
        },
      },
      environment: {
        openChannel: () => {
          channels += 1;
          return panic("A refused tab opens no channel.");
        },
        requestLock: () => {
          locks += 1;
          return Promise.resolve();
        },
      },
    }),
  ).toThrow(UNREAD);
  expect({ channels, locks, journalCalls }).toEqual({
    channels: 0,
    locks: 0,
    journalCalls: 0,
  });
});

test("a room editor refuses before it connects", () => {
  const session = createCanonicalSession(unread).unwrap();
  let connections = 0;
  expect(() =>
    openCanonicalRoomEditor({
      collaboration: {
        snapshot,
        actor: "actor",
        user: { name: "actor", color: "#000000" },
        connect: () => {
          connections += 1;
          return panic("A refused editor connects to no room.");
        },
      },
      session,
      getState: () => null,
      publish: () => panic("A refused editor publishes nothing."),
      onEditableChange: () => {},
      onRemoteSelections: () => {},
    }),
  ).toThrow(UNREAD);
  expect(connections).toBe(0);
});

/*
 * A join reads the document only from the session it opens with the granted
 * lease, so it refuses after the grant: the actor's lease stays its own, and
 * its next join is granted the same blocks.
 */
test("a join refuses its session, and the actor keeps the same lease", async () => {
  const room = createCanonicalMemoryRoom({ document: read, snapshot });
  const actor = "actor";
  const leases: unknown[] = [];
  await expect(
    connectCanonicalRoom({
      transport: room.connect(),
      actor,
      snapshot,
      open: (idLease) => {
        leases.push(idLease);
        return createCanonicalSession(unread, undefined, { idLease }).map(
          (session) => ({ session, editor: unusedEditor }),
        );
      },
    }),
  ).rejects.toThrow(UNREAD);
  const again = await room.connect().grantIdLease(actor);
  expect(leases).toEqual([again.unwrap()]);
  expect(room.headRev).toBe(0);
});
