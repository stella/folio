/**
 * Peers for the room adapter properties: each peer is a real canonical
 * session joined to a room through `joinCanonicalRoom`, over whatever
 * transport the property builds, editing with `localEdit`'s concurrent
 * edits (./canonicalPeerEdits.ts). The adapter properties differ in their
 * networks; joining, editing and the final checks are shared here.
 */

import { panic, Result } from "better-result";
import { expect } from "bun:test";

import {
  type DocumentBatch,
  type SequencedBatch,
  validateDocumentBatch,
} from "@stll/docx-core/ops";

import {
  FolioDocxReviewer,
  FolioRoomJournalError,
} from "../../ai-edits/headless";
import {
  type CanonicalCommit,
  type CanonicalSessionError,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../../canonical/canonicalSession";
import { parseDocx } from "../../docx/parser";
import type { Document } from "../../types/document";
import { readModel } from "../../types/documentModel";
import {
  type CanonicalCollaboration,
  type CanonicalCollaborationEvent,
  joinCanonicalRoom,
} from "../canonicalCollaboration";
import type {
  CanonicalRoomSubmission,
  CanonicalRoomTransport,
} from "../canonicalRoomTransport";
import { toWireJson } from "../canonicalRoomWire";
import {
  type BatchMeta,
  caretOf,
  documentText,
  type EditingPeer,
  expectIdenticalSaves,
  expectSequencedKeystrokes,
  homeState,
  localEdit,
  type LocalKind,
  paragraphs,
  peerSeed,
  returnedEdit,
} from "./canonicalPeerEdits";

export type RoomPeer = EditingPeer & {
  actor: string;
  collaboration: CanonicalCollaboration;
  events: CanonicalCollaborationEvent[];
  refused: Set<string>;
  /** Commits this incarnation made, by operation id. */
  local: Set<string>;
  /** A pending batch was dropped: the caret's continuity is not promised. */
  replaced: boolean;
};

export type RoomCoverage = {
  remoteApplied: number;
  undoAfterRemote: number;
  resubmitted: number;
  lateJoins: number;
};

export const emptyRoomCoverage = (): RoomCoverage => ({
  remoteApplied: 0,
  undoAfterRemote: 0,
  resubmitted: 0,
  lateJoins: 0,
});

/** Let every promise continuation run. */
export const settle = () =>
  new Promise<void>((resolve) => setImmediate(resolve));

export const ROOM_BLOCK_SIZES = {
  paragraph: 8,
  revision: 64,
  control: 16,
  comment: 16,
} as const;

export const expectWireBatch = (batch: DocumentBatch): void => {
  // Decoding restores explicit undefined fields carried by undefinedFields.
  const sent = validateDocumentBatch(batch).unwrap();
  expect(validateDocumentBatch(toWireJson(batch)).unwrap()).toStrictEqual(sent);
};

/**
 * A transport that also records every acknowledgement it carried while its
 * peer was alive: a simulated dead tab's code still runs, a real one's does
 * not.
 */
const recordingAcks = (
  transport: CanonicalRoomTransport,
  acked: Map<string, number>,
  alive: () => boolean,
): CanonicalRoomTransport => ({
  get snapshot() {
    return transport.snapshot;
  },
  get headRev() {
    return transport.headRev;
  },
  get connected() {
    return transport.connected;
  },
  submit: async (batch): Promise<CanonicalRoomSubmission> => {
    expectWireBatch(batch);
    const outcome = await transport.submit(batch);
    if (outcome.type === "ack" && alive()) acked.set(outcome.opId, outcome.rev);
    return outcome;
  },
  subscribe: (afterRev, onSequenced) =>
    transport.subscribe(afterRev, onSequenced),
  onConnection: (listener) => transport.onConnection(listener),
  grantIdLease: (actor) => transport.grantIdLease(actor),
  renewIdLease: (actor, kind) => transport.renewIdLease(actor, kind),
  ...(transport.presence === undefined ? {} : { presence: transport.presence }),
});

/**
 * The seed document, the room's base, and every peer's bookkeeping, for up to
 * `joins` calls of `join`. Their documents are parsed here: a join then waits
 * for nothing but its transport, so the commands a property runs, not the
 * machine's speed, decide when a peer has joined.
 */
export const createRoomPeers = async (coverage: RoomCoverage, joins = 0) => {
  const bytes = await peerSeed();
  const parse = () =>
    parseDocx(bytes, { preloadFonts: false, detectVariables: false });
  // The room's revision 0 as its server opens it; each peer opens the DOCX
  // as an editor does.
  const { document: base, snapshot } = await FolioDocxReviewer.openRoomBase(
    bytes.slice().buffer,
  );
  const documents = await Promise.all(Array.from({ length: joins }, parse));
  const batches = new Map<string, BatchMeta>();
  const acked = new Map<string, number>();
  const typed = new Map<number, number>();
  let nextMeta: BatchMeta | undefined;

  /** Join peer `index` as `actor`; resolves once the room granted its lease. */
  const join = async ({
    index,
    incarnation,
    transport,
    alive = () => true,
  }: {
    index: number;
    incarnation: number;
    transport: CanonicalRoomTransport;
    /** False once the simulated context running this peer is gone. */
    alive?: () => boolean;
  }): Promise<RoomPeer> => {
    const actor = `actor-${index}`;
    const document = documents.pop();
    if (document === undefined)
      return panic("The room opened fewer documents than its peers join with.");
    const refused = new Set<string>();
    const events: CanonicalCollaborationEvent[] = [];
    let ops = 0;
    const self: { peer?: RoomPeer; state?: EditingPeer["state"] } = {};
    const joined = await joinCanonicalRoom({
      transport: recordingAcks(transport, acked, alive),
      actor,
      snapshot,
      renewBelow: ROOM_BLOCK_SIZES.paragraph / 2,
      presence: { user: { name: actor, color: `#00000${index}` } },
      onEvent: (event) => {
        events.push(event);
        if (event.type !== "localEditRefused") return;
        refused.add(event.opId);
        if (self.peer !== undefined) self.peer.replaced = true;
      },
      open: (idLease) =>
        createCanonicalSession(document, undefined, {
          idLease,
          newOpId: () => `${actor}.${incarnation}-${ops++}`,
        }).map((session) => {
          const home = paragraphs(readModel(session.document)).at(
            index,
          )?.paraId;
          if (home === undefined)
            return panic("The seed has a paragraph per peer.");
          self.state = homeState(session, home);
          return {
            session,
            editor: {
              state: () => self.peer?.state ?? self.state ?? panic("No state."),
              publish: (commit: CanonicalCommit) => {
                const state = self.peer?.state ?? self.state;
                if (state === undefined) return panic("No state.");
                const returned =
                  commit.origin === "remote"
                    ? undefined
                    : returnedEdit(index, commit);
                nextMeta = returned?.meta;
                const published = publishCanonicalProjection({
                  state,
                  commit,
                  session,
                });
                nextMeta = undefined;
                if (published.isErr()) return published;
                if (returned !== undefined)
                  self.peer?.history.push(returned.step);
                if (self.peer === undefined) self.state = published.value.state;
                else self.peer.state = published.value.state;
                if (commit.origin === "remote") coverage.remoteApplied += 1;
                return Result.ok(undefined);
              },
            },
          };
        }),
    });
    const collaboration = joined.unwrap();
    const { session } = collaboration;
    const home = paragraphs(base).at(index)?.paraId;
    if (home === undefined || self.state === undefined)
      return panic("The peer opened its session.");
    const peer: RoomPeer = {
      index,
      actor,
      home,
      session,
      state: self.state,
      history: [],
      typed: typed.get(index) ?? 0,
      collaboration,
      events,
      refused,
      local: new Set(),
      replaced: incarnation > 0,
    };
    self.peer = peer;
    session.onCommitted((committed) => {
      if (committed.origin === "remote") {
        for (const step of peer.history) step.rebased = true;
        return;
      }
      if (nextMeta === undefined) return panic("A commit nobody made.");
      for (const { opId } of committed.batches) {
        batches.set(opId, nextMeta);
        peer.local.add(opId);
      }
    });
    session.onHistoryDrop(({ undo }) => {
      peer.history.splice(0, undo);
      peer.replaced = true;
    });
    collaboration.presence?.update();
    return peer;
  };

  const commitLocal = (
    peer: RoomPeer,
    prepared: Result<CanonicalCommit, CanonicalSessionError>,
    meta: BatchMeta,
  ): CanonicalCommit | undefined => {
    if (prepared.isErr()) return undefined;
    nextMeta = meta;
    peer.state = publishCanonicalProjection({
      state: peer.state,
      commit: prepared.value,
      session: peer.session,
    }).unwrap().state;
    nextMeta = undefined;
    return prepared.value;
  };

  /** One local edit by `peer`, then its presence, as a host publishes it. */
  const edit = (
    peer: RoomPeer,
    peers: readonly RoomPeer[],
    kind: LocalKind,
    seed: number,
  ): void => {
    localEdit({
      peer,
      peers,
      kind,
      choice: seed,
      commit: commitLocal,
      onUndoAfterRemote: () => {
        coverage.undoAfterRemote += 1;
      },
    });
    typed.set(peer.index, peer.typed);
    peer.collaboration.presence?.update();
  };

  /**
   * The checks once the network is drained: every live peer follows the
   * room, holds the authority's text and paragraph ids and saves the same
   * bytes; every keystroke the room sequenced (less the undone ones)
   * survives; no acknowledged edit is missing from the journal; every edit
   * of a live peer was sequenced or reported refused; and every peer sees
   * every other peer's selection where its owner holds it.
   */
  const expectConverged = async ({
    peers,
    peersCount,
    document,
    journal,
    contiguous,
  }: {
    peers: readonly RoomPeer[];
    peersCount: number;
    /** The authority's document. */
    document: Document;
    journal: readonly SequencedBatch[];
    contiguous: (index: number) => boolean;
  }): Promise<void> => {
    const finalText = documentText(document);
    const finalIds = paragraphs(document).map(({ paraId }) => paraId);
    for (const peer of peers) {
      expect(peer.events.filter(({ type }) => type === "stopped")).toEqual([]);
      expect(peer.collaboration.pending).toHaveLength(0);
      // The host is told when every local edit is in the journal.
      const pending = peer.events.flatMap((event) =>
        event.type === "pending" ? [event.batches] : [],
      );
      expect(pending.at(-1) ?? 0).toBe(0);
      if (peer.local.size > 0)
        expect(pending.some((count) => count > 0)).toBe(true);
      expect(peer.collaboration.headRev).toBe(journal.length);
      expect(documentText(readModel(peer.session.document))).toBe(finalText);
      expect(
        paragraphs(readModel(peer.session.document)).map(
          ({ paraId }) => paraId,
        ),
      ).toEqual(finalIds);
    }
    await expectIdenticalSaves(peers.map(({ session }) => session));
    // A server holds the room as its base DOCX and journal: a headless
    // reviewer replaying the journal over that DOCX holds the authority's
    // document, and so does the file it saves.
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice().buffer, {
      session: "canonical",
    });
    reviewer.applyRoomJournal(journal);
    // Replaying the journal again would apply each batch twice.
    if (journal.length > 0)
      expect(() => reviewer.applyRoomJournal(journal)).toThrow(
        FolioRoomJournalError,
      );
    const saved = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
      {
        session: "canonical",
      },
    );
    for (const replayed of [reviewer.toDocument(), saved.toDocument()]) {
      expect(documentText(replayed)).toBe(finalText);
      expect(paragraphs(replayed).map(({ paraId }) => paraId)).toEqual(
        finalIds,
      );
    }
    expectSequencedKeystrokes({
      finalText,
      journal,
      batches,
      peers: peersCount,
      contiguous: (index) =>
        contiguous(index) &&
        peers.find((peer) => peer.index === index)?.replaced === false,
    });
    for (const [opId, rev] of acked)
      expect(journal.at(rev - 1)?.opId).toBe(opId);
    const sequenced = new Set(journal.map(({ opId }) => opId));
    for (const peer of peers)
      for (const opId of peer.local)
        expect(sequenced.has(opId) || peer.refused.has(opId)).toBe(true);
    for (const viewer of peers)
      for (const owner of peers) {
        if (owner === viewer) continue;
        const held = caretOf(owner);
        const seen = viewer.collaboration.presence
          ?.peers()
          .find(({ actor }) => actor === owner.actor);
        expect(seen?.selection).toEqual({
          anchor: held.anchor,
          head: held.head,
        });
        expect(seen?.shown).toEqual({
          anchor: viewer.session.projection.positionAt(held.anchor).unwrap(),
          head: viewer.session.projection.positionAt(held.head).unwrap(),
        });
      }
  };

  return { snapshot, base, join, edit, expectConverged };
};
