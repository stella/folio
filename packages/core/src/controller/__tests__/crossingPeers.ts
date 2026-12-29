/**
 * Peers editing one paragraph of a room whose deliveries a test orders.
 *
 * Every hop between a peer and the room waits in one queue, so peers edit
 * without hearing from each other until a test delivers, and the order the
 * hops run in decides whose batch the room sequences first. Edits go in as
 * an editor's input does: typed text and Backspace replace the selection
 * through `prepareReplace`, Enter and formatting are intents over it.
 */

import { panic, Result } from "better-result";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  applyDocumentOps,
  type DocumentOp,
  leasedIdCensus,
  OP_STORIES,
  type OpStory,
  paragraphLogicalText,
  storyBody,
  storyParagraphs,
  type TextPosition,
} from "@stll/docx-core/ops";

import { itemAt } from "../../../../../test/itemAt";
import { FolioDocxReviewer } from "../../ai-edits/headless";
import {
  type CanonicalCommit,
  type CanonicalSecondaryStory,
  type CanonicalSession,
  type CanonicalSessionError,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../../canonical/canonicalSession";
import { prepareCanonicalDocxInput } from "../../docx/canonicalSessionInput";
import { parseDocx } from "../../docx/parser";
import { createDocx } from "../../docx/rezip";
import type { Document } from "../../types/document";
import { readModel } from "../../types/documentModel";
import {
  type CanonicalCollaboration,
  type CanonicalCollaborationEvent,
  joinCanonicalRoom,
} from "../canonicalCollaboration";
import {
  type CanonicalMemoryConnection,
  type CanonicalRoomTransport,
  createCanonicalMemoryRoom,
} from "../canonicalRoomTransport";
import { settle } from "./canonicalRoomPeers";

export type PeerMode = "direct" | "suggesting";

/** An edit at a peer's selection, or a move of the selection. */
export type PeerInput =
  | {
      type: "select";
      from: number;
      to?: number;
      /** In the paragraph above the shared one, until they are joined. */
      above?: boolean;
    }
  /** Join the paragraph above into the shared one. */
  | { type: "joinAbove" }
  | { type: "text"; text: string }
  /** Text the host puts in by itself, as its commands do. */
  | { type: "hostText"; text: string }
  /** Paragraphs pasted at the caret, the first and last joined to its own. */
  | { type: "paste"; paragraphs: readonly string[] }
  | { type: "backspace" }
  | { type: "enter" }
  | { type: "bold" }
  | { type: "undo" }
  | { type: "redo" }
  /** Accept or reject the tracked change at `index` or all standing changes. */
  | { type: "decide"; resolution: "accept" | "reject"; index: number | "all" };

export type CrossingPeer = {
  actor: string;
  session: CanonicalSession;
  collaboration: CanonicalCollaboration;
  connection: CanonicalMemoryConnection;
  /** The body's editor. */
  state: EditorState;
  events: CanonicalCollaborationEvent[];
  /**
   * Each time the session put text of a refused edit back: the document
   * before, and the one undoing that leaves.
   */
  returns: { before: Document; undone: Document }[];
  /** Whether the host shows the document without letting anyone edit it. */
  viewing: boolean;
};

const isMain = (story: OpStory): story is typeof OP_STORIES.MAIN =>
  story === OP_STORIES.MAIN;

export type CrossingRoomOptions = {
  document: Document;
  /** The paragraph the peers edit, by story and place in it. */
  target?: { story: OpStory; paragraph: number };
};

export const openCrossingRoom = async ({
  document,
  target = { story: OP_STORIES.MAIN, paragraph: 0 },
}: CrossingRoomOptions) => {
  const bytes = (
    await prepareCanonicalDocxInput(await createDocx(document))
  ).unwrap();
  const { document: base, snapshot } = await FolioDocxReviewer.openRoomBase(
    bytes.slice().buffer,
  );
  const hops: (() => void)[] = [];
  const room = createCanonicalMemoryRoom({
    document: base,
    snapshot,
    schedule: (hop) => {
      hops.push(hop);
    },
  });
  const peers: CrossingPeer[] = [];
  const story = target.story;
  const home =
    storyParagraphs(storyBody(base, story)).at(target.paragraph)?.paragraph
      .paraId ?? panic("The room's document has the paragraph.");

  const deliverAt = async (index: number): Promise<void> => {
    hops.splice(index % Math.max(1, hops.length), 1)[0]?.();
    await settle();
  };
  /** Deliver everything, oldest first, each hop through `each`. */
  const deliver = async (each = deliverAt): Promise<void> => {
    await settle();
    while (hops.length > 0) await each(0);
  };

  let joins = 0;
  const join = async (
    actor: string,
    mode: PeerMode,
    {
      author = actor,
      through = (connection) => connection,
    }: {
      /** Whose suggestions the peer makes. */
      author?: string;
      /** The transport the peer uses, over its connection to the room. */
      through?: (
        connection: CanonicalMemoryConnection,
      ) => CanonicalRoomTransport;
    } = {},
  ): Promise<CrossingPeer> => {
    joins += 1;
    const incarnation = `${actor}.${joins}`;
    const parsed = await parseDocx(bytes, {
      preloadFonts: false,
      detectVariables: false,
    });
    const events: CanonicalCollaborationEvent[] = [];
    const self: { peer?: CrossingPeer; state?: EditorState } = {};
    let ops = 0;
    const connection = room.connect();
    const joined = await joinCanonicalRoom({
      transport: through(connection),
      actor,
      snapshot,
      onEvent: (event) => events.push(event),
      open: (idLease) =>
        createCanonicalSession(parsed, undefined, {
          idLease,
          newOpId: () => `${incarnation}-${ops++}`,
        }).map((session) => {
          if (mode === "suggesting")
            session.setMode({ type: "suggesting", author });
          self.state = EditorState.create({ doc: session.projection.doc });
          return {
            session,
            editor: {
              state: () => self.peer?.state ?? self.state ?? panic("No state."),
              takesLocalEdits: () => self.peer?.viewing !== true,
              publish: (commit: CanonicalCommit) => {
                const before = readModel(session.document);
                let inverse: readonly DocumentOp[] = [];
                const off = session.onCommitted((committed) => {
                  inverse = committed.inverse;
                });
                const published = publishCanonicalProjection({
                  state: self.peer?.state ?? self.state ?? panic("No state."),
                  commit,
                  session,
                });
                off();
                if (published.isErr()) return Result.err(published.error);
                if (commit.origin !== "remote")
                  self.peer?.returns.push({
                    before,
                    undone: applyDocumentOps(
                      readModel(session.document),
                      inverse,
                    ).unwrap().document,
                  });
                const { state } = published.value;
                if (self.peer === undefined) self.state = state;
                else self.peer.state = state;
                return Result.ok(undefined);
              },
            },
          };
        }),
    });
    const collaboration = joined.unwrap();
    const peer: CrossingPeer = {
      actor,
      session: collaboration.session,
      collaboration,
      connection,
      state: self.state ?? panic("The peer opened its session."),
      events,
      returns: [],
      viewing: false,
    };
    self.peer = peer;
    peers.push(peer);
    return peer;
  };

  const storyState = (
    peer: CrossingPeer,
    secondary: CanonicalSecondaryStory,
  ): EditorState => {
    const projection = peer.session.projectStory(secondary).unwrap();
    const state = EditorState.create({ doc: projection.doc });
    const held = peer.session.storySelection(secondary);
    if (held === null) return state;
    return state.apply(
      state.tr.setSelection(
        TextSelection.create(
          state.doc,
          projection.positionAt(held.anchor).unwrap(),
          projection.positionAt(held.head).unwrap(),
        ),
      ),
    );
  };
  const stateOf = (peer: CrossingPeer): EditorState =>
    isMain(story) ? peer.state : storyState(peer, story);

  /** The peer's selection in the shared paragraph's story. */
  const selectionOf = (peer: CrossingPeer) =>
    peer.session
      .projectStory(story)
      .unwrap()
      .selectionAt(stateOf(peer))
      .unwrap();

  const publish = (
    peer: CrossingPeer,
    prepared: Result<CanonicalCommit, CanonicalSessionError>,
  ): readonly (readonly DocumentOp[])[] => {
    // Deleting text already struck, for one, changes nothing.
    if (prepared.isErr() && prepared.error.reason === "noChange") return [];
    const commit = prepared.unwrap();
    if (isMain(story)) {
      peer.state = publishCanonicalProjection({
        state: peer.state,
        commit,
        session: peer.session,
      }).unwrap().state;
      return commit.batches;
    }
    const edited = stateOf(peer).apply(commit.transaction);
    commit.publish().unwrap();
    peer.session.recordStorySelection(edited, story).unwrap();
    return commit.batches;
  };

  /** Apply one input to a peer; the operations it committed. */
  const input = (
    peer: CrossingPeer,
    edit: PeerInput,
  ): readonly (readonly DocumentOp[])[] => {
    const state = stateOf(peer);
    const { from, to } = state.selection;
    const projection = peer.session.projectStory(story).unwrap();
    switch (edit.type) {
      case "select": {
        const shown = readModel(peer.session.document);
        const { paraId } = edit.above ? aboveOf(shown) : paragraphOf(shown);
        const at = (offset: number): number => {
          const position: TextPosition = {
            story,
            blockId: paraId ?? panic("The paragraph has an id."),
            offset,
          };
          return projection.positionAt(position).unwrap();
        };
        const selected = state.apply(
          state.tr.setSelection(
            TextSelection.create(
              state.doc,
              at(edit.from),
              at(edit.to ?? edit.from),
            ),
          ),
        );
        if (isMain(story)) peer.state = selected;
        else peer.session.recordStorySelection(selected, story).unwrap();
        return [];
      }
      case "text":
        return publish(
          peer,
          peer.session.prepareReplace(state, {
            from,
            to,
            text: edit.text,
            story,
            semantic: "typing",
          }),
        );
      case "hostText": {
        const { anchor, head } = selectionOf(peer);
        return publish(
          peer,
          peer.session.prepareIntent(state, {
            type: "replaceText",
            from: anchor,
            to: head,
            text: edit.text,
          }),
        );
      }
      case "paste": {
        const { anchor, head } = selectionOf(peer);
        return publish(
          peer,
          peer.session.prepareIntents(state, {
            intents: [
              {
                type: "replaceFragment",
                from: anchor,
                to: head,
                paragraphs: edit.paragraphs.map((text) => ({
                  type: "paragraph",
                  content: [{ type: "run", content: [{ type: "text", text }] }],
                })),
                openStart: 1,
                openEnd: 1,
              },
            ],
            semantic: "paste",
          }),
        );
      }
      case "backspace":
        return publish(
          peer,
          peer.session.prepareReplace(state, {
            from: from === to ? from - 1 : from,
            to,
            text: "",
            story,
            semantic: "deleteBackward",
          }),
        );
      case "enter":
        return publish(
          peer,
          peer.session.prepareIntent(state, {
            type: "splitParagraph",
            at: selectionOf(peer).head,
            newBlockId: itemAt(
              peer.session.freshBlockIds([1]).unwrap().flat(),
              0,
            ),
          }),
        );
      case "joinAbove": {
        const shown = readModel(peer.session.document);
        return publish(
          peer,
          peer.session.prepareIntent(state, {
            type: "joinParagraphs",
            story,
            blockId: aboveOf(shown).paraId ?? panic("The paragraph has an id."),
            nextBlockId:
              paragraphOf(shown).paraId ?? panic("The paragraph has an id."),
          }),
        );
      }
      case "bold": {
        const { anchor, head } = selectionOf(peer);
        return publish(
          peer,
          peer.session.prepareIntent(state, {
            type: "formatRun",
            from: anchor,
            to: head,
            patch: { bold: true },
          }),
        );
      }
      case "undo":
        return peer.session.canUndo
          ? publish(peer, peer.session.prepareUndo(state, story))
          : [];
      case "redo":
        return peer.session.canRedo
          ? publish(peer, peer.session.prepareRedo(state, story))
          : [];
      case "decide": {
        const standing = [
          ...leasedIdCensus(readModel(peer.session.document)).revision,
        ].toSorted((left, right) => left - right);
        if (standing.length === 0) return [];
        const revisionIds =
          edit.index === "all"
            ? standing
            : [itemAt(standing, edit.index % standing.length)];
        return publish(
          peer,
          peer.session.prepareResolve(state, {
            revisionIds,
            resolution: edit.resolution,
          }),
        );
      }
      default: {
        const exhaustive: never = edit;
        return exhaustive;
      }
    }
  };

  /** The shared paragraph, or the story's first once an edit removed it. */
  const paragraphOf = (model: Document) => {
    const held = storyParagraphs(storyBody(model, story));
    return (
      held.find(({ paragraph }) => paragraph.paraId === home) ?? itemAt(held, 0)
    ).paragraph;
  };
  const aboveOf = (model: Document) => {
    const held = storyParagraphs(storyBody(model, story));
    const index = held.findIndex(({ paragraph }) => paragraph.paraId === home);
    return itemAt(held, index - 1).paragraph;
  };
  /** The text of the shared paragraph's story from it on, a line per paragraph. */
  const textOf = (model: Document): string =>
    storyParagraphs(storyBody(model, story))
      .map(({ paragraph }) => paragraphLogicalText(paragraph))
      .join("\n");

  return {
    room,
    peers,
    /** The id the shared paragraph has before any edit. */
    home,
    join,
    input,
    deliver,
    deliverAt,
    get queued() {
      return hops.length;
    },
    /** The logical text every peer shows for the story, and the room's. */
    texts: () => [
      textOf(room.document),
      ...peers.map(({ session }) => textOf(readModel(session.document))),
    ],
    /** Every peer's paragraphs of the story, ids and records too, and the room's first. */
    contents: () =>
      [
        room.document,
        ...peers.map(({ session }) => readModel(session.document)),
      ].map((model) =>
        storyParagraphs(storyBody(model, story)).map(
          ({ paragraph: { paraId, content } }) => ({ paraId, content }),
        ),
      ),
    /** A document's paragraphs of the story, with their records. */
    contentOf: (model: Document) =>
      storyParagraphs(storyBody(model, story)).map(
        ({ paragraph: { paraId, content } }) => ({ paraId, content }),
      ),
    /** The text a peer shows for the shared paragraph. */
    homeTextOf: ({ session }: CrossingPeer): string =>
      paragraphLogicalText(paragraphOf(readModel(session.document))),
    /** The text a peer shows in its caret's paragraph before the caret. */
    textBeforeCaret: (peer: CrossingPeer): string => {
      const { blockId, offset } = selectionOf(peer).head;
      const held = storyParagraphs(
        storyBody(readModel(peer.session.document), story),
      ).find(({ paragraph }) => paragraph.paraId === blockId);
      return held === undefined
        ? ""
        : paragraphLogicalText(held.paragraph).slice(0, offset);
    },
    selectionOf,
    refusals: () =>
      peers.flatMap(({ actor, events }) =>
        events.flatMap((event) =>
          event.type === "localEditRefused"
            ? [
                {
                  actor,
                  reason: event.reason,
                  ops: event.ops,
                  textReturned: event.textReturned === true,
                },
              ]
            : [],
        ),
      ),
  };
};

export type CrossingRoom = Awaited<ReturnType<typeof openCrossingRoom>>;

/** A document whose one paragraph reads `text`. */
export const paragraphDocument = (text: string): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          content: [{ type: "run", content: [{ type: "text", text }] }],
        },
      ],
    },
  },
});
