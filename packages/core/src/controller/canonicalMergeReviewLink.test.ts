import { Result } from "better-result";
import { expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import { CanonicalPublicOperations } from "../canonical/canonicalPublicOperations";
import {
  type CanonicalCommit,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { readModel } from "../types/documentModel";
import { joinCanonicalRoom } from "./canonicalCollaboration";
import { createCanonicalMemoryRoom } from "./canonicalRoomTransport";

const settle = () => new Promise<void>((resolve) => setImmediate(resolve));

test("a reviewer follows a numbered merge and the next edit in the room", async () => {
  const snapshot = "numbered";
  const document = await parseDocx(
    await createDocx(fromMarkdown("1. First\n2. Second")),
  );
  const room = createCanonicalMemoryRoom({
    snapshot,
    document: readModel(createCanonicalSession(document).unwrap().document),
  });
  const join = async (actor: string) => {
    let state: EditorState;
    const peer = (
      await joinCanonicalRoom({
        actor,
        snapshot,
        transport: room.connect(),
        open: (idLease) =>
          createCanonicalSession(document, undefined, { idLease }).map(
            (session) => {
              state = EditorState.create({ doc: session.projection.doc });
              return {
                session,
                editor: {
                  state: () => state,
                  publish: (commit) => {
                    const result = publishCanonicalProjection({
                      session,
                      state,
                      commit,
                    });
                    if (result.isErr()) return Result.err(result.error);
                    state = result.value.state;
                    return Result.ok(undefined);
                  },
                },
              };
            },
          ),
      })
    ).unwrap();
    const session = peer.session;
    const publish = (commit: CanonicalCommit) => {
      state = publishCanonicalProjection({ session, state, commit }).unwrap()
        .state;
      return true;
    };
    const executor = new CanonicalPublicOperations({
      session,
      publish,
      getState: () => state,
      undoLimit: 4,
      snapshotState: ({ doc }) => createFolioAIEditSnapshot(doc),
    });
    const read = () => createFolioAIEditSnapshot(state.doc);
    return { peer, executor, read };
  };
  const writer = await join("writer");
  const reader = await join("reader");
  const first = writer.read().blocks[0];
  if (!first) throw new Error("Missing first item");
  const merge = writer.executor.apply({
    snapshot: writer.read(),
    undefinedReferences: "refuse",
    batch: {
      version: 1,
      mode: "tracked-changes",
      operations: [
        {
          type: "mergeBlockWithNext",
          id: "merge",
          blockId: first.id,
          mergedParagraphProperties: { numbering: { kind: "none" } },
        },
      ],
    },
  });
  expect(merge.skipped).toEqual([]);
  await settle();
  expect(
    room.journal.map((batch) => batch.ops.map((op) => op.type)),
  ).toContainEqual(["setParagraphProps", "setParagraphReview"]);
  expect(reader.peer.stopped).toBe(false);
  const edit = writer.executor.apply({
    snapshot: writer.read(),
    undefinedReferences: "refuse",
    batch: {
      version: 1,
      mode: "direct",
      operations: [
        {
          type: "replaceInBlock",
          id: "edit",
          blockId: first.id,
          find: "First",
          replace: "Opening",
        },
      ],
    },
  });
  expect(edit.skipped).toEqual([]);
  await settle();
  expect(reader.peer.stopped).toBe(false);
  expect(reader.peer.headRev).toBe(room.headRev);
  expect(reader.read().blocks[0]?.text).toBe("Opening");
  writer.peer.leave();
  reader.peer.leave();
});
