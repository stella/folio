import { Result } from "better-result";
import { expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import { itemAt } from "../../../../test/itemAt";
import { canonicalSnapshotId } from "../canonical/canonicalRoomBase";
import {
  type CanonicalCommit,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { readModel } from "../types/documentModel";
import { documentText, paragraphs } from "./__tests__/canonicalPeerEdits";
import { expectWireBatch, settle } from "./__tests__/canonicalRoomPeers";
import {
  type CanonicalCollaborationEvent,
  joinCanonicalRoom,
} from "./canonicalCollaboration";
import { createCanonicalMemoryRoom } from "./canonicalRoomTransport";
import { prepareCanonicalStructure } from "./canonicalStructure";

for (const kind of ["plain", "numbered", "authored"] as const) {
  for (const action of ["joinForward", "split", "replaceBlocks"] as const) {
    test(`room history for ${action} on ${kind} paragraphs`, async () => {
      const model = fromMarkdown(
        kind === "plain" ? "First\n\nSecond" : "1. First\n2. Second",
      );
      if (kind === "authored")
        for (const item of paragraphs(model)) {
          item.formatting = {
            ...item.formatting,
            indentLeft: 1080,
            indentFirstLine: -240,
            hangingIndent: true,
          };
        }
      const bytes = (
        await prepareCanonicalDocxInput(await createDocx(model))
      ).unwrap();
      const parse = () => parseDocx(bytes, { preloadFonts: false });
      const snapshot = await canonicalSnapshotId(bytes);
      const room = createCanonicalMemoryRoom({
        snapshot,
        document: readModel(
          createCanonicalSession(await parse()).unwrap().document,
        ),
      });
      const join = async (actor: string) => {
        const document = await parse();
        let state: EditorState;
        const transport = room.connect();
        const submit = transport.submit;
        transport.submit = (batch) => {
          expectWireBatch(batch);
          return submit(batch);
        };
        const events: CanonicalCollaborationEvent[] = [];
        const peer = (
          await joinCanonicalRoom({
            onEvent: (event) => events.push(event),
            actor,
            snapshot,
            transport,
            open: (idLease) =>
              createCanonicalSession(document, undefined, { idLease }).map(
                (session) => {
                  state = EditorState.create({ doc: session.projection.doc });
                  return {
                    session,
                    editor: {
                      state: () => state,
                      publish: (commit: CanonicalCommit) => {
                        const published = publishCanonicalProjection({
                          session,
                          state,
                          commit,
                        });
                        if (published.isErr())
                          return Result.err(published.error);
                        state = published.value.state;
                        return Result.ok(undefined);
                      },
                    },
                  };
                },
              ),
          })
        ).unwrap();
        return { peer, events, state: () => state };
      };
      const writer = await join("writer");
      const live = await join("live");
      await settle();
      const { session } = writer.peer;
      const first = itemAt(paragraphs(readModel(session.document)), 0);
      let state = writer.state();
      state = state.apply(
        state.tr.setSelection(
          TextSelection.create(state.doc, action === "split" ? 3 : 6),
        ),
      );
      const edit =
        action === "replaceBlocks"
          ? session.prepareOperations(state, [
              {
                type: "replaceBlocks",
                story: "main",
                expected: [structuredClone(first)],
                blocks: [
                  {
                    ...structuredClone(first),
                    content: [
                      {
                        type: "run",
                        content: [{ type: "text", text: "Other" }],
                      },
                    ],
                  },
                ],
              },
            ])
          : prepareCanonicalStructure(session, state, "main", action);
      const changed = {
        joinForward: "FirstSecond",
        split: "Fi\nrst\nSecond",
        replaceBlocks: "Other\nSecond",
      }[action];
      for (const [index, text] of [
        changed,
        "First\nSecond",
        changed,
      ].entries()) {
        let prepared = edit;
        if (index === 1) prepared = session.prepareUndo(state);
        if (index === 2) prepared = session.prepareRedo(state);
        state = publishCanonicalProjection({
          session,
          state,
          commit: prepared.unwrap(),
        }).unwrap().state;
        await settle();
        const fresh = await join("fresh-" + index);
        await settle();
        // Known open case. With inherited indents the review comparison
        // still sees different fields on the screen and in the room.
        if (kind === "numbered" && action === "joinForward" && index === 1) {
          expect(writer.peer.stopped).toBe(true);
          expect(
            writer.events.flatMap((event) =>
              event.type === "stopped" ? [event.error.message] : [],
            ),
          ).toEqual([
            expect.stringContaining("states other review fields than expected"),
          ]);
          expect(room.headRev).toBe(1);
          for (const { peer } of [live, fresh]) {
            expect(peer.stopped).toBe(false);
            expect(documentText(readModel(peer.session.document))).toBe(
              changed,
            );
          }
          fresh.peer.leave();
          break;
        }
        expect(room.headRev).toBe(index + 1);
        expect(documentText(room.document)).toBe(text);
        for (const { peer } of [writer, live, fresh]) {
          expect(peer.stopped).toBe(false);
          expect(peer.headRev).toBe(room.headRev);
          expect(documentText(readModel(peer.session.document))).toBe(text);
        }
        fresh.peer.leave();
      }
      writer.peer.leave();
      live.peer.leave();
    });
  }
}
