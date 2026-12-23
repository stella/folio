import { panic } from "better-result";
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import fc from "fast-check";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createEmptyDocument } from "../utils/createDocument";
import type { CanonicalRoomCollaboration } from "./canonicalRoomEditor";
import {
  type CanonicalMemoryRoom,
  createCanonicalMemoryRoom,
} from "./canonicalRoomTransport";
import { createHiddenEditorManager } from "./hiddenEditorManager";

const settle = async (): Promise<void> => {
  for (let round = 0; round < 15; round += 1) {
    await new Promise<void>((resolve) => setImmediate(resolve));
  }
};

const makeRoomSource = (initialText: string, paraId: string) => {
  const doc = createEmptyDocument({ initialText });
  const paragraph = doc.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected initial paragraph");
  paragraph.paraId = paraId;
  return doc;
};

const createRoomHarness = (
  snapshot: string,
  initialText: string,
  paraId: string,
) => {
  const source = makeRoomSource(initialText, paraId);
  const memoryRoom: CanonicalMemoryRoom = createCanonicalMemoryRoom({
    document: source,
    snapshot,
  });
  const makeCollaboration = (actor: string): CanonicalRoomCollaboration => ({
    snapshot,
    actor,
    connect: () => {
      const connection = memoryRoom.connect();
      return Object.assign(connection, { close: connection.disconnect });
    },
  });

  // Peer editor that is always mounted and drives real room edits.
  const peerHost = document.createElement("div");
  document.body.append(peerHost);
  const peerCollab = makeCollaboration("peer");
  const peerManager = createHiddenEditorManager({
    getHost: () => peerHost,
    getDocument: () => source,
    getStyles: () => null,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [],
    getCanonicalRoom: () => peerCollab,
    getReadOnly: () => false,
    getDocumentIdentity: () => snapshot,
    getDocumentContext: () => source,
    onTransaction: () => {},
    onCanonicalCompositionLayout: () => {},
    getEmbeddedFontFamilyMap: () => undefined,
    onSelectionChange: () => {},
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => {},
    onEditorViewReady: () => {},
    onEditorViewDestroy: () => {},
    onRemoteSelectionsChange: () => {},
  });
  peerManager.ensureView();
  const peerView = peerManager.getView() ?? panic("Peer view missing");

  const peerType = (text: string): void => {
    peerView.dom.dispatchEvent(
      new InputEvent("beforeinput", {
        inputType: "insertText",
        data: text,
        cancelable: true,
        bubbles: true,
      }),
    );
  };

  const destroy = (): void => {
    peerManager.destroyView();
    peerHost.remove();
  };

  return {
    source,
    makeCollaboration,
    peerView,
    peerType,
    destroy,
  };
};

type Step =
  | { type: "prepare" }
  | { type: "attachHost" }
  | { type: "peerEdit"; ch: string }
  | { type: "ensureView" }
  | { type: "retryViewCreation" }
  | { type: "destroyView" }
  | { type: "switchToSecondDoc" };

const stepArb: fc.Arbitrary<Step> = fc.oneof(
  fc.constant({ type: "prepare" as const }),
  fc.constant({ type: "attachHost" as const }),
  fc
    .constantFrom("A", "B", "C")
    .map((ch) => ({ type: "peerEdit" as const, ch })),
  fc.constant({ type: "ensureView" as const }),
  fc.constant({ type: "retryViewCreation" as const }),
  fc.constant({ type: "destroyView" as const }),
  fc.constant({ type: "switchToSecondDoc" as const }),
);

describe("hiddenEditorManager room lifecycle with deferred / late host", () => {
  let releaseDom: (() => void) | undefined;

  beforeAll(() => {
    releaseDom = acquireHarnessDom();
  });

  afterAll(() => {
    releaseDom?.();
  });

  test("prepareSession before host appears does not diverge a room with replayed peer edits", async () => {
    const roomA = createRoomHarness("room-a", "Start", "11111111");
    const host = document.createElement("div");
    let hostAttached = false;
    const collab = roomA.makeCollaboration("local");

    // Seed a peer edit into the room before the local editor mounts.
    await settle();
    roomA.peerType("!");
    await settle();

    const manager = createHiddenEditorManager({
      getHost: () => (hostAttached ? host : null),
      getDocument: () => roomA.source,
      getStyles: () => null,
      getExtensionManager: () => undefined,
      getExternalPlugins: () => [],
      getCanonicalRoom: () => collab,
      getReadOnly: () => false,
      deferView: () => true,
      getDocumentIdentity: () => "room-a",
      getDocumentContext: () => roomA.source,
      onTransaction: () => {},
      onCanonicalCompositionLayout: () => {},
      getEmbeddedFontFamilyMap: () => undefined,
      onSelectionChange: () => {},
      onKeyDown: () => false,
      onReadOnlyEditAttempt: () => {},
      onEditorViewReady: () => {},
      onEditorViewDestroy: () => {},
      onRemoteSelectionsChange: () => {},
    });

    try {
      // Simulates Vue paintFromPrecomputedState running before hiddenContainer mounts.
      expect(manager.prepareSession()).not.toBeNull();
      await settle();

      document.body.append(host);
      hostAttached = true;
      manager.ensureView();
      await settle();

      const view = manager.getView() ?? panic("Local view missing");
      expect(view.state.doc.textContent).toBe(
        roomA.peerView.state.doc.textContent,
      );
      expect(view.editable).toBe(true);

      // Local edit must still succeed and reach the peer.
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "X",
          cancelable: true,
          bubbles: true,
        }),
      );
      await settle();
      expect(roomA.peerView.state.doc.textContent).toBe(
        view.state.doc.textContent,
      );
      expect(view.state.doc.textContent).toContain("X");
    } finally {
      manager.destroyView();
      host.remove();
      roomA.destroy();
    }
  });

  test(
    "generated lifecycle orderings keep the mounted room text equal to peer and editable",
    async () => {
      const config = propertyConfig({ numRuns: 20 });
      await fc.assert(
        fc.asyncProperty(
          fc.array(stepArb, { minLength: 2, maxLength: 10 }),
          fc.boolean(),
          async (steps, defer) => {
            const roomA = createRoomHarness("prop-room-a", "Alpha", "22222222");
            const roomB = createRoomHarness("prop-room-b", "Beta", "33333333");
            await settle();

            const host = document.createElement("div");
            let hostAttached = false;
            let active = roomA;
            let activeId = "prop-room-a";
            let activeCollab = roomA.makeCollaboration("local-a");

            const manager = createHiddenEditorManager({
              getHost: () => (hostAttached ? host : null),
              getDocument: () => active.source,
              getStyles: () => null,
              getExtensionManager: () => undefined,
              getExternalPlugins: () => [],
              getCanonicalRoom: () => activeCollab,
              getReadOnly: () => false,
              deferView: () => defer,
              getDocumentIdentity: () => activeId,
              getDocumentContext: () => active.source,
              onTransaction: () => {},
              onCanonicalCompositionLayout: () => {},
              getEmbeddedFontFamilyMap: () => undefined,
              onSelectionChange: () => {},
              onKeyDown: () => false,
              onReadOnlyEditAttempt: () => {},
              onEditorViewReady: () => {},
              onEditorViewDestroy: () => {},
              onRemoteSelectionsChange: () => {},
            });

            try {
              for (const step of steps) {
                switch (step.type) {
                  case "prepare":
                    manager.prepareSession();
                    break;
                  case "attachHost":
                    if (!hostAttached) {
                      document.body.append(host);
                      hostAttached = true;
                    }
                    break;
                  case "peerEdit":
                    active.peerType(step.ch);
                    break;
                  case "ensureView":
                    manager.ensureView();
                    break;
                  case "retryViewCreation":
                    manager.retryViewCreation();
                    break;
                  case "destroyView":
                    manager.destroyView();
                    break;
                  case "switchToSecondDoc":
                    active = roomB;
                    activeId = "prop-room-b";
                    activeCollab = roomB.makeCollaboration("local-b");
                    manager.syncExternalDocument();
                    break;
                }
                await settle();
              }

              if (!hostAttached) {
                document.body.append(host);
                hostAttached = true;
              }
              manager.ensureView();
              await settle();

              const view = manager.getView() ?? panic("Mounted view expected");
              expect(view.state.doc.textContent).toBe(
                active.peerView.state.doc.textContent,
              );
              expect(view.editable).toBe(true);

              view.dom.dispatchEvent(
                new InputEvent("beforeinput", {
                  inputType: "insertText",
                  data: "Z",
                  cancelable: true,
                  bubbles: true,
                }),
              );
              await settle();
              expect(active.peerView.state.doc.textContent).toBe(
                view.state.doc.textContent,
              );
              expect(view.state.doc.textContent).toContain("Z");
            } finally {
              manager.destroyView();
              host.remove();
              roomA.destroy();
              roomB.destroy();
            }
          },
        ),
        config,
      );
    },
    propertyTestTimeout(15_000),
  );
});
