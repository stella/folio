import { panic } from "better-result";
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import * as fc from "fast-check";
import { TextSelection } from "prosemirror-state";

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

type ConnectionCounters = {
  opens: number;
  closes: number;
  active: number;
  maxActive: number;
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
  const makeCollaboration = (
    actor: string,
    counters?: ConnectionCounters,
  ): CanonicalRoomCollaboration => ({
    snapshot,
    actor,
    connect: () => {
      const connection = memoryRoom.connect();
      if (counters) {
        counters.opens += 1;
        counters.active += 1;
        counters.maxActive = Math.max(counters.maxActive, counters.active);
      }
      let closed = false;
      const close = (): void => {
        if (!closed) {
          closed = true;
          if (counters) {
            counters.closes += 1;
            counters.active -= 1;
          }
        }
        connection.disconnect();
      };
      return Object.assign(connection, { close });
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

type StepAction =
  | { type: "prepare" }
  | { type: "attachHost" }
  | { type: "peerEdit"; ch: string }
  | { type: "ensureView" }
  | { type: "retryViewCreation" }
  | { type: "destroyView" }
  | { type: "leaveRoom" }
  | { type: "switchToSecondDoc" };

type Step = {
  action: StepAction;
  settleAfter: boolean;
};

const stepActionArb: fc.Arbitrary<StepAction> = fc.oneof(
  fc.constant({ type: "prepare" as const }),
  fc.constant({ type: "attachHost" as const }),
  fc
    .constantFrom("A", "B", "C")
    .map((ch) => ({ type: "peerEdit" as const, ch })),
  fc.constant({ type: "ensureView" as const }),
  fc.constant({ type: "retryViewCreation" as const }),
  fc.constant({ type: "destroyView" as const }),
  fc.constant({ type: "leaveRoom" as const }),
  fc.constant({ type: "switchToSecondDoc" as const }),
);

const stepArb: fc.Arbitrary<Step> = fc.record({
  action: stepActionArb,
  settleAfter: fc.boolean(),
});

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

  for (const rewritten of [false, true])
    for (const exit of ["commit", "cancel"] as const)
      test(`a peer's edit waits for a composition and follows its ${exit}${rewritten ? " in a rewritten paragraph" : ""}`, async () => {
        const room = createRoomHarness("room-ime", "Start", "44444444");
        const host = document.body.appendChild(document.createElement("div"));
        const refusals: string[] = [];
        const collab = room.makeCollaboration("local");
        const manager = createHiddenEditorManager({
          getHost: () => host,
          getDocument: () => room.source,
          getStyles: () => null,
          getExtensionManager: () => undefined,
          getExternalPlugins: () => [],
          getCanonicalRoom: () => collab,
          getReadOnly: () => false,
          getDocumentIdentity: () => "room-ime",
          getDocumentContext: () => room.source,
          onTransaction: () => {},
          onCanonicalCompositionLayout: () => {},
          onSessionRefusal: (message) => refusals.push(message),
          getEmbeddedFontFamilyMap: () => undefined,
          onSelectionChange: () => {},
          onKeyDown: () => false,
          onReadOnlyEditAttempt: () => {},
          onEditorViewReady: () => {},
          onEditorViewDestroy: () => {},
          onRemoteSelectionsChange: () => {},
        });
        try {
          manager.ensureView();
          await settle();
          const view = manager.getView() ?? panic("Local view missing");
          const caret = 1 + "Start".length;
          view.dispatch(
            view.state.tr.setSelection(
              TextSelection.create(view.state.doc, caret),
            ),
          );
          view.dom.dispatchEvent(
            new CompositionEvent("compositionstart", { bubbles: true }),
          );
          const update = view.state.tr.insertText("漢字", caret);
          if (rewritten) update.split(caret);
          view.dispatch(update.setMeta("composition", 1));
          room.peerType("abc");
          await settle();
          expect(view.state.doc.textContent).not.toContain("abc");

          const end = new CompositionEvent("compositionend", { bubbles: true });
          // The DOM fixture drops the event's data.
          Object.defineProperty(end, "data", {
            value: exit === "commit" ? "漢字" : "",
          });
          view.dom.dispatchEvent(end);
          await new Promise<void>((resolve) => setTimeout(resolve, 40));
          await settle();
          const expected = exit === "commit" ? "abcStart漢字" : "abcStart";
          expect(view.state.doc.textContent).toBe(expected);
          expect(room.peerView.state.doc.textContent).toBe(expected);
          expect(refusals).toEqual([]);
        } finally {
          manager.destroyView();
          host.remove();
          room.destroy();
        }
      });

  test(
    "generated lifecycle orderings keep the mounted room text equal to peer and editable",
    async () => {
      await fc.assert(
        fc.property(
          fc.array(stepArb, { minLength: 2, maxLength: 10 }),
          fc.boolean(),
          async (steps, defer) => {
            const roomA = createRoomHarness("prop-room-a", "Alpha", "22222222");
            const roomB = createRoomHarness("prop-room-b", "Beta", "33333333");
            await settle();

            const host = document.createElement("div");
            let hostAttached = false;
            const counters: ConnectionCounters = {
              opens: 0,
              closes: 0,
              active: 0,
              maxActive: 0,
            };
            let active = roomA;
            let activeId = "prop-room-a";
            let activeCollab: CanonicalRoomCollaboration | undefined =
              roomA.makeCollaboration("local-a", counters);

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
                switch (step.action.type) {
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
                    active.peerType(step.action.ch);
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
                  case "leaveRoom":
                    activeCollab = undefined;
                    manager.syncExternalDocument();
                    break;
                  case "switchToSecondDoc":
                    active = roomB;
                    activeId = "prop-room-b";
                    activeCollab = roomB.makeCollaboration("local-b", counters);
                    manager.syncExternalDocument();
                    break;
                }
                expect(counters.maxActive).toBeLessThanOrEqual(1);
                if (step.settleAfter) {
                  await settle();
                }
              }

              if (!hostAttached) {
                document.body.append(host);
                hostAttached = true;
              }
              manager.ensureView();
              await settle();

              const view = manager.getView() ?? panic("Mounted view expected");
              expect(counters.maxActive).toBeLessThanOrEqual(1);
              if (activeCollab !== undefined) {
                expect(counters.active).toBe(1);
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
              } else {
                expect(counters.active).toBe(0);
                expect(view.editable).toBe(true);
              }
            } finally {
              manager.destroyView();
              await settle();
              host.remove();
              roomA.destroy();
              roomB.destroy();
            }
            expect(counters.maxActive).toBeLessThanOrEqual(1);
            expect(counters.active).toBe(0);
            expect(counters.closes).toBe(counters.opens);
          },
        ),
        propertyConfig({ numRuns: 20 }),
      );
    },
    propertyTestTimeout(15_000),
  );
});
