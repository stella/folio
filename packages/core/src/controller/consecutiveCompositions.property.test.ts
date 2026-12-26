/**
 * What a person composes with an input method is in the document once it is
 * committed, however soon the next composition, key or blur follows, and what
 * they cancel is not. Undo takes back whole steps.
 */

import { panic } from "better-result";
import { expect, jest, test } from "bun:test";
import fc from "fast-check";
import { TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { EDITOR_MODES } from "../__tests__/editorHarness";
import type { Document, Paragraph } from "../types/document";
import {
  type CanonicalMemoryRoom,
  createCanonicalMemoryRoom,
} from "./canonicalRoomTransport";
import { createHeaderFooterEditorManager } from "./headerFooterEditorManager";
import {
  createHiddenEditorManager,
  type HiddenEditorManagerDeps,
} from "./hiddenEditorManager";

const TEXT = "Some text";
const CARET = 5;
const HEADER = { kind: "header", rId: "rIdHeader" } as const;

const paragraph = (paraId: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text: TEXT }] }],
});

const sourceDocument = (): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [paragraph("12345678")],
      finalSectionProperties: {
        headerReferences: [{ type: "default", rId: HEADER.rId }],
      },
    },
    headers: new Map([
      [
        HEADER.rId,
        {
          type: "header",
          hdrFtrType: "default",
          content: [paragraph("23456789")],
        },
      ],
    ]),
  },
});

const STORIES = ["body", "header"] as const;
type Story = (typeof STORIES)[number];
type Mode = (typeof EDITOR_MODES)[number];

/** Editors joined to one room, so that a peer can change the document. */
const openRoom = () => {
  let room: CanonicalMemoryRoom | undefined;
  const closing: (() => void)[] = [];
  const open = (actor: string, story: Story, mode: Mode) => {
    const bodyHost = document.createElement("div");
    const storyHost = document.createElement("div");
    document.body.append(bodyHost, storyHost);
    const source = sourceDocument();
    const refusals: string[] = [];
    const deps: HiddenEditorManagerDeps = {
      getHost: () => bodyHost,
      getDocument: () => source,
      getStyles: () => null,
      getEmbeddedFontFamilyMap: () => undefined,
      getExtensionManager: () => undefined,
      getExternalPlugins: () => [],
      getReadOnly: () => false,
      getDocumentIdentity: () => "compositions",
      getDocumentContext: () => source,
      getEditingMode: () => mode,
      getSuggestionAuthor: () => actor,
      getCanonicalRoom: () => ({
        snapshot: "compositions",
        actor,
        connect: (base) => {
          room ??= createCanonicalMemoryRoom({
            document: base.document,
            snapshot: base.snapshot,
          });
          const connection = room.connect();
          return Object.assign(connection, { close: connection.disconnect });
        },
      }),
      onTransaction: () => {},
      onCanonicalCompositionLayout: () => {},
      onSelectionChange: () => {},
      onKeyDown: () => false,
      onReadOnlyEditAttempt: () => {},
      onEditorViewReady: () => {},
      onEditorViewDestroy: () => {},
      onRemoteSelectionsChange: () => {},
      onSessionRefusal: (message) => refusals.push(message),
    };
    const manager = createHiddenEditorManager(deps);
    const headers = createHeaderFooterEditorManager({
      getHost: () => storyHost,
      getCanonicalApi: () => manager.api,
      readCanonicalDocument: () => manager.readCanonicalDocument(),
      getStyles: () => null,
      onSessionRefusal: (message) => refusals.push(message),
    });
    manager.ensureView();
    headers.sync();
    const view = (): EditorView =>
      (story === "body" ? manager.getView() : headers.getView(HEADER.rId)) ??
      panic("The story has no view.");
    closing.push(() => {
      headers.destroy();
      manager.destroyView();
      bodyHost.remove();
      storyHost.remove();
    });
    return { manager, headers, view, refusals };
  };
  return {
    open,
    close: () => {
      for (const close of closing) close();
    },
  };
};

const pauseArb = fc.integer({ min: 0, max: 60 });
const gestureArb = fc.oneof(
  {
    weight: 4,
    arbitrary: fc.record({
      type: fc.constant("compose" as const),
      updates: fc.array(fc.integer({ min: 1, max: 3 }), {
        minLength: 1,
        maxLength: 3,
      }),
      end: fc.constantFrom("commit", "cancel", "blur"),
      /** Before the first update, between updates, before the end, after it. */
      pauses: fc.tuple(pauseArb, pauseArb, pauseArb, pauseArb),
    }),
  },
  fc.record({ type: fc.constant("key" as const), pause: pauseArb }),
  fc.record({ type: fc.constant("blur" as const), pause: pauseArb }),
  fc.record({ type: fc.constant("undo" as const), pause: pauseArb }),
  fc.record({ type: fc.constant("peer" as const), pause: pauseArb }),
);
type Gesture =
  typeof gestureArb extends fc.Arbitrary<infer Value> ? Value : never;

/** Lets the room's promises run; no clock is involved. */
const deliver = async () => {
  for (let round = 0; round < 40; round += 1) await Promise.resolve();
};

const pressKey = (view: EditorView, data: string) => {
  showCaret(view);
  view.dom.dispatchEvent(
    new InputEvent("beforeinput", {
      inputType: "insertText",
      data,
      bubbles: true,
      cancelable: true,
    }),
  );
};

/**
 * Show the caret natively, which a browser does for a focused view. The test
 * DOM announces a native selection in the middle of setting it, so the view
 * stays without real focus.
 */
const showCaret = (view: EditorView) => {
  const { node, offset } = view.domAtPos(view.state.selection.head);
  view.dom.ownerDocument.getSelection()?.collapse(node, offset);
};

const pressUndo = (view: EditorView) => {
  showCaret(view);
  view.dom.dispatchEvent(
    new KeyboardEvent("keydown", {
      key: "z",
      ctrlKey: true,
      bubbles: true,
      cancelable: true,
    }),
  );
};

const leaveAndReturn = (view: EditorView) => {
  view.dom.dispatchEvent(new FocusEvent("blur"));
  view.dom.dispatchEvent(new FocusEvent("focus"));
};

/** One composition's events and edits, in the order Chromium sends them. */
const compose = async (
  view: () => EditorView,
  { updates, end, pauses }: Extract<Gesture, { type: "compose" }>,
  text: string,
) => {
  const [first, between, before, after] = pauses;
  const target = view().dom;
  showCaret(view());
  const send = (type: string, data: string) =>
    target.dispatchEvent(new CompositionEvent(type, { data, bubbles: true }));
  send("compositionstart", "");
  jest.advanceTimersByTime(first);
  const { from } = view().state.selection;
  let shown = 0;
  const propose = (data: string) => {
    send("compositionupdate", data);
    target.dispatchEvent(
      new InputEvent("beforeinput", {
        inputType: "insertCompositionText",
        data,
        isComposing: true,
        bubbles: true,
      }),
    );
    const { tr } = view().state;
    view().dispatch(
      tr.insertText(data, from, from + shown).setMeta("composition", 1),
    );
    shown = data.length;
  };
  for (const length of updates) {
    propose(text.slice(0, length));
    await deliver();
    jest.advanceTimersByTime(between);
  }
  jest.advanceTimersByTime(before);
  const final = end === "cancel" ? "" : text;
  propose(final);
  send("compositionend", final);
  if (end === "blur") leaveAndReturn(view());
  jest.advanceTimersByTime(after);
};

for (const story of STORIES)
  for (const mode of EDITOR_MODES)
    test(
      `every committed composition is in the ${story} once while ${mode}`,
      async () => {
        await assertProperty(
          fc.asyncProperty(
            fc.array(gestureArb, { minLength: 1, maxLength: 7 }),
            async (gestures) => {
              const releaseDom = acquireHarnessDom();
              jest.useFakeTimers();
              const room = openRoom();
              try {
                const { manager, headers, view, refusals } = room.open(
                  "writer",
                  story,
                  mode,
                );
                const peer = room.open("peer", "body", "editing");
                await deliver();
                const { doc } = view().state;
                view().dispatch(
                  view().state.tr.setSelection(
                    TextSelection.create(doc, 1 + CARET),
                  ),
                );
                const steps: string[] = [];
                let peers = "";
                const reads = (count: number) =>
                  (story === "body" ? peers : "") +
                  TEXT.slice(0, CARET) +
                  steps.slice(0, count).join("") +
                  TEXT.slice(CARET);
                for (const [index, gesture] of gestures.entries()) {
                  // No two gestures write the same characters.
                  const text = String.fromCodePoint(
                    ...[0, 1, 2].map((at) => 0x4e_00 + index * 3 + at),
                  );
                  switch (gesture.type) {
                    case "compose":
                      await compose(view, gesture, text);
                      if (gesture.end !== "cancel") steps.push(text);
                      break;
                    case "key":
                      pressKey(view(), text.slice(0, 1));
                      steps.push(text.slice(0, 1));
                      jest.advanceTimersByTime(gesture.pause);
                      break;
                    case "undo": {
                      const composed = gestures.at(index - 1);
                      const isAfterCommit =
                        index > 0 &&
                        composed?.type === "compose" &&
                        composed.end !== "cancel";
                      pressUndo(view());
                      // Keys typed in a row may share a step; a composition
                      // has its own.
                      const left = isAfterCommit
                        ? steps.length - 1
                        : steps.findIndex(
                            (_, count) =>
                              reads(count) === view().state.doc.textContent,
                          );
                      steps.length = Math.max(0, left);
                      expect(view().state.doc.textContent).toBe(
                        reads(steps.length),
                      );
                      jest.advanceTimersByTime(gesture.pause);
                      break;
                    }
                    case "blur":
                      leaveAndReturn(view());
                      jest.advanceTimersByTime(gesture.pause);
                      break;
                    case "peer": {
                      // Waits until the room holds the writer's suggestions.
                      if (mode === "suggesting") {
                        jest.advanceTimersByTime(100);
                        await deliver();
                      }
                      const own = peer.view();
                      own.dispatch(
                        own.state.tr.setSelection(
                          TextSelection.create(own.state.doc, 1),
                        ),
                      );
                      pressKey(own, "p");
                      peers += "p";
                      await deliver();
                      jest.advanceTimersByTime(gesture.pause);
                      break;
                    }
                    default:
                      gesture satisfies never;
                  }
                  await deliver();
                }
                jest.advanceTimersByTime(100);
                await deliver();
                expect(refusals).toEqual([]);
                expect(view().state.selection.head).toBe(
                  1 + reads(steps.length).length - TEXT.length + CARET,
                );
                expect(view().state.doc.textContent).toBe(reads(steps.length));
                if (mode === "suggesting")
                  view().state.doc.descendants((node) => {
                    if (
                      !node.isText ||
                      !/[\u4E00-\u9FFF]/u.test(node.text ?? "")
                    )
                      return;
                    expect(node.marks.map(({ type }) => type.name)).toContain(
                      "insertion",
                    );
                  });
                expect(peer.manager.getView()?.state.doc.textContent).toBe(
                  peers +
                    (story === "body"
                      ? reads(steps.length).slice(peers.length)
                      : TEXT),
                );
                let left = steps.length;
                while (left > 0) {
                  expect(manager.api.undo()).toBe(true);
                  headers.sync();
                  const text = view().state.doc.textContent;
                  const next = steps.findIndex(
                    (_, count) => reads(count) === text,
                  );
                  expect(next).toBeGreaterThanOrEqual(0);
                  expect(next).toBeLessThan(left);
                  left = next;
                }
              } finally {
                room.close();
                jest.useRealTimers();
                releaseDom();
              }
            },
          ),
          { id: `consecutive-compositions-${story}-${mode}`, numRuns: 60 },
        );
      },
      propertyTestTimeout(120_000),
    );
