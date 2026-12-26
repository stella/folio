import { panic } from "better-result";
import { expect, test } from "bun:test";

import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  type DocumentBatch,
} from "@stll/docx-core/ops";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import type { CanonicalHistoryDrop } from "../canonical/canonicalSession";
import { createEmptyDocument } from "../utils/createDocument";
import type { CanonicalRoomCollaboration } from "./canonicalRoomEditor";
import {
  type CanonicalMemoryRoom,
  type CanonicalRoomSubmission,
  createCanonicalMemoryRoom,
} from "./canonicalRoomTransport";
import { createHiddenEditorManager } from "./hiddenEditorManager";

/*
 * Two hidden editors joined to one canonical room in memory: the binding the
 * adapters drive, with real views over a DOM.
 */

const SNAPSHOT = "canonical-room-manager-test";

/** Let every promise continuation and hop run. */
const settle = async () => {
  for (let round = 0; round < 20; round += 1)
    await new Promise<void>((resolve) => setImmediate(resolve));
};

/** `holdFirst`: the first edit sent waits for `refuse` instead of the room. */
const openEditors = ({ holdFirst = false } = {}) => {
  let room: CanonicalMemoryRoom | undefined;
  const open = (actor: string) => {
    const host = document.createElement("div");
    document.body.append(host);
    const source = createEmptyDocument({ initialText: "Start" });
    const paragraph = source.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") return panic("Expected a paragraph.");
    paragraph.paraId = "12345678";
    const drops: CanonicalHistoryDrop[] = [];
    const events: string[] = [];
    const returned: boolean[] = [];
    const access = { readOnly: false };
    let holds = holdFirst;
    let refuse = (): void => panic("No edit waits.");
    let shown = { document: source, identity: "0" };
    const collaboration: CanonicalRoomCollaboration = {
      snapshot: SNAPSHOT,
      actor,
      onEvent: (event) => {
        events.push(event.type);
        if (event.type === "localEditRefused")
          returned.push(event.textReturned === true);
      },
      connect: (base) => {
        room ??= createCanonicalMemoryRoom({
          document: base.document,
          snapshot: base.snapshot,
        });
        const connection = room.connect();
        const { submit } = connection;
        return Object.assign(connection, {
          close: connection.disconnect,
          submit: (batch: DocumentBatch) => {
            if (!holds) return submit(batch);
            holds = false;
            return new Promise<CanonicalRoomSubmission>((resolve) => {
              refuse = () =>
                resolve({
                  type: "reject",
                  opId: batch.opId,
                  reason: new BatchRejection({
                    reason: BATCH_REJECTION_REASONS.CONFLICT,
                    message: "Refused.",
                  }),
                  headRev: connection.headRev,
                });
            });
          },
        });
      },
    };
    const manager = createHiddenEditorManager({
      getHost: () => host,
      getDocument: () => shown.document,
      getStyles: () => null,
      getExtensionManager: () => undefined,
      getExternalPlugins: () => [],
      getCanonicalRoom: () => collaboration,
      getReadOnly: () => access.readOnly,
      onCanonicalHistoryDrop: (drop) => drops.push(drop),
      getDocumentIdentity: () => shown.identity,
      getDocumentContext: () => shown.document,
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
    manager.ensureView();
    const view = manager.getView() ?? panic("The editor has no view.");
    const type = (text: string) =>
      view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: text,
          cancelable: true,
          bubbles: true,
        }),
      );
    const close = () => {
      manager.destroyView();
      host.remove();
    };
    const replace = () => {
      shown = {
        document: createEmptyDocument({ initialText: "Next" }),
        identity: "1",
      };
      manager.syncExternalDocument();
    };
    return {
      manager,
      view,
      type,
      drops,
      events,
      returned,
      access,
      refuse: () => refuse(),
      replace,
      close,
    };
  };
  return { open };
};

test("a peer's edit that removes a local step reaches the host as a history drop", async () => {
  const releaseDom = acquireHarnessDom();
  const editors = openEditors();
  const first = editors.open("first");
  const second = editors.open("second");
  try {
    // Neither editor takes local edits before the room granted its lease.
    expect(first.view.editable).toBe(false);
    await settle();
    expect(first.view.editable).toBe(true);
    expect(second.view.editable).toBe(true);

    first.manager.api.setSelection(6);
    first.type("!");
    await settle();
    expect(second.view.state.doc.textContent).toBe("Start!");
    expect(first.manager.api.canUndo()).toBe(true);
    expect(first.drops).toEqual([]);

    // The second editor replaces the paragraph's text, the first editor's
    // keystroke with it: its undo step no longer applies.
    second.manager.api.setSelection(1, 7);
    second.type("x");
    await settle();
    expect(first.view.state.doc.textContent).toBe("x");
    expect(second.view.state.doc.textContent).toBe("x");
    expect(first.drops).toEqual([{ undo: 1, redo: 0 }]);
    expect(first.manager.api.canUndo()).toBe(false);
    expect(second.drops).toEqual([]);
  } finally {
    first.close();
    second.close();
    releaseDom();
  }
});

test("a closed editor leaves the room and its view takes no peer's edit", async () => {
  const releaseDom = acquireHarnessDom();
  const editors = openEditors();
  const first = editors.open("first");
  const second = editors.open("second");
  try {
    await settle();
    first.close();
    second.manager.api.setSelection(6);
    second.type("?");
    await settle();
    expect(second.view.state.doc.textContent).toBe("Start?");
    expect(first.manager.getView()).toBeNull();
  } finally {
    second.close();
    releaseDom();
  }
});

test("a composition that ends with its document takes no peer's edit that waited for it", async () => {
  const releaseDom = acquireHarnessDom();
  const editors = openEditors();
  const first = editors.open("first");
  const second = editors.open("second");
  try {
    await settle();
    first.manager.api.setSelection(1);
    first.view.dom.dispatchEvent(
      new CompositionEvent("compositionstart", { bubbles: true }),
    );
    first.view.dispatch(
      first.view.state.tr.insertText("\u3042", 1).setMeta("composition", 1),
    );
    second.manager.api.setSelection(6);
    second.type("?");
    await settle();
    first.events.length = 0;
    first.replace();
    // Leaving the room is no failure to follow it.
    expect(first.events).not.toContain("stopped");
  } finally {
    first.close();
    second.close();
    releaseDom();
  }
});

test.each([
  { name: "comes back while editing", readOnly: [], returned: true },
  {
    name: "comes back once read-only ended before the refusal",
    readOnly: [true, false],
    returned: true,
  },
  {
    name: "is only reported when read-only began before the refusal",
    readOnly: [true],
    returned: false,
  },
])("text of a refused edit $name", async ({ readOnly, returned }) => {
  const releaseDom = acquireHarnessDom();
  const editor = openEditors({ holdFirst: true }).open("first");
  try {
    await settle();
    editor.manager.api.setSelection(6);
    editor.type("!");
    await settle();
    expect(editor.view.state.doc.textContent).toBe("Start!");
    for (const value of readOnly) editor.access.readOnly = value;
    editor.refuse();
    await settle();
    const text = returned ? "Start!" : "Start";
    expect(editor.view.state.doc.textContent).toBe(text);
    expect(editor.returned).toEqual([returned]);
    expect(editor.manager.api.canUndo()).toBe(returned);
    // Text that was only reported does not come back later.
    editor.access.readOnly = false;
    await settle();
    expect(editor.view.state.doc.textContent).toBe(text);
    expect(editor.returned).toEqual([returned]);
  } finally {
    editor.close();
    releaseDom();
  }
});
