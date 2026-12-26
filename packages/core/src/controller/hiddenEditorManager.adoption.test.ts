import { panic } from "better-result";
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import { Plugin } from "prosemirror-state";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { createEmptyDocument } from "../utils/createDocument";
import type { CanonicalRoomCollaboration } from "./canonicalRoomEditor";
import { createCanonicalMemoryRoom } from "./canonicalRoomTransport";
import { createHiddenEditorManager } from "./hiddenEditorManager";

const settle = async (): Promise<void> => {
  for (let round = 0; round < 15; round += 1) {
    await new Promise<void>((resolve) => setImmediate(resolve));
  }
};

const typeText = (view: { dom: HTMLElement }, data: string): void => {
  view.dom.dispatchEvent(
    new InputEvent("beforeinput", {
      inputType: "insertText",
      data,
      cancelable: true,
      bubbles: true,
    }),
  );
};

/** An editor whose plugin and room run `onPluginOpen` and `onConnect` first. */
const openHarness = ({ inRoom = true, deferView = false } = {}) => {
  const host = document.createElement("div");
  document.body.append(host);
  const hooks = { onPluginOpen: () => {}, onConnect: () => {} };
  const counts = { attempts: 0, connections: 0, ready: 0, pluginViews: 0 };
  const load = (text: string) => {
    const loaded = createEmptyDocument({ initialText: text });
    const paragraph = loaded.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") panic("Expected a paragraph.");
    paragraph.paraId = "11111111";
    const memoryRoom = createCanonicalMemoryRoom({
      document: loaded,
      snapshot: text,
    });
    const room: CanonicalRoomCollaboration = {
      snapshot: text,
      actor: "local",
      connect: () => {
        counts.attempts += 1;
        hooks.onConnect();
        const connection = memoryRoom.connect();
        counts.connections += 1;
        return Object.assign(connection, {
          close: () => {
            counts.connections -= 1;
            connection.disconnect();
          },
        });
      },
    };
    return {
      document: loaded,
      identity: text,
      room: inRoom ? room : undefined,
    };
  };
  let shown = load("First");
  const plugin = new Plugin({
    view: () => {
      hooks.onPluginOpen();
      counts.pluginViews += 1;
      return {
        destroy: () => {
          counts.pluginViews -= 1;
        },
      };
    },
  });
  const manager = createHiddenEditorManager({
    getHost: () => host,
    getDocument: () => shown.document,
    getStyles: () => null,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [plugin],
    getCanonicalRoom: () => shown.room,
    getReadOnly: () => false,
    getDocumentIdentity: () => shown.identity,
    getDocumentContext: () => shown.document,
    onTransaction: () => {},
    onCanonicalCompositionLayout: () => {},
    getEmbeddedFontFamilyMap: () => undefined,
    onSelectionChange: () => {},
    onSessionRefusal: () => {},
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => {},
    onEditorViewReady: () => {
      counts.ready += 1;
    },
    onEditorViewDestroy: () => {},
    onRemoteSelectionsChange: () => {},
    deferView: () => deferView,
  });
  return {
    manager,
    hooks,
    counts,
    show: (text: string) => {
      shown = load(text);
    },
    expectEditable: async (text: string) => {
      await settle();
      const view = manager.getView() ?? panic("Expected a view.");
      expect(view.state.doc.textContent).toBe(text);
      expect(view.editable).toBe(true);
      expect(counts.pluginViews).toBe(1);
      expect(counts.connections).toBe(inRoom ? 1 : 0);
      manager.api.setSelection(1);
      typeText(view, "Z");
      expect(view.state.doc.textContent).toBe(`Z${text}`);
    },
    close: () => {
      manager.destroyView();
      expect(counts.connections).toBe(0);
      host.remove();
    },
  };
};

const failOnce = (failure: Error): (() => void) => {
  let failing = true;
  return () => {
    if (!failing) return;
    failing = false;
    throw failure;
  };
};

describe("hiddenEditorManager adopting a document", () => {
  let releaseDom: (() => void) | undefined;
  beforeAll(() => {
    releaseDom = acquireHarnessDom();
  });
  afterAll(() => {
    releaseDom?.();
  });

  for (const hook of ["onPluginOpen", "onConnect"] as const) {
    test(`the next sync finishes a swap that ${hook} interrupted`, async () => {
      const editor = openHarness();
      const failure = new TypeError(hook);
      try {
        editor.manager.syncExternalDocument();
        await settle();
        editor.show("Second");
        editor.hooks[hook] = failOnce(failure);
        expect(() => editor.manager.syncExternalDocument()).toThrow(failure);
        await settle();
        editor.manager.syncExternalDocument();
        await editor.expectEditable("Second");
      } finally {
        editor.close();
      }
    });
  }

  for (const deferView of [false, true]) {
    test(`the next sync finishes a first mount whose room did not open (deferView: ${String(deferView)})`, async () => {
      const editor = openHarness({ deferView });
      const failure = new TypeError("connect");
      try {
        editor.hooks.onConnect = failOnce(failure);
        expect(() => editor.manager.syncExternalDocument()).toThrow(failure);
        const mounted = editor.manager.getView();
        editor.manager.syncExternalDocument();
        await editor.expectEditable("First");
        expect(editor.manager.getView()).toBe(mounted);
        expect(editor.counts.ready).toBe(1);
      } finally {
        editor.close();
      }
    });
  }

  test("text typed after an interrupted swap survives the sync that finishes it", async () => {
    const editor = openHarness({ inRoom: false });
    try {
      editor.manager.syncExternalDocument();
      editor.show("Second");
      editor.hooks.onPluginOpen = failOnce(new TypeError("open"));
      expect(() => editor.manager.syncExternalDocument()).toThrow("open");
      const view = editor.manager.getView() ?? panic("Expected a view.");
      editor.manager.api.setSelection(1);
      typeText(view, "Y");
      editor.manager.syncExternalDocument();
      await editor.expectEditable("YSecond");
    } finally {
      editor.close();
    }
  });

  test("a failure that stays is met once per sync, and opens no second room", async () => {
    const editor = openHarness();
    try {
      editor.manager.syncExternalDocument();
      await settle();
      const attempts = editor.counts.attempts;
      let opens = 0;
      editor.show("Second");
      editor.hooks.onPluginOpen = () => {
        opens += 1;
        throw new TypeError("open");
      };
      for (let sync = 1; sync <= 3; sync += 1) {
        expect(() => editor.manager.syncExternalDocument()).toThrow("open");
        await settle();
        expect(opens).toBe(sync);
        expect(editor.counts.connections).toBe(1);
        expect(editor.manager.getView()?.editable).toBe(true);
      }
      expect(editor.counts.attempts).toBe(attempts + 1);
    } finally {
      editor.close();
    }
  });

  test("a host that syncs again while its room or plugin opens gets one room", async () => {
    const editor = openHarness();
    try {
      editor.manager.syncExternalDocument();
      await settle();
      const attempts = editor.counts.attempts;
      editor.show("Second");
      const resync = () => editor.manager.syncExternalDocument();
      editor.hooks.onPluginOpen = resync;
      editor.hooks.onConnect = resync;
      editor.manager.syncExternalDocument();
      expect(editor.counts.attempts).toBe(attempts + 1);
      await editor.expectEditable("Second");
    } finally {
      editor.close();
    }
  });
});
