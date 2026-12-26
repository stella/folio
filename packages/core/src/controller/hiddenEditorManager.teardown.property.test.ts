import { panic } from "better-result";
import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import fc from "fast-check";
import { Plugin } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Document } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import type { CanonicalRoomCollaboration } from "./canonicalRoomEditor";
import { createCanonicalMemoryRoom } from "./canonicalRoomTransport";
import { createHiddenEditorManager } from "./hiddenEditorManager";

/** Every place outside the manager that its lifecycle calls into. */
const FAULT_SITES = [
  "pluginOpen",
  "pluginUpdate",
  "pluginDestroy",
  "viewDestroyCallback",
  "viewReadyCallback",
  "selectionCallback",
  "remoteSelectionsCallback",
  "roomConnect",
  "roomClose",
] as const;
type FaultSite = (typeof FAULT_SITES)[number];

const ACTIONS = [
  "ensureView",
  "prepareSession",
  "syncExternalDocument",
  "retireReplacedView",
  "destroyView",
  "replaceDocument",
  "openDocument",
  "closeDocument",
  "fireTimers",
  "focus",
  "compose",
] as const;
type Action = (typeof ACTIONS)[number];

type Step = {
  action: Action;
  /** Each throws once, when it is next reached. */
  faults: readonly FaultSite[];
  /** Each syncs once, when it is next reached, before it may throw. */
  resyncs: readonly FaultSite[];
};

type Scenario = {
  hosting: "eager" | "deferred" | "room";
  /** What the host opens once nothing throws any longer. */
  finish: "nextDocument" | "sameDocument";
  steps: readonly Step[];
};

const scenarioArb: fc.Arbitrary<Scenario> = fc.record({
  hosting: fc.constantFrom("eager", "deferred", "room"),
  finish: fc.constantFrom("nextDocument", "sameDocument"),
  steps: fc.array(
    fc.record({
      action: fc.constantFrom(...ACTIONS),
      faults: fc.uniqueArray(fc.constantFrom(...FAULT_SITES), { maxLength: 2 }),
      resyncs: fc.uniqueArray(fc.constantFrom(...FAULT_SITES), {
        maxLength: 2,
      }),
    }),
    { minLength: 1, maxLength: 14 },
  ),
});

const loadDocument = (text: string): Document => {
  const document = createEmptyDocument({ initialText: text });
  const paragraph = document.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") panic("Expected an initial paragraph.");
  paragraph.paraId = "11111111";
  return document;
};

const type = (view: EditorView, data: string): void => {
  view.dom.dispatchEvent(
    new InputEvent("beforeinput", {
      inputType: "insertText",
      data,
      cancelable: true,
      bubbles: true,
    }),
  );
};

const settle = async (): Promise<void> => {
  for (let round = 0; round < 15; round += 1) {
    await new Promise<void>((resolve) => setImmediate(resolve));
  }
};

const openHarness = (hosting: Scenario["hosting"]) => {
  const host = document.createElement("div");
  document.body.append(host);

  const armed = new Set<FaultSite>();
  let fired: Error[] = [];
  const resyncing = new Set<FaultSite>();
  const reach = (site: FaultSite): void => {
    if (resyncing.delete(site)) manager.syncExternalDocument();
    if (!armed.delete(site)) return;
    const fault = new TypeError(site);
    fired.push(fault);
    throw fault;
  };

  let faultyPluginViews = 0;
  const views = new Set<EditorView>();
  const faulty = new Plugin({
    view: (view) => {
      views.add(view);
      reach("pluginOpen");
      faultyPluginViews += 1;
      return {
        update: () => reach("pluginUpdate"),
        destroy: () => {
          faultyPluginViews -= 1;
          reach("pluginDestroy");
        },
      };
    },
  });
  // Closes after `faulty`, so a throw there must not leave it open.
  let openPluginViews = 0;
  const counting = new Plugin({
    view: () => {
      openPluginViews += 1;
      return {
        destroy: () => {
          openPluginViews -= 1;
        },
      };
    },
  });

  let connections = 0;
  const joinRoom = (
    loaded: Document,
    snapshot: string,
  ): CanonicalRoomCollaboration => {
    const room = createCanonicalMemoryRoom({ document: loaded, snapshot });
    return {
      snapshot,
      actor: "local",
      connect: () => {
        reach("roomConnect");
        const connection = room.connect();
        connections += 1;
        return Object.assign(connection, {
          close: () => {
            connections -= 1;
            connection.disconnect();
            reach("roomClose");
          },
        });
      },
    };
  };

  let loads = 0;
  const load = () => {
    loads += 1;
    const text = `Document ${String(loads)}`;
    const loaded = loadDocument(text);
    const identity = `load-${String(loads)}`;
    return {
      text,
      document: loaded,
      identity,
      room: hosting === "room" ? joinRoom(loaded, identity) : undefined,
    };
  };
  let shown: ReturnType<typeof load> | undefined = load();

  let nextTimer = 1;
  const timers = new Map<number, () => void>();
  const manager = createHiddenEditorManager({
    getHost: () => host,
    getDocument: () => shown?.document ?? null,
    getStyles: () => null,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [counting, faulty],
    getCanonicalRoom: () => shown?.room,
    getReadOnly: () => false,
    getDocumentIdentity: () => shown?.identity ?? "none",
    getDocumentContext: () => shown?.document ?? null,
    onTransaction: () => {},
    onCanonicalCompositionLayout: () => {},
    getEmbeddedFontFamilyMap: () => undefined,
    onSelectionChange: () => reach("selectionCallback"),
    onSessionRefusal: () => {},
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => {},
    onEditorViewReady: () => reach("viewReadyCallback"),
    onEditorViewDestroy: () => reach("viewDestroyCallback"),
    onRemoteSelectionsChange: () => reach("remoteSelectionsCallback"),
    deferView: () => hosting === "deferred",
    getInteractionContainer: () => host,
    afterFirstPaintOptions: {
      setTimer: (callback) => {
        const id = nextTimer;
        nextTimer += 1;
        timers.set(id, callback);
        // SAFETY: the manager only hands the handle back to `clearTimer`.
        return id as unknown as ReturnType<typeof setTimeout>;
      },
      clearTimer: (timer) => {
        timers.delete(Number(timer));
      },
    },
  });

  const run = (action: Action): void => {
    switch (action) {
      case "ensureView":
      case "prepareSession":
      case "syncExternalDocument":
      case "retireReplacedView":
      case "destroyView":
        manager[action]();
        return;
      case "replaceDocument":
        shown = load();
        return;
      case "openDocument":
        shown = load();
        manager.syncExternalDocument();
        return;
      case "closeDocument":
        shown = undefined;
        return;
      case "fireTimers": {
        const due = [...timers.values()];
        timers.clear();
        for (const callback of due) callback();
        return;
      }
      case "focus":
        manager.getView()?.focus();
        return;
      case "compose": {
        const view = manager.getView();
        if (view === null || !view.editable) return;
        view.dom.dispatchEvent(
          new CompositionEvent("compositionstart", { bubbles: true }),
        );
        view.dispatch(
          view.state.tr
            .insertText("\u3042", view.state.selection.from)
            .setMeta("composition", 1),
        );
        return;
      }
      default:
        action satisfies never;
    }
  };

  return {
    host,
    manager,
    openViews: () => [...views].filter((view) => !view.isDestroyed),
    openPluginViews: () => openPluginViews,
    faultyPluginViews: () => faultyPluginViews,
    connections: () => connections,
    /** Run one step; what it throws is the first fault it reached. */
    step: ({ action, faults, resyncs }: Step): void => {
      fired = [];
      for (const site of faults) armed.add(site);
      for (const site of resyncs) resyncing.add(site);
      let thrown: unknown;
      try {
        run(action);
      } catch (error) {
        thrown = error;
      }
      expect(thrown).toBe(fired.at(0));
    },
    disarm: () => {
      armed.clear();
      resyncing.clear();
    },
    /** The text of the document `finish` leaves the host showing. */
    finish: (finish: Scenario["finish"]): string => {
      if (finish === "nextDocument" || shown === undefined) shown = load();
      return shown.text;
    },
  };
};

const exercise = async ({
  hosting,
  finish,
  steps,
}: Scenario): Promise<void> => {
  const editor = openHarness(hosting);
  const { host, manager } = editor;
  const expectOneView = (): void => {
    const view = manager.getView();
    expect(editor.openViews()).toEqual(view === null ? [] : [view]);
    expect(host.childElementCount).toBe(view === null ? 0 : 1);
    expect(editor.openPluginViews()).toBe(view === null ? 0 : 1);
    expect(editor.connections()).toBeLessThanOrEqual(1);
  };
  try {
    for (const step of steps) {
      editor.step(step);
      expectOneView();
    }

    editor.disarm();
    const text = editor.finish(finish);
    manager.syncExternalDocument();
    manager.ensureView();
    await settle();
    expectOneView();
    const view = manager.getView() ?? panic("Expected the last view.");
    // A composition still open on the same document shows its own text too.
    expect(view.state.doc.textContent.replaceAll("\u3042", "")).toBe(text);
    expect(view.editable).toBe(true);
    expect(editor.faultyPluginViews()).toBe(1);
    expect(editor.connections()).toBe(hosting === "room" ? 1 : 0);
    if (!manager.isCanonicalComposing()) {
      manager.api.setSelection(1);
      type(view, "Z");
      expect(view.state.doc.textContent).toBe(`Z${text}`);
    }

    manager.destroyView();
    expect(manager.getView()).toBeNull();
    expectOneView();
    expect(editor.connections()).toBe(0);
  } finally {
    editor.disarm();
    manager.destroyView();
    host.remove();
  }
};

describe("hiddenEditorManager teardown", () => {
  let releaseDom: (() => void) | undefined;

  beforeAll(() => {
    releaseDom = acquireHarnessDom();
  });

  afterAll(() => {
    releaseDom?.();
  });

  test(
    "whatever throws on the way, one view at most is open and the document shown next is whole",
    async () => {
      await assertProperty(fc.asyncProperty(scenarioArb, exercise), {
        id: "whatever throws on the way, one view at most is open and the document shown next is whole",
        numRuns: 150,
      });
    },
    propertyTestTimeout(30_000),
  );
});
