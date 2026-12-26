import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import * as fc from "fast-check";
import { Plugin, PluginKey } from "prosemirror-state";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createDocx } from "../docx/createDocx";
import { ensureParaIds } from "../docx/ensureParaIds";
import { parseDocx } from "../docx/parser";
import type { ReadonlyDocument } from "../types/documentModel";
import { createEmptyDocument } from "../utils/createDocument";
import { NO_ANONYMIZATION_TERMS } from "./anonymizationHighlights";
import {
  createHiddenEditorManager,
  type HiddenEditorManager,
} from "./hiddenEditorManager";

type StyleDefinitions = NonNullable<ReadonlyDocument["package"]["styles"]>;

const buildDocWithText = async (text: string): Promise<ReadonlyDocument> => {
  const { docx } = await ensureParaIds(
    await createDocx(createEmptyDocument({ initialText: text })),
  );
  return parseDocx(docx.slice().buffer, {
    preloadFonts: false,
    detectVariables: false,
  });
};

type Step =
  | { type: "loadA" }
  | { type: "reloadSame" }
  | { type: "loadB" }
  | { type: "replaceThenKey"; char: string }
  | { type: "loadRefused" }
  | { type: "loadNull" }
  | { type: "toggleMode" }
  | { type: "changeAuthor" }
  | { type: "changeStyles" }
  | { type: "changePlugins" }
  | { type: "firstPaint"; stage: "previewPainted" | "firstPaint" }
  | { type: "layoutFailed" }
  | { type: "userEvent" }
  | { type: "userKey"; char: string }
  | { type: "destroy" };

const stepArb: fc.Arbitrary<Step> = fc.oneof(
  fc.constant<Step>({ type: "loadA" }),
  fc.constant<Step>({ type: "reloadSame" }),
  fc.constant<Step>({ type: "loadB" }),
  fc
    .constantFrom("x", "y")
    .map((char): Step => ({ type: "replaceThenKey", char })),
  fc.constant<Step>({ type: "loadRefused" }),
  fc.constant<Step>({ type: "loadNull" }),
  fc.constant<Step>({ type: "toggleMode" }),
  fc.constant<Step>({ type: "changeAuthor" }),
  fc.constant<Step>({ type: "changeStyles" }),
  fc.constant<Step>({ type: "changePlugins" }),
  fc
    .constantFrom<"previewPainted" | "firstPaint">(
      "previewPainted",
      "firstPaint",
    )
    .map((stage): Step => ({ type: "firstPaint", stage })),
  fc.constant<Step>({ type: "layoutFailed" }),
  fc.constant<Step>({ type: "userEvent" }),
  fc.constantFrom("x", "y").map((char): Step => ({ type: "userKey", char })),
  fc.constant<Step>({ type: "destroy" }),
);

describe("HiddenEditorManager deferred mount invariants (property)", () => {
  let releaseDom: ReturnType<typeof acquireHarnessDom>;
  let docA: ReadonlyDocument;
  let docB: ReadonlyDocument;
  let refusedDoc: ReadonlyDocument;

  beforeAll(async () => {
    releaseDom = acquireHarnessDom();
    docA = await buildDocWithText("Document Alpha");
    docB = await buildDocWithText("Document Beta");
    const baseRefused = createEmptyDocument({ initialText: "Dup paraId" });
    const firstRefusedBlock = baseRefused.package.document.content[0];
    if (!firstRefusedBlock) throw new Error("Expected initial paragraph.");
    refusedDoc = {
      ...baseRefused,
      package: {
        ...baseRefused.package,
        document: {
          ...baseRefused.package.document,
          content: [firstRefusedBlock, firstRefusedBlock],
        },
      },
    };
  });

  afterAll(() => {
    releaseDom();
  });

  test(
    "invariants hold across random sequences of load, reload, null, mode, author, styles, plugins, paint, failure, user event, and destroy",
    async () => {
      await fc.assert(
        fc.property(
          fc.array(stepArb, { minLength: 1, maxLength: 24 }),
          (steps) => {
            const host = document.createElement("div");
            document.body.append(host);

            // Track active capture listeners on the interaction container.
            let listenerCount = 0;
            const listeners = new Map<
              string,
              Set<EventListenerOrEventListenerObject>
            >();
            const interactionTarget = {
              addEventListener(
                type: string,
                listener: EventListenerOrEventListenerObject,
              ) {
                let set = listeners.get(type);
                if (!set) {
                  set = new Set();
                  listeners.set(type, set);
                }
                if (!set.has(listener)) {
                  set.add(listener);
                  listenerCount += 1;
                }
              },
              removeEventListener(
                type: string,
                listener: EventListenerOrEventListenerObject,
              ) {
                const set = listeners.get(type);
                if (set?.delete(listener)) {
                  listenerCount -= 1;
                }
              },
              dispatch(type: string) {
                const set = listeners.get(type);
                if (!set) return;
                for (const fn of [...set]) {
                  if (typeof fn === "function") {
                    fn(new Event(type));
                  } else {
                    fn.handleEvent(new Event(type));
                  }
                }
              },
            } as unknown as EventTarget & { dispatch: (type: string) => void };

            // Track active timers, animation frames, and MessageChannel mounts.
            let nextTimerId = 1;
            const activeTimers = new Map<number, () => void>();
            let nextRafId = 1;
            const activeRafs = new Map<number, FrameRequestCallback>();
            let activeChannels = 0;
            const OrigMessageChannel = globalThis.MessageChannel;
            class TrackedMessageChannel {
              closed = false;
              port1: {
                onmessage: ((ev: MessageEvent) => void) | null;
                close: () => void;
              };
              port2: { postMessage: () => void; close: () => void };
              constructor() {
                activeChannels += 1;
                const markClosed = () => {
                  if (!this.closed) {
                    this.closed = true;
                    activeChannels -= 1;
                  }
                };
                this.port1 = { onmessage: null, close: markClosed };
                this.port2 = {
                  postMessage: () => {
                    // Keep pending until cancelled or fired by destroy/user event.
                  },
                  close: markClosed,
                };
              }
            }
            globalThis.MessageChannel =
              TrackedMessageChannel as unknown as typeof MessageChannel;

            // Track visibilitychange listeners on the fake document.
            const visListeners = new Set<EventListenerOrEventListenerObject>();
            const targetDocument = {
              visibilityState: "visible" as DocumentVisibilityState,
              addEventListener(
                type: string,
                listener: EventListenerOrEventListenerObject,
              ) {
                if (type === "visibilitychange") visListeners.add(listener);
              },
              removeEventListener(
                type: string,
                listener: EventListenerOrEventListenerObject,
              ) {
                if (type === "visibilitychange") visListeners.delete(listener);
              },
            };

            let currentDoc: ReadonlyDocument | null = null;
            let currentDocLabel: "A" | "B" | "refused" | null = null;
            let docIdentity = "none";
            let mode: "editing" | "suggesting" = "editing";
            let author = "Alice";
            let stylesVariant: StyleDefinitions | null | undefined = undefined;
            let pluginsVariant: Plugin[] = [];
            let loadCounter = 0;
            let destroyed = false;
            let destroyedAfterMount = false;
            let refusalCount = 0;

            const extraPluginA = new Plugin({ key: new PluginKey("extra-a") });
            const extraPluginB = new Plugin({ key: new PluginKey("extra-b") });
            const altStyles: StyleDefinitions = { styles: [] };

            const manager: HiddenEditorManager = createHiddenEditorManager({
              getHost: () => host,
              getDocument: () => currentDoc,
              getStyles: () =>
                stylesVariant ?? currentDoc?.package.styles ?? null,
              getExtensionManager: () => undefined,
              getExternalPlugins: () => pluginsVariant,
              getAnonymizationTerms: () => NO_ANONYMIZATION_TERMS,
              getReadOnly: () => false,
              getDocumentIdentity: () => docIdentity,
              getDocumentContext: () => currentDoc,
              getEditingMode: () => mode,
              getSuggestionAuthor: () => author,
              onTransaction: () => {},
              onCanonicalCompositionLayout: () => {},
              getEmbeddedFontFamilyMap: () => undefined,
              onSelectionChange: () => {},
              onKeyDown: () => false,
              onReadOnlyEditAttempt: () => {},
              onEditorViewReady: () => {},
              onEditorViewDestroy: () => {},
              onRemoteSelectionsChange: () => {},
              onSessionRefusal: () => {
                refusalCount += 1;
              },
              deferView: () => true,
              getInteractionContainer: () => interactionTarget,
              afterFirstPaintOptions: {
                targetDocument,
                requestFrame: (cb) => {
                  const id = nextRafId++;
                  activeRafs.set(id, cb);
                  return id;
                },
                cancelFrame: (id) => {
                  activeRafs.delete(id);
                },
                setTimer: (cb) => {
                  const id = nextTimerId++;
                  activeTimers.set(id, cb);
                  return id as unknown as ReturnType<typeof setTimeout>;
                },
                clearTimer: (handle) => {
                  activeTimers.delete(handle as unknown as number);
                },
                fallbackMs: 100,
              },
            });

            const assertInvariants = (): void => {
              const view = manager.getView();
              const state = manager.readCurrentState();
              const canonDoc = manager.readCanonicalDocument();
              const hasScheduledMount =
                activeTimers.size > 0 ||
                activeRafs.size > 0 ||
                activeChannels > 0;

              if (
                destroyed ||
                currentDoc === null ||
                currentDocLabel === "refused"
              ) {
                expect(view).toBeNull();
                expect(state).toBeNull();
                if (!destroyedAfterMount || currentDoc === null) {
                  expect(canonDoc).toBeNull();
                }
                expect(activeTimers.size).toBe(0);
                expect(activeRafs.size).toBe(0);
                expect(activeChannels).toBe(0);
                expect(listenerCount).toBe(0);
                expect(visListeners.size).toBe(0);
                return;
              }

              // Document is loaded and not destroyed:
              // either the view exists, OR a mount + capture listeners are armed.
              if (view === null) {
                expect(hasScheduledMount).toBe(true);
                expect(listenerCount).toBeGreaterThan(0);
              }

              // Every reader answers for the current document (never the previous one).
              const expectedText =
                currentDocLabel === "A" ? "Document Alpha" : "Document Beta";
              expect(state).not.toBeNull();
              expect(state?.doc.textContent).toContain(expectedText);
              expect(canonDoc).not.toBeNull();
            };

            try {
              for (const step of steps) {
                switch (step.type) {
                  case "loadA": {
                    destroyed = false;
                    destroyedAfterMount = false;
                    loadCounter += 1;
                    currentDoc = docA;
                    currentDocLabel = "A";
                    docIdentity = `doc-a-${loadCounter}`;
                    manager.syncExternalDocument();
                    expect(manager.getView()).toBeNull();
                    break;
                  }
                  case "reloadSame": {
                    if (currentDoc !== null) {
                      const beforeRefusals = refusalCount;
                      const wasRefused =
                        currentDocLabel === "refused" && !destroyed;
                      destroyed = false;
                      destroyedAfterMount = false;
                      manager.syncExternalDocument();
                      if (wasRefused) {
                        // Same refused identity must not re-report.
                        expect(refusalCount).toBe(beforeRefusals);
                      }
                    }
                    break;
                  }
                  case "loadB": {
                    destroyed = false;
                    destroyedAfterMount = false;
                    loadCounter += 1;
                    currentDoc = docB;
                    currentDocLabel = "B";
                    docIdentity = `doc-b-${loadCounter}`;
                    manager.syncExternalDocument();
                    expect(manager.getView()).toBeNull();
                    break;
                  }
                  case "replaceThenKey": {
                    // A key between the commit of a replacement and the sync
                    // that prepares its session.
                    const replaced = manager.getView();
                    destroyed = false;
                    destroyedAfterMount = false;
                    loadCounter += 1;
                    currentDoc = docB;
                    currentDocLabel = "B";
                    docIdentity = `doc-b-${loadCounter}`;
                    manager.retireReplacedView();
                    expect(manager.getView()).toBeNull();
                    interactionTarget.dispatch("keydown");
                    const mounted = manager.getView();
                    if (replaced !== null) expect(mounted).not.toBeNull();
                    if (mounted) {
                      mounted.dom.dispatchEvent(
                        new InputEvent("beforeinput", {
                          inputType: "insertText",
                          data: step.char,
                          cancelable: true,
                          bubbles: true,
                        }),
                      );
                      expect(mounted.state.doc.textContent).toBe(
                        `${step.char}Document Beta`,
                      );
                    }
                    manager.syncExternalDocument();
                    expect(manager.getView()).toBe(mounted);
                    break;
                  }
                  case "loadRefused": {
                    destroyed = false;
                    destroyedAfterMount = false;
                    loadCounter += 1;
                    currentDoc = refusedDoc;
                    currentDocLabel = "refused";
                    docIdentity = `doc-refused-${loadCounter}`;
                    const before = refusalCount;
                    manager.syncExternalDocument();
                    expect(refusalCount).toBe(before + 1);
                    // Second sync with same identity must not report again.
                    manager.syncExternalDocument();
                    expect(refusalCount).toBe(before + 1);
                    break;
                  }
                  case "loadNull": {
                    destroyedAfterMount = false;
                    currentDoc = null;
                    currentDocLabel = null;
                    docIdentity = "none";
                    manager.syncExternalDocument();
                    break;
                  }
                  case "toggleMode": {
                    const prevState = manager.getView()
                      ? null
                      : manager.readCurrentState();
                    mode = mode === "editing" ? "suggesting" : "editing";
                    if (!destroyed) {
                      manager.syncExternalDocument();
                      // Mode change must NOT invalidate a prepared session.
                      if (
                        prevState !== null &&
                        currentDoc !== null &&
                        currentDocLabel !== "refused" &&
                        !manager.getView()
                      ) {
                        expect(manager.readCurrentState()).toBe(prevState);
                      }
                    }
                    break;
                  }
                  case "changeAuthor": {
                    const prevState = manager.getView()
                      ? null
                      : manager.readCurrentState();
                    author = author === "Alice" ? "Bob" : "Alice";
                    if (!destroyed) {
                      manager.syncExternalDocument();
                      // Author change must NOT invalidate a prepared session.
                      if (
                        prevState !== null &&
                        currentDoc !== null &&
                        currentDocLabel !== "refused" &&
                        !manager.getView()
                      ) {
                        expect(manager.readCurrentState()).toBe(prevState);
                      }
                    }
                    break;
                  }
                  case "changeStyles": {
                    stylesVariant =
                      stylesVariant === altStyles ? undefined : altStyles;
                    if (!destroyed) {
                      manager.syncExternalDocument();
                    }
                    break;
                  }
                  case "changePlugins": {
                    pluginsVariant =
                      pluginsVariant.length === 1 &&
                      pluginsVariant[0] === extraPluginA
                        ? [extraPluginB]
                        : [extraPluginA];
                    if (!destroyed) {
                      manager.syncExternalDocument();
                    }
                    break;
                  }
                  case "firstPaint": {
                    if (!destroyed && currentDoc !== null) {
                      manager.notifyFirstPaint(step.stage);
                    }
                    break;
                  }
                  case "layoutFailed": {
                    if (!destroyed && currentDoc !== null) {
                      manager.notifyLayoutFailed();
                    }
                    break;
                  }
                  case "userEvent": {
                    interactionTarget.dispatch("pointerdown");
                    break;
                  }
                  case "userKey": {
                    const hadDoc =
                      !destroyed &&
                      currentDoc !== null &&
                      currentDocLabel !== "refused";
                    const beforeText =
                      manager.readCurrentState()?.doc.textContent;
                    interactionTarget.dispatch("keydown");
                    const mounted = manager.getView();
                    if (hadDoc && mounted) {
                      manager.api.setSelection(1);
                      mounted.dom.dispatchEvent(
                        new InputEvent("beforeinput", {
                          inputType: "insertText",
                          data: step.char,
                          cancelable: true,
                          bubbles: true,
                        }),
                      );
                      if (beforeText !== undefined) {
                        expect(mounted.state.doc.textContent).toContain(
                          step.char,
                        );
                      }
                    }
                    break;
                  }
                  case "destroy": {
                    destroyedAfterMount = manager.getView() !== null;
                    destroyed = true;
                    manager.destroyView();
                    break;
                  }
                }
                assertInvariants();
              }

              // Final destroy must always leave zero timers and zero listeners.
              destroyedAfterMount =
                destroyedAfterMount || manager.getView() !== null;
              destroyed = true;
              manager.destroyView();
              assertInvariants();
            } finally {
              manager.destroyView();
              globalThis.MessageChannel = OrigMessageChannel;
              host.remove();
            }
          },
        ),
        propertyConfig({ numRuns: 60 }),
      );
    },
    propertyTestTimeout(30_000),
  );
});
