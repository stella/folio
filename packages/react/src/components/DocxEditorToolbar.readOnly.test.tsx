import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import {
  act,
  createRef,
  type ReactNode,
  type Ref,
  useCallback,
  useImperativeHandle,
  useMemo,
  useState,
} from "react";
import { createRoot, type Root } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, afterEach, beforeAll, expect, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import {
  type EditorReadOnlyReason,
  READ_ONLY_REASON_MESSAGE_KEY,
} from "@stll/folio-core/managers/EditorModeManager";

import { itemAt } from "../../../../test/itemAt";
import { loadDefaultPrimitives } from "../ui/lazy-defaults";
import { DocxEditorToolbar } from "./DocxEditorToolbar";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
// The toolbar mounts here without the editor, which loads its default
// selects and popovers alongside it.
beforeAll(() => loadDefaultPrimitives());
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

const MESSAGES = getFolioMessages("en");

// Every reason the core contract knows (its key map is total over the union).
const isReason = (value: string): value is EditorReadOnlyReason =>
  Object.hasOwn(READ_ONLY_REASON_MESSAGE_KEY, value);
const REASONS = Object.keys(READ_ONLY_REASON_MESSAGE_KEY).filter(isReason);

const catalogText = (key: string): string => {
  let node: unknown = MESSAGES.folio;
  for (const segment of key.split(".")) {
    node =
      typeof node === "object" && node !== null
        ? Reflect.get(node, segment)
        : undefined;
  }
  return typeof node === "string" && node !== ""
    ? node
    : panic(`Missing English catalog text for folio.${key}`);
};
const REASON_DESCRIPTION = new Map(
  REASONS.map((reason) => [
    reason,
    catalogText(READ_ONLY_REASON_MESSAGE_KEY[reason]),
  ]),
);

test("each read-only reason has its own description", () => {
  expect(new Set(REASON_DESCRIPTION.values()).size).toBe(REASONS.length);
});

// Longer than the hint waits for the pointer to reach it after leaving.
const HINT_GRACE_MS = 200;

// The format painter arms its one-shot paint after the double-click window.
const FORMAT_PAINTER_ARM_MS = 350;

type Recorder = {
  /** Every document-changing toolbar callback that fired, by name. */
  actions: string[];
  editAttempts: number;
  refocuses: number;
  noteEditAttempt: () => void;
  noteRefocus: () => void;
};

const newRecorder = (): Recorder => {
  const recorder: Recorder = {
    actions: [],
    editAttempts: 0,
    refocuses: 0,
    noteEditAttempt: () => {
      recorder.editAttempts += 1;
    },
    noteRefocus: () => {
      recorder.refocuses += 1;
    },
  };
  return recorder;
};

const mounted: { root: Root; container: HTMLElement }[] = [];
afterEach(async () => {
  for (const { root, container } of mounted.splice(0)) {
    await act(async () => root.unmount());
    container.remove();
  }
});

const POPUP_SELECTOR = '[role="listbox"], [role="dialog"], [role="menu"]';

// The two places a tool can stand: the bar, and the "…" popup.
const PLACES = ["bar", "popup"] as const;
type Place = (typeof PLACES)[number];

// Every control the read-only toolbar renders that is not an edit control, by
// accessible name (or test id, or text when unnamed): viewing, navigation and
// panel controls stay usable. The rendered set must equal this list exactly,
// so a new toolbar control has to be gated or listed here.
const NON_EDIT_CONTROLS = {
  bar: ["More formatting"],
  popup: [
    "Shown markup", // review display mode: how changes render
    "Comments", // comments panel
    "Document outline", // outline panel
    "Ruler",
    "100%", // zoom
  ],
} as const satisfies Record<Place, readonly string[]>;

// Outdent needs an indent to act on, the size steps a size; accept/reject need
// an active change.
const CURRENT_FORMATTING = { indentLeft: 720, color: "c00000", fontSize: 24 };
const ACTIVE_TRACKED_CHANGE = {
  type: "insertion",
  author: "Reviewer",
  date: null,
  heldByLock: { accept: false, reject: false },
} as const;
// A content control's lock holds this change.
const HELD_CHANGE = {
  ...ACTIVE_TRACKED_CHANGE,
  heldByLock: { accept: true, reject: true },
} as const;
const DISPLAY_MODE_ITEMS = [
  { value: "all-markup", label: "All Markup" },
] as const;
const NO_AUTHORS: readonly string[] = [];
const NO_VISIBLE_AUTHORS: ReadonlySet<string> = new Set();

type HostProps = {
  initialReason: EditorReadOnlyReason | null;
  /** The host unlocks editing on the first refused edit, as a viewer would. */
  unlockOnAttempt: boolean;
  enableShortcuts: boolean;
  canUndo: boolean;
  /** Host content rendered inside the bar, as a host's own fields would be. */
  hostContent: ReactNode;
  activeTrackedChange: typeof ACTIVE_TRACKED_CHANGE | typeof HELD_CHANGE;
  /** False where the host turned tracking and its views off. */
  showReviewControls: boolean;
  recorder: Recorder;
  ref: Ref<HostHandle>;
};

type HostHandle = { setReason: (next: EditorReadOnlyReason | null) => void };

function Host({
  initialReason,
  unlockOnAttempt,
  enableShortcuts,
  canUndo,
  hostContent,
  activeTrackedChange,
  showReviewControls,
  recorder,
  ref,
}: HostProps) {
  const [reason, setReason] = useState(initialReason);
  useImperativeHandle(ref, () => ({ setReason }), []);
  const onEditAttempt = useCallback(() => {
    recorder.noteEditAttempt();
    if (unlockOnAttempt) setReason(null);
  }, [recorder, unlockOnAttempt]);
  const readOnly = useMemo(
    () => (reason === null ? null : { reason, onEditAttempt }),
    [onEditAttempt, reason],
  );
  const record = (name: string) => () => {
    recorder.actions.push(name);
  };
  return (
    <DocxEditorToolbar
      readOnly={readOnly}
      enableShortcuts={enableShortcuts}
      currentFormatting={CURRENT_FORMATTING}
      onFormat={record("format")}
      onUndo={record("undo")}
      onRedo={record("redo")}
      canUndo={canUndo}
      canRedo
      onFormatPainter={record("formatPainter")}
      onInsertImage={record("insertImage")}
      onInsertTable={record("insertTable")}
      onInsertPageBreak={record("insertPageBreak")}
      onInsertTOC={record("insertTOC")}
      onInsertSymbol={record("insertSymbol")}
      onRefocusEditor={recorder.noteRefocus}
      zoom={1}
      onZoomChange={record("zoom")}
      onToggleRuler={record("ruler")}
      showReviewControls={showReviewControls}
      hasTrackedChanges={false}
      trackChangesOn={false}
      toggleTrackChanges={record("toggleTrackChanges")}
      displayMode="all-markup"
      displayModeItems={DISPLAY_MODE_ITEMS}
      handleDisplayModeChange={record("displayMode")}
      commentsCount={0}
      showCommentsSidebar={false}
      commentVisibilityLabel="Comments"
      allCommentAuthorsVisible
      handleAllCommentAuthorsCheckedChange={record("commentAuthors")}
      hideAllCommentAuthors={record("hideCommentAuthors")}
      commentAuthors={NO_AUTHORS}
      visibleCommentAuthorSet={NO_VISIBLE_AUTHORS}
      setCommentAuthorVisible={record("commentAuthor")}
      activeTrackedChange={activeTrackedChange}
      isInMainText
      handleAcceptActiveChange={record("accept")}
      handleRejectActiveChange={record("reject")}
      handlePreviousChange={record("previousChange")}
      handleNextChange={record("nextChange")}
      outlineToggle="closed"
      onToggleOutline={record("outline")}
      commentsShown={false}
      commentCount={0}
      onToggleComments={record("comments")}
    >
      {hostContent}
    </DocxEditorToolbar>
  );
}

type RenderOptions = Partial<
  Omit<HostProps, "initialReason" | "recorder" | "ref">
>;

const renderToolbar = async (
  reason: EditorReadOnlyReason | null,
  {
    unlockOnAttempt = false,
    enableShortcuts = false,
    canUndo = true,
    hostContent = null,
    activeTrackedChange = ACTIVE_TRACKED_CHANGE,
    showReviewControls = true,
  }: RenderOptions = {},
): Promise<{
  toolbar: HTMLElement;
  recorder: Recorder;
  setReason: (next: EditorReadOnlyReason | null) => Promise<void>;
}> => {
  const recorder = newRecorder();
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  mounted.push({ root, container });
  const handle = createRef<HostHandle>();
  await act(async () =>
    root.render(
      <IntlProvider locale="en" timeZone="UTC" messages={MESSAGES}>
        <Host
          ref={handle}
          initialReason={reason}
          unlockOnAttempt={unlockOnAttempt}
          enableShortcuts={enableShortcuts}
          canUndo={canUndo}
          hostContent={hostContent}
          activeTrackedChange={activeTrackedChange}
          showReviewControls={showReviewControls}
          recorder={recorder}
        />
      </IntlProvider>,
    ),
  );
  const toolbar =
    container.querySelector<HTMLElement>('[role="toolbar"]') ??
    panic("Expected the toolbar to mount");
  const setReason = (next: EditorReadOnlyReason | null) =>
    act(async () => {
      (handle.current ?? panic("Expected the host handle")).setReason(next);
    });
  return { toolbar, recorder, setReason };
};

const gatedControls = (toolbar: HTMLElement): HTMLElement[] => [
  ...toolbar.querySelectorAll<HTMLElement>('[aria-disabled="true"]'),
];

/** Every focusable control the toolbar renders. */
const allControls = (toolbar: HTMLElement): HTMLElement[] => [
  ...toolbar.querySelectorAll<HTMLElement>('button, [role="combobox"]'),
];

const controlName = (control: HTMLElement): string =>
  control.getAttribute("aria-label") ??
  control.getAttribute("data-testid") ??
  (control.textContent?.trim() || null) ??
  panic(`Expected a named control: ${control.outerHTML}`);

/** The name assistive technology reads: `aria-labelledby` wins. */
const accessibleName = (control: HTMLElement): string => {
  const labelledBy = control.getAttribute("aria-labelledby");
  if (labelledBy === null) return controlName(control);
  return labelledBy
    .split(" ")
    .map((id) => document.getElementById(id)?.textContent?.trim() ?? "")
    .join(" ");
};

/** The text of the elements `aria-describedby` names, as assistive technology reads it. */
const accessibleDescription = (control: HTMLElement): string =>
  (control.getAttribute("aria-describedby") ?? "")
    .split(" ")
    .filter((id) => id !== "")
    .map((id) => document.getElementById(id)?.textContent?.trim() ?? "")
    .join(" ");

/** The hint whose reason describes `control`, wherever it is portaled. */
const reasonHint = (control: HTMLElement): HTMLElement => {
  const hint = (control.getAttribute("aria-describedby") ?? "")
    .split(" ")
    .map((id) => document.getElementById(id)?.closest(".folio-control-reason"))
    .find((element) => element instanceof HTMLElement);
  return hint instanceof HTMLElement
    ? hint
    : panic(`Expected a reason hint for ${controlName(control)}`);
};

/** The control with the same accessible name or test id. */
const findTwin = (toolbar: HTMLElement, control: HTMLElement): HTMLElement => {
  const names = [
    control.getAttribute("aria-label"),
    control.getAttribute("data-testid"),
  ].filter((name) => name !== null);
  const matches = allControls(toolbar).filter((element) =>
    names.some(
      (name) =>
        element.getAttribute("aria-label") === name ||
        element.getAttribute("data-testid") === name,
    ),
  );
  expect(matches.map(controlName)).toEqual([controlName(control)]);
  return matches[0] ?? panic("Expected one twin");
};

const pointer = (type: string) =>
  new PointerEvent(type, { bubbles: true, button: 0, pointerType: "mouse" });
const mouse = (type: string, detail = 1) =>
  new MouseEvent(type, { bubbles: true, cancelable: true, button: 0, detail });

const activate = async (control: HTMLElement) => {
  await act(async () => {
    control.dispatchEvent(pointer("pointerdown"));
    control.dispatchEvent(mouse("mousedown"));
    control.dispatchEvent(pointer("pointerup"));
    control.dispatchEvent(mouse("mouseup"));
    control.dispatchEvent(mouse("click"));
  });
};

const wait = (ms: number) =>
  act(() => new Promise((resolve) => setTimeout(resolve, ms)));

/** The element that holds the tools of `place`, opened when it is the popup. */
const openPlace = async (
  toolbar: HTMLElement,
  place: Place,
): Promise<HTMLElement> => {
  if (place === "bar") return toolbar;
  const more =
    toolbar.querySelector<HTMLElement>('[data-testid="toolbar-more"]') ??
    panic("Expected the button of the popup");
  if (more.getAttribute("aria-expanded") !== "true") await activate(more);
  await wait(20);
  // The popup focuses its first tool, whose hint then shows.
  await act(async () => {
    if (document.activeElement instanceof HTMLElement)
      document.activeElement.blur();
  });
  const popups = [
    ...document.querySelectorAll<HTMLElement>(
      '[role="dialog"] [data-folio-toolbar]',
    ),
  ];
  expect(popups).toHaveLength(1);
  return itemAt(popups, 0);
};

/** Closes the "…" popup, so the next toolbar opens its own alone. */
const closePopup = async () => {
  await act(async () => {
    document.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
    );
  });
  await wait(20);
};

const openPopups = (): number =>
  document.querySelectorAll(POPUP_SELECTOR).length;

const opensOwnPopup = (control: HTMLElement): boolean =>
  control.getAttribute("aria-expanded") === "true";

test.each(
  REASONS.flatMap((reason) => PLACES.map((place) => [reason, place] as const)),
)(
  "while read-only (%s), every edit control of the %s stays reachable and reports the attempt",
  async (reason, place) => {
    const description =
      REASON_DESCRIPTION.get(reason) ?? panic(`No description for ${reason}`);
    const { toolbar: bar, recorder } = await renderToolbar(reason);
    const toolbar = await openPlace(bar, place);
    const popupsBefore = openPopups();
    const gated = gatedControls(toolbar);

    expect(gated.map(controlName)).toEqual(
      expect.arrayContaining(
        place === "bar" ? ["Undo", "Bold"] : ["Format Painter", "Next Change"],
      ),
    );
    // Every control is either gated or a known non-edit control, so a new
    // edit control that skips the gate fails here.
    const ungated = allControls(toolbar)
      .filter((control) => !gated.includes(control))
      .map(controlName);
    expect(ungated.toSorted()).toEqual(NON_EDIT_CONTROLS[place].toSorted());

    for (const control of gated) {
      const name = controlName(control);
      // Keyboard activation (Enter, Space) of a native button is its click.
      expect({ name, tag: control.tagName }).toEqual({ name, tag: "BUTTON" });
      expect({ name, disabled: control.hasAttribute("disabled") }).toEqual({
        name,
        disabled: false,
      });
      // The reason is the accessible description and a hint, never a title.
      expect({
        name,
        title: control.getAttribute("title"),
        description: accessibleDescription(control),
        hintShown: reasonHint(control).hidden === false,
      }).toEqual({ name, title: null, description, hintShown: false });
      // A stand-in is not a toggle, and its name carries its current value.
      const accessible = accessibleName(control);
      expect({ name, accessible: accessible === description }).toEqual({
        name,
        accessible: false,
      });

      await act(async () => control.focus());
      expect({
        name,
        focused: document.activeElement === control,
        hintShown: reasonHint(control).hidden === false,
      }).toEqual({ name, focused: true, hintShown: true });

      recorder.editAttempts = 0;
      recorder.refocuses = 0;
      await activate(control);
      // A double-click's second click is the same press.
      await act(async () => {
        control.dispatchEvent(mouse("click", 2));
      });
      await wait(20);
      expect({
        name,
        editAttempts: recorder.editAttempts,
        actions: recorder.actions,
        refocuses: recorder.refocuses,
        popupOpened: opensOwnPopup(control) || openPopups() !== popupsBefore,
      }).toEqual({
        name,
        editAttempts: 1,
        actions: [],
        refocuses: 0,
        popupOpened: false,
      });
    }

    // Nothing deferred (the format painter's arm) fires later either.
    await wait(FORMAT_PAINTER_ARM_MS);
    expect(recorder.actions).toEqual([]);
  },
);

test("read-only picker stand-ins name their current value and are not toggles", async () => {
  const { toolbar } = await renderToolbar("viewing-mode");
  const font =
    gatedControls(toolbar).find(
      (control) => control.getAttribute("aria-label") === "Select font",
    ) ?? panic("Expected the font stand-in");
  expect(accessibleName(font)).toBe("Select font Arial");
  expect(font.hasAttribute("aria-pressed")).toBe(false);
  const alignment =
    gatedControls(toolbar).find(
      (control) => control.getAttribute("data-testid") === "toolbar-alignment",
    ) ?? panic("Expected the alignment stand-in");
  expect(accessibleName(alignment)).toBe("Alignment Align Left");
  const fontColor =
    gatedControls(toolbar).find(
      (control) => control.getAttribute("aria-label") === "Font color",
    ) ?? panic("Expected the font color stand-in");
  expect(accessibleName(fontColor)).toBe("Font color #C00000");
  const bold =
    gatedControls(toolbar).find(
      (control) => control.getAttribute("aria-label") === "Bold",
    ) ?? panic("Expected Bold");
  expect(bold.getAttribute("aria-pressed")).toBe("false");
  // The hint keeps the control's own name and shortcut above the reason.
  expect(reasonHint(bold).textContent).toBe(
    `Bold (Ctrl+B)${REASON_DESCRIPTION.get("viewing-mode")}`,
  );
});

test("a gated control explains itself on hover, focus and touch, stays focusable, and does not toggle", async () => {
  const description =
    REASON_DESCRIPTION.get("viewing-mode") ??
    panic("Expected the viewing reason");
  const { toolbar, recorder } = await renderToolbar("viewing-mode");
  const toggle =
    gatedControls(toolbar).find(
      (control) => control.getAttribute("aria-label") === "Bold",
    ) ?? panic("Expected Bold");
  const hint = reasonHint(toggle);

  expect({
    disabled: toggle.hasAttribute("disabled"),
    title: toggle.getAttribute("title"),
    description: accessibleDescription(toggle),
    hidden: hint.hidden,
  }).toEqual({ disabled: false, title: null, description, hidden: true });

  // Hover shows the hint. Leaving gives the pointer time to reach the hint,
  // which keeps it up (WCAG 1.4.13); leaving the hint hides it.
  const mousePointer = (type: string) =>
    new PointerEvent(type, { pointerType: "mouse" });
  await act(async () => toggle.dispatchEvent(mousePointer("pointerenter")));
  expect(hint.hidden).toBe(false);
  await act(async () => toggle.dispatchEvent(mousePointer("pointerleave")));
  await act(async () => hint.dispatchEvent(mousePointer("pointerenter")));
  await wait(HINT_GRACE_MS);
  expect(hint.hidden).toBe(false);
  await act(async () => hint.dispatchEvent(mousePointer("pointerleave")));
  await wait(HINT_GRACE_MS);
  expect(hint.hidden).toBe(true);

  // Focus shows it too, Escape dismisses it, and focus stays on the toggle.
  await act(async () => toggle.focus());
  expect({
    focused: document.activeElement === toggle,
    hidden: hint.hidden,
  }).toEqual({ focused: true, hidden: false });
  await act(async () => {
    document.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
    );
  });
  expect(hint.hidden).toBe(true);
  await act(async () => toggle.blur());

  // A touch press has no hover: it shows the hint and still reports.
  await act(async () => {
    toggle.dispatchEvent(
      new PointerEvent("pointerdown", { pointerType: "touch", bubbles: true }),
    );
    toggle.dispatchEvent(mouse("click"));
  });
  expect({ hidden: hint.hidden, editAttempts: recorder.editAttempts }).toEqual({
    hidden: false,
    editAttempts: 1,
  });
  // The next press elsewhere hides it.
  await act(async () => {
    document.body.dispatchEvent(
      new PointerEvent("pointerdown", { pointerType: "touch", bubbles: true }),
    );
  });
  expect(hint.hidden).toBe(true);
  recorder.editAttempts = 0;

  // The hint is portaled, but React events bubble through portals: a press
  // on the hint must not reach the toggle.
  await act(async () => {
    toggle.dispatchEvent(mousePointer("pointerenter"));
    for (const type of ["pointerdown", "mousedown", "click"]) {
      hint.dispatchEvent(
        new MouseEvent(type, { bubbles: true, cancelable: true }),
      );
    }
  });
  expect({ hidden: hint.hidden, editAttempts: recorder.editAttempts }).toEqual({
    hidden: false,
    editAttempts: 0,
  });
  await act(async () => toggle.dispatchEvent(mousePointer("pointerleave")));
  await wait(HINT_GRACE_MS);

  await activate(toggle);
  expect({
    editAttempts: recorder.editAttempts,
    actions: recorder.actions,
  }).toEqual({ editAttempts: 1, actions: [] });
});

test("accept and reject of a change a lock holds explain why and do nothing", async () => {
  const { toolbar: bar, recorder } = await renderToolbar(null, {
    activeTrackedChange: HELD_CHANGE,
  });
  const toolbar = await openPlace(bar, "popup");
  const held = catalogText("trackedChanges.heldByLock");
  for (const name of ["Accept Change", "Reject Change"]) {
    const control =
      toolbar.querySelector<HTMLElement>(`[aria-label="${name}"]`) ??
      panic(`Expected ${name}`);
    expect({
      name,
      disabled: control.hasAttribute("disabled"),
      gated: control.getAttribute("aria-disabled"),
      title: control.getAttribute("title"),
      description: accessibleDescription(control),
    }).toEqual({
      name,
      disabled: false,
      gated: "true",
      title: null,
      description: held,
    });
    await act(async () => control.focus());
    expect(reasonHint(control).hidden).toBe(false);
    await activate(control);
  }
  expect({
    actions: recorder.actions,
    editAttempts: recorder.editAttempts,
  }).toEqual({ actions: [], editAttempts: 0 });
});

test("the tracking mode stands only where a press changes it", async () => {
  const modeIn = (toolbar: HTMLElement) =>
    allControls(toolbar).filter((control) =>
      controlName(control).startsWith("Editing mode"),
    );
  const editable = await renderToolbar(null);
  expect(modeIn(editable.toolbar).map(controlName)).toEqual([
    "Editing mode: Editing",
  ]);
  for (const reason of REASONS) {
    const { toolbar } = await renderToolbar(reason);
    expect({ reason, modes: modeIn(toolbar).length }).toEqual({
      reason,
      modes: 0,
    });
  }
  const untracked = await renderToolbar(null, { showReviewControls: false });
  expect(modeIn(untracked.toolbar)).toEqual([]);
});

test.each(PLACES)(
  "unlocking from a read-only control keeps keyboard focus on that control: %s",
  async (place) => {
    const { toolbar: probeBar } = await renderToolbar("viewing-mode");
    const probe = await openPlace(probeBar, place);
    const names = gatedControls(probe).map(controlName);
    await closePopup();
    expect(names.length).toBeGreaterThan(0);

    for (const name of names) {
      const { toolbar: bar, recorder } = await renderToolbar("viewing-mode", {
        unlockOnAttempt: true,
      });
      const toolbar = await openPlace(bar, place);
      const control =
        gatedControls(toolbar).find(
          (element) => controlName(element) === name,
        ) ?? panic(`Expected ${name}`);
      await act(async () => control.focus());
      await act(async () => control.click());
      expect({ name, attempts: recorder.editAttempts }).toEqual({
        name,
        attempts: 1,
      });
      expect(gatedControls(toolbar)).toEqual([]);
      const focused = document.activeElement;
      expect({
        name,
        focused:
          focused instanceof HTMLElement && toolbar.contains(focused)
            ? controlName(focused)
            : null,
      }).toEqual({ name, focused: name });
      await closePopup();
    }
  },
);

test("a formatting shortcut while read-only reports one attempt, even when held", async () => {
  const { toolbar, recorder } = await renderToolbar("viewing-mode", {
    enableShortcuts: true,
  });
  const target = gatedControls(toolbar)[0] ?? panic("Expected a gated control");
  const press = (repeat: boolean) =>
    act(async () => {
      target.dispatchEvent(
        new KeyboardEvent("keydown", {
          key: "b",
          ctrlKey: true,
          repeat,
          bubbles: true,
          cancelable: true,
        }),
      );
    });
  await press(false);
  await press(true);
  await press(true);
  expect({
    editAttempts: recorder.editAttempts,
    actions: recorder.actions,
  }).toEqual({ editAttempts: 1, actions: [] });
});

test("a formatting shortcut while editable formats", async () => {
  const { toolbar, recorder } = await renderToolbar(null, {
    enableShortcuts: true,
  });
  const target = allControls(toolbar)[0] ?? panic("Expected a toolbar control");
  await act(async () => {
    target.dispatchEvent(
      new KeyboardEvent("keydown", {
        key: "b",
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      }),
    );
  });
  expect(recorder.actions).toEqual(["format"]);
  expect(recorder.editAttempts).toBe(0);
});

test("while editable, the same controls are enabled and run their action", async () => {
  const { toolbar: gatedToolbar } = await renderToolbar("viewing-mode");
  const gated = gatedControls(gatedToolbar);
  const { toolbar, recorder } = await renderToolbar(null);

  expect(gatedControls(toolbar)).toEqual([]);
  for (const gatedControl of gated) {
    const control = findTwin(toolbar, gatedControl);
    const name = controlName(control);
    expect({ name, disabled: control.hasAttribute("disabled") }).toEqual({
      name,
      disabled: false,
    });

    // happy-dom never opens a Base UI select, so an enabled listbox trigger
    // is as far as an editable select can be driven here.
    if (control.getAttribute("aria-haspopup") === "listbox") continue;

    recorder.actions.length = 0;
    recorder.refocuses = 0;
    await activate(control);
    if (recorder.actions.length === 0 && !opensOwnPopup(control)) {
      await wait(FORMAT_PAINTER_ARM_MS);
    }
    expect({
      name,
      ran: recorder.actions.length > 0 || opensOwnPopup(control),
    }).toEqual({ name, ran: true });
    expect(recorder.editAttempts).toBe(0);

    // Close any popup the control opened before the next one.
    await act(async () => {
      document.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
      );
    });
  }
  // A press on an editable control that opens nothing still hands focus back
  // to the editor.
  recorder.refocuses = 0;
  await activate(
    toolbar.querySelector<HTMLElement>('button[aria-label="Bold"]') ??
      panic("Expected the bold button"),
  );
  await wait(20);
  expect(recorder.refocuses).toBeGreaterThan(0);
});

test("holding Enter or Space on a read-only control reports one attempt per press", async () => {
  const { toolbar, recorder } = await renderToolbar("viewing-mode");
  const presses = [
    ["Enter", false],
    ["Enter", true],
    ["Enter", true],
    [" ", false],
    [" ", true],
  ] as const;
  for (const control of gatedControls(toolbar)) {
    const name = controlName(control);
    recorder.editAttempts = 0;
    const prevented: boolean[] = [];
    await act(async () => {
      for (const [key, repeat] of presses) {
        const event = new KeyboardEvent("keydown", {
          key,
          repeat,
          bubbles: true,
          cancelable: true,
        });
        control.dispatchEvent(event);
        prevented.push(event.defaultPrevented);
      }
    });
    // Each keydown is cancelled, so the browser synthesizes no click that
    // would report the press again.
    expect({ name, attempts: recorder.editAttempts, prevented }).toEqual({
      name,
      attempts: 2,
      prevented: presses.map(() => true),
    });
  }
  expect(recorder.actions).toEqual([]);
});

test("a control with nothing to act on stays natively disabled while read-only", async () => {
  const { toolbar } = await renderToolbar("viewing-mode", { canUndo: false });
  const undo =
    allControls(toolbar).find((control) => controlName(control) === "Undo") ??
    panic("Expected Undo");
  expect({
    disabled: undo.hasAttribute("disabled"),
    ariaDisabled: undo.getAttribute("aria-disabled"),
  }).toEqual({ disabled: true, ariaDisabled: null });
});

test.each(PLACES)(
  "locking from an editable control keeps keyboard focus on that control: %s",
  async (place) => {
    const { toolbar: probeBar } = await renderToolbar("viewing-mode");
    const probe = await openPlace(probeBar, place);
    const names = gatedControls(probe).map(controlName);
    await closePopup();
    expect(names.length).toBeGreaterThan(0);

    for (const name of names) {
      const { toolbar: bar, setReason } = await renderToolbar(null);
      const toolbar = await openPlace(bar, place);
      const popupsBefore = openPopups();
      const control =
        allControls(toolbar).find((element) => controlName(element) === name) ??
        panic(`Expected ${name}`);
      await act(async () => control.focus());
      await setReason("viewing-mode");
      const focused = document.activeElement;
      expect({
        name,
        focused:
          focused instanceof HTMLElement && toolbar.contains(focused)
            ? controlName(focused)
            : null,
        gated: focused?.getAttribute("aria-disabled") ?? null,
        popupOpened: openPopups() !== popupsBefore,
      }).toEqual({ name, focused: name, gated: "true", popupOpened: false });
      await closePopup();
    }
  },
);

const HOST_FIELDS = (
  <>
    <input aria-label="Host field" />
    <textarea aria-label="Host notes" />
    <select aria-label="Host choice">
      <option value="one" />
    </select>
    <div aria-label="Host rich text" contentEditable="true" />
  </>
);

test.each([null, "viewing-mode"] as const)(
  "host text entry in the bar keeps its own shortcut keys (read-only: %s)",
  async (reason) => {
    const { toolbar, recorder } = await renderToolbar(reason, {
      enableShortcuts: true,
      hostContent: HOST_FIELDS,
    });
    const fields = [
      ...toolbar.querySelectorAll<HTMLElement>('[aria-label^="Host "]'),
    ];
    expect(fields.length).toBe(4);
    for (const field of fields) {
      const name = controlName(field);
      const event = new KeyboardEvent("keydown", {
        key: "b",
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      });
      await act(async () => {
        field.focus();
        field.dispatchEvent(event);
      });
      expect({ name, prevented: event.defaultPrevented }).toEqual({
        name,
        prevented: false,
      });
    }
    expect({
      actions: recorder.actions,
      editAttempts: recorder.editAttempts,
    }).toEqual({ actions: [], editAttempts: 0 });
  },
);
