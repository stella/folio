import { panic } from "better-result";
import { afterAll, afterEach, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import type { VNode } from "vue";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import {
  type EditorReadOnlyReason,
  READ_ONLY_REASON_MESSAGE_KEY,
  type ToolbarReadOnly,
} from "@stll/folio-core/managers/EditorModeManager";
import { schema } from "@stll/folio-core/prosemirror/schema";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";
import type { FolioUIComponents } from "../ui/folio-ui";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

registerVueSfcLoader();

const { createApp, defineComponent, h, nextTick, shallowRef } =
  await import("vue");
const { provideFolioUI } = await import("../ui/folio-ui");
const { default: Toolbar } = await import("./Toolbar.vue");
const { default: FormattingBar } = await import("./FormattingBar.vue");
const { default: TableToolbar } = await import("./ui/TableToolbar.vue");
const { default: ReadOnlyColorPicker } =
  await import("./ReadOnlyColorPicker.vue");

// Every reason the core contract knows (its key map is total over the union).
const isReason = (value: string): value is EditorReadOnlyReason =>
  Object.hasOwn(READ_ONLY_REASON_MESSAGE_KEY, value);
const REASONS = Object.keys(READ_ONLY_REASON_MESSAGE_KEY).filter(isReason);

const catalogText = (key: string): string => {
  let node: unknown = getFolioMessages("en").folio;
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

type Recorder = {
  /** Every document-changing callback that fired, by name. */
  actions: string[];
  editAttempts: number;
};

// A table cell holding the caret, so the table group renders too.
const newEditorView = (recorder: Recorder): EditorView => {
  const cell = (text: string) =>
    schema.node("tableCell", null, [
      schema.node("paragraph", null, [schema.text(text)]),
    ]);
  const doc = schema.node("doc", null, [
    schema.node("table", null, [
      schema.node("tableRow", null, [cell("Alpha"), cell("Beta")]),
    ]),
    schema.node("paragraph", null, [schema.text("After")]),
  ]);
  const base = EditorState.create({ doc });
  const state = base.apply(
    base.tr.setSelection(TextSelection.create(base.doc, 4)),
  );
  const host = document.createElement("div");
  document.body.append(host);
  const view: EditorView = new EditorView(host, {
    state,
    dispatchTransaction: (transaction) => {
      recorder.actions.push("dispatch");
      view.updateState(view.state.apply(transaction));
    },
  });
  return view;
};

/** Toolbar commands resolve by name; each records that it ran. */
const recordingCommands = (recorder: Recorder) =>
  new Proxy(
    {},
    {
      get: (_target, name) => () => () => {
        recorder.actions.push(`command:${String(name)}`);
        return true;
      },
    },
  );

type Rail = "toolbar" | "formatting-bar";

type MountOptions = {
  rail: Rail;
  reason: EditorReadOnlyReason | null;
  /** The host unlocks editing on the first refused edit, as a viewer would. */
  unlockOnAttempt?: boolean;
  canUndo?: boolean;
  /** Host content in the toolbar's `toolbar-extra` slot. */
  hostContent?: () => VNode;
  /** Host primitives injected as `DocxEditor`'s `components` would. */
  components?: Partial<FolioUIComponents>;
};

type Mounted = {
  root: HTMLElement;
  recorder: Recorder;
  setReason: (next: EditorReadOnlyReason | null) => Promise<void>;
};

const unmounts: (() => void)[] = [];
afterEach(() => {
  for (const unmount of unmounts.splice(0)) unmount();
});

const mountRail = async ({
  rail,
  reason,
  unlockOnAttempt = false,
  canUndo = true,
  hostContent,
  components,
}: MountOptions): Promise<Mounted> => {
  const recorder: Recorder = { actions: [], editAttempts: 0 };
  const record = (name: string) => () => {
    recorder.actions.push(name);
  };
  const currentReason = shallowRef(reason);
  const onEditAttempt = () => {
    recorder.editAttempts += 1;
    if (unlockOnAttempt) currentReason.value = null;
  };
  const readOnly = (): ToolbarReadOnly | null =>
    currentReason.value === null
      ? null
      : { reason: currentReason.value, onEditAttempt };
  const container = document.createElement("div");
  document.body.append(container);
  const view = rail === "toolbar" ? newEditorView(recorder) : null;
  const getCommands = () => recordingCommands(recorder);
  const app = createApp({
    setup: () => {
      if (components !== undefined) provideFolioUI(components);
    },
    render: () =>
      rail === "toolbar"
        ? h(
            Toolbar,
            {
              view,
              getCommands,
              stateTick: 0,
              canUndo,
              canRedo: true,
              onUndo: record("undo"),
              onRedo: record("redo"),
              readOnly: readOnly(),
              showZoomControl: true,
              editorMode: "editing",
              showReviewControls: true,
              trackChangesOn: false,
              displayMode: "all-markup",
              outlineDrawer: true,
              imageContext: {
                wrapType: "inline",
                displayMode: "inline",
                cssFloat: null,
              },
              onZoomIn: record("zoomIn"),
              onZoomOut: record("zoomOut"),
              onZoomSet: record("zoomSet"),
              onInsertLink: record("insertLink"),
              onApplyStyle: record("applyStyle"),
              onToggleTrackChanges: record("toggleTrackChanges"),
              onImageProperties: record("imageProperties"),
              onImageWrapType: record("imageWrapType"),
              onImageTransform: record("imageTransform"),
            },
            {
              "table-context": () =>
                h(TableToolbar, {
                  view,
                  getCommands,
                  stateTick: 0,
                  readOnly: readOnly(),
                }),
              ...(hostContent === undefined
                ? {}
                : { "toolbar-extra": hostContent }),
            },
          )
        : h(FormattingBar, {
            readOnly: readOnly(),
            canUndo,
            canRedo: true,
            currentFormatting: { indentLeft: 720 },
            onFormat: record("format"),
            onUndo: record("undo"),
            onRedo: record("redo"),
          }),
  });
  app.mount(container);
  await nextTick();
  // Vue drops an event at a listener attached in the same millisecond a
  // listener nearer the target first saw it (its guard against events
  // reaching listeners attached mid-dispatch). A synthetic key on a gated
  // control right after mounting would hit that, so let the clock move.
  await new Promise((resolve) => setTimeout(resolve, 2));
  unmounts.push(() => {
    app.unmount();
    view?.destroy();
    view?.dom.parentElement?.remove();
    container.remove();
  });
  const root =
    container.querySelector<HTMLElement>(
      rail === "toolbar" ? ".basic-toolbar" : '[role="toolbar"]',
    ) ?? panic(`Expected the ${rail} to mount`);
  const setReason = async (next: EditorReadOnlyReason | null) => {
    currentReason.value = next;
    await nextTick();
    await nextTick();
  };
  return { root, recorder, setReason };
};

const gatedControls = (root: HTMLElement): HTMLElement[] => [
  ...root.querySelectorAll<HTMLElement>('[aria-disabled="true"]'),
];

/** Every focusable control the rail renders, natively disabled or not. */
const allControls = (root: HTMLElement): HTMLElement[] => [
  ...root.querySelectorAll<HTMLElement>(
    'button, select, input, [role="combobox"]',
  ),
];

/** Name, falling back to the tooltip's first line (the control's own title). */
const controlName = (control: HTMLElement): string =>
  control.getAttribute("aria-label") ??
  control.getAttribute("data-testid") ??
  control.getAttribute("title")?.split("\n")[0] ??
  (control.textContent?.trim() || null) ??
  panic(`Expected a named control: ${control.outerHTML}`);

// Every control the read-only rail renders that is not an edit control, by
// name: viewing, navigation and panel controls stay usable. The rendered set
// must equal this list exactly, so a new control has to be gated or listed.
const NON_EDIT_CONTROLS: Record<Rail, readonly string[]> = {
  toolbar: [
    "Zoom out",
    "Zoom level",
    "Zoom in",
    "Document outline", // outline panel
    "Comments & Changes", // comments panel
    "All Markup", // review display mode: how changes render
    "Editing (Ctrl+Shift+E)", // editing mode: the way back to editing
  ],
  "formatting-bar": [],
};

// A sample of each rail's gated controls, so an empty gated set cannot pass.
const EXPECTED_GATED: Record<Rail, readonly string[]> = {
  toolbar: [
    "Undo",
    "Bold",
    "Font color Automatic",
    "Bullet List",
    "Toggle Track Changes",
    "Image Properties",
    "Borders",
    "Table options",
  ],
  "formatting-bar": ["Undo", "Bold", "Font color Automatic", "Bullet List"],
};

/** The rail's edit controls: every enabled control that is not a non-edit one. */
const editControls = (root: HTMLElement, rail: Rail): HTMLElement[] =>
  allControls(root).filter(
    (control) =>
      !control.hasAttribute("disabled") &&
      !NON_EDIT_CONTROLS[rail].includes(controlName(control)),
  );

const POPUP_SELECTOR =
  ".toolbar-dropdown__menu, .docx-popover__panel, .docx-color-picker__panel";

const pointer = (type: string) =>
  new PointerEvent(type, { bubbles: true, button: 0, pointerType: "mouse" });
const mouse = (type: string, detail = 1) =>
  new MouseEvent(type, { bubbles: true, cancelable: true, button: 0, detail });

const activate = async (control: HTMLElement) => {
  control.dispatchEvent(pointer("pointerdown"));
  control.dispatchEvent(mouse("mousedown"));
  control.dispatchEvent(pointer("pointerup"));
  control.dispatchEvent(mouse("mouseup"));
  control.dispatchEvent(mouse("click"));
  await nextTick();
};

const RAILS = ["toolbar", "formatting-bar"] as const satisfies readonly Rail[];

test("each read-only reason has its own description", () => {
  expect(new Set(REASON_DESCRIPTION.values()).size).toBe(REASONS.length);
});

for (const rail of RAILS) {
  for (const reason of REASONS) {
    test(`${rail}: while read-only (${reason}), every edit control stays reachable and reports the attempt`, async () => {
      const description =
        REASON_DESCRIPTION.get(reason) ?? panic(`No description for ${reason}`);
      const { root, recorder } = await mountRail({ rail, reason });
      const gated = gatedControls(root);

      expect(gated.map(controlName)).toEqual(
        expect.arrayContaining(EXPECTED_GATED[rail]),
      );
      // Every control is gated, natively disabled for want of something to
      // act on, or a known non-edit control, so a new edit control that
      // skips the gate fails here.
      const ungated = allControls(root)
        .filter(
          (control) =>
            !gated.includes(control) && !control.hasAttribute("disabled"),
        )
        .map(controlName);
      expect(ungated.toSorted()).toEqual(
        [...NON_EDIT_CONTROLS[rail]].toSorted(),
      );

      for (const control of gated) {
        const name = controlName(control);
        // Keyboard activation (Enter, Space) of a native button is its click.
        expect({ name, tag: control.tagName }).toEqual({ name, tag: "BUTTON" });
        expect({ name, disabled: control.hasAttribute("disabled") }).toEqual({
          name,
          disabled: false,
        });
        // A stand-in offers no menu.
        expect({ name, popup: control.hasAttribute("aria-haspopup") }).toEqual({
          name,
          popup: false,
        });
        // The tooltip keeps the control's own title and ends with the reason.
        const title = control.getAttribute("title") ?? "";
        expect({ name, reason: title.split("\n").at(-1) }).toEqual({
          name,
          reason: description,
        });
        expect({ name, named: name !== description }).toEqual({
          name,
          named: true,
        });

        control.focus();
        expect({ name, focused: document.activeElement === control }).toEqual({
          name,
          focused: true,
        });

        recorder.editAttempts = 0;
        await activate(control);
        // A double-click's second click is the same press.
        control.dispatchEvent(mouse("click", 2));
        await nextTick();
        expect({
          name,
          editAttempts: recorder.editAttempts,
          actions: recorder.actions,
          popupOpened: document.querySelector(POPUP_SELECTOR) !== null,
        }).toEqual({
          name,
          editAttempts: 1,
          actions: [],
          popupOpened: false,
        });
      }
    });
  }
}

test("read-only stand-ins name their current value", async () => {
  const { root } = await mountRail({ rail: "toolbar", reason: "viewing-mode" });
  const names = gatedControls(root).map(controlName);
  expect(names).toEqual(
    expect.arrayContaining([
      "Select font Arial",
      "Font size 11",
      "Alignment Align Left",
      "Line spacing Single",
      "Font color Automatic",
      "Highlight color No color",
      "Border color Automatic",
      "Cell fill color No color",
    ]),
  );
  const bold =
    gatedControls(root).find(
      (control) => control.getAttribute("aria-label") === "Bold",
    ) ?? panic("Expected Bold");
  expect(bold.getAttribute("title")).toBe(
    `Bold (Ctrl+B)\n${REASON_DESCRIPTION.get("viewing-mode")}`,
  );

  const { root: bar } = await mountRail({
    rail: "formatting-bar",
    reason: "viewing-mode",
  });
  expect(gatedControls(bar).map(controlName)).toEqual(
    expect.arrayContaining([
      "Select paragraph style Normal text",
      "Alignment Align Left",
    ]),
  );
  const bullet =
    gatedControls(bar).find(
      (control) => control.getAttribute("aria-label") === "Bullet List",
    ) ?? panic("Expected Bullet List");
  // A toggle keeps its pressed state while gated.
  expect(bullet.getAttribute("aria-pressed")).toBe("false");
});

for (const rail of RAILS) {
  test(`${rail}: unlocking from a read-only control keeps keyboard focus on that control`, async () => {
    const { root: probe } = await mountRail({ rail, reason: "viewing-mode" });
    const count = gatedControls(probe).length;
    expect(count).toBeGreaterThan(0);

    for (let index = 0; index < count; index++) {
      const { root, recorder } = await mountRail({
        rail,
        reason: "viewing-mode",
        unlockOnAttempt: true,
      });
      const control =
        gatedControls(root)[index] ?? panic(`Expected control ${index}`);
      const name = controlName(control);
      const scope = control.closest(".folio-keep-focus-across-swap");
      control.focus();
      control.click();
      await nextTick();
      await nextTick();
      expect({ name, attempts: recorder.editAttempts }).toEqual({
        name,
        attempts: 1,
      });
      expect(gatedControls(root)).toEqual([]);
      // The same element keeps focus; a swapped one hands it to its twin.
      const focused = document.activeElement;
      const kept = control.isConnected
        ? focused === control
        : scope !== null &&
          focused instanceof HTMLElement &&
          focused !== control &&
          scope.contains(focused);
      // Focus returns without a user gesture, so nothing opens on it.
      expect({
        name,
        kept,
        popupOpened: document.querySelector(POPUP_SELECTOR) !== null,
      }).toEqual({ name, kept: true, popupOpened: false });
    }
  });
}

for (const rail of RAILS) {
  test(`${rail}: locking from an editable control keeps keyboard focus on that control`, async () => {
    const { root: probe } = await mountRail({ rail, reason: null });
    const count = editControls(probe, rail).length;
    expect(count).toBeGreaterThan(0);

    for (let index = 0; index < count; index++) {
      const { root, setReason } = await mountRail({ rail, reason: null });
      const control =
        editControls(root, rail)[index] ?? panic(`Expected control ${index}`);
      const name = controlName(control);
      const scope = control.closest(".folio-keep-focus-across-swap");
      control.focus();
      await nextTick();
      await setReason("viewing-mode");
      const focused = document.activeElement;
      const kept = control.isConnected
        ? focused === control
        : scope !== null &&
          focused instanceof HTMLElement &&
          focused !== control &&
          scope.contains(focused);
      expect({
        name,
        kept,
        gated: focused?.getAttribute("aria-disabled") ?? null,
        popupOpened: document.querySelector(POPUP_SELECTOR) !== null,
      }).toEqual({ name, kept: true, gated: "true", popupOpened: false });
      for (const unmount of unmounts.splice(0)) unmount();
    }
  });
}

for (const rail of RAILS) {
  test(`${rail}: an editing shortcut on the read-only rail reports one attempt, even when held`, async () => {
    const { root, recorder } = await mountRail({
      rail,
      reason: "viewing-mode",
    });
    const target = gatedControls(root)[0] ?? panic("Expected a gated control");
    const press = (repeat: boolean) => {
      const event = new KeyboardEvent("keydown", {
        key: "b",
        ctrlKey: true,
        repeat,
        bubbles: true,
        cancelable: true,
      });
      target.dispatchEvent(event);
      return event.defaultPrevented;
    };
    expect([press(false), press(true), press(true)]).toEqual([
      true,
      true,
      true,
    ]);
    // An unmodified key is no shortcut.
    root.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", bubbles: true }),
    );
    expect({
      editAttempts: recorder.editAttempts,
      actions: recorder.actions,
    }).toEqual({ editAttempts: 1, actions: [] });
  });
}

// Enter and Space on a native button dispatch a click without a pointer
// (`detail` 0) on the focused control; assistive technology's click is the
// same.
const keyboardPress = async (control: HTMLElement) => {
  control.focus();
  await nextTick();
  control.dispatchEvent(
    new MouseEvent("click", { bubbles: true, cancelable: true, detail: 0 }),
  );
  await nextTick();
};

const PRESSES = [
  ["pointer", activate],
  ["keyboard", keyboardPress],
] as const;

for (const rail of RAILS) {
  test(`${rail}: while editable, the same controls act on a pointer or keyboard press and report nothing`, async () => {
    const { root: gatedRoot } = await mountRail({
      rail,
      reason: "viewing-mode",
    });
    const gatedCount = gatedControls(gatedRoot).length;
    const { root: probe } = await mountRail({ rail, reason: null });
    expect(gatedControls(probe)).toEqual([]);
    const count = editControls(probe, rail).length;
    // Split color buttons (apply | menu) stand in as one control.
    expect(count).toBeGreaterThanOrEqual(gatedCount);

    for (const [press, run] of PRESSES) {
      for (let index = 0; index < count; index++) {
        const { root, recorder } = await mountRail({ rail, reason: null });
        const control =
          editControls(root, rail)[index] ?? panic(`Expected control ${index}`);
        const name = controlName(control);
        // happy-dom does not drive native form controls; enabled is as far as
        // they go here.
        if (control.tagName !== "BUTTON") continue;
        await run(control);
        expect({
          name,
          press,
          ran:
            recorder.actions.length > 0 ||
            document.querySelector(POPUP_SELECTOR) !== null,
          editAttempts: recorder.editAttempts,
        }).toEqual({ name, press, ran: true, editAttempts: 0 });
        for (const unmount of unmounts.splice(0)) unmount();
      }
    }
  });
}

for (const rail of RAILS) {
  test(`${rail}: holding Enter or Space on a read-only control reports one attempt per press`, async () => {
    const { root, recorder } = await mountRail({
      rail,
      reason: "viewing-mode",
    });
    const presses = [
      ["Enter", false],
      ["Enter", true],
      ["Enter", true],
      [" ", false],
      [" ", true],
    ] as const;
    const gated = gatedControls(root);
    expect(gated.length).toBeGreaterThan(0);
    for (const control of gated) {
      const name = controlName(control);
      recorder.editAttempts = 0;
      const prevented = presses.map(([key, repeat]) => {
        const event = new KeyboardEvent("keydown", {
          key,
          repeat,
          bubbles: true,
          cancelable: true,
        });
        control.dispatchEvent(event);
        return event.defaultPrevented;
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
}

for (const rail of RAILS) {
  test(`${rail}: a control with nothing to act on stays natively disabled while read-only`, async () => {
    const { root } = await mountRail({
      rail,
      reason: "viewing-mode",
      canUndo: false,
    });
    const undo =
      allControls(root).find((control) => controlName(control) === "Undo") ??
      panic("Expected Undo");
    expect({
      disabled: undo.hasAttribute("disabled"),
      ariaDisabled: undo.getAttribute("aria-disabled"),
    }).toEqual({ disabled: true, ariaDisabled: null });
  });
}

// FormattingBar.vue takes no host content; the toolbar's `toolbar-extra` slot
// does.
for (const reason of [null, "viewing-mode"] as const) {
  test(`toolbar: host text entry keeps its own shortcut keys (read-only: ${reason})`, async () => {
    const { root, recorder } = await mountRail({
      rail: "toolbar",
      reason,
      hostContent: () =>
        h("span", [
          h("input", { "aria-label": "Host field" }),
          h("textarea", { "aria-label": "Host notes" }),
          h("select", { "aria-label": "Host choice" }, [h("option", "One")]),
          h("div", { "aria-label": "Host rich text", contenteditable: "true" }),
        ]),
    });
    const fields = [
      ...root.querySelectorAll<HTMLElement>('[aria-label^="Host "]'),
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
      field.focus();
      field.dispatchEvent(event);
      expect({ name, prevented: event.defaultPrevented }).toEqual({
        name,
        prevented: false,
      });
    }
    expect({
      actions: recorder.actions,
      editAttempts: recorder.editAttempts,
    }).toEqual({ actions: [], editAttempts: 0 });
  });
}

// A host popover that opens itself from its trigger, as a design-system
// popover may: it asks to open through `update:open` and shows its panel
// only while `open`.
const SelfTogglingPopover = defineComponent({
  props: { open: { type: Boolean, required: true } },
  emits: ["update:open", "close"],
  setup:
    (props, { emit, slots }) =>
    () =>
      h(
        "span",
        {
          class: "host-popover",
          onClick: () => emit("update:open", !props.open),
        },
        [
          slots["trigger"]?.({
            toggle: () => emit("update:open", !props.open),
          }),
          props.open
            ? h("div", { class: "host-popover__panel" }, slots["panel"]?.())
            : null,
        ],
      ),
});

/** Edit triggers wrapped in the host popover (view controls stay usable). */
const hostPopoverEditTriggers = (root: HTMLElement): HTMLElement[] =>
  [...root.querySelectorAll<HTMLElement>(".host-popover > button")].filter(
    (trigger) => !NON_EDIT_CONTROLS.toolbar.includes(controlName(trigger)),
  );

test("toolbar: a host popover that opens itself shows no panel while read-only", async () => {
  const components = { Popover: SelfTogglingPopover };
  const { root: editable } = await mountRail({
    rail: "toolbar",
    reason: null,
    components,
  });
  const editableTriggers = hostPopoverEditTriggers(editable);
  // The stand-in popover opens while editable, so it can open at all.
  expect(editableTriggers.length).toBeGreaterThan(0);
  const opener = editableTriggers[0] ?? panic("Expected a popover trigger");
  opener.click();
  await nextTick();
  expect(editable.querySelector(".host-popover__panel")).not.toBeNull();
  for (const unmount of unmounts.splice(0)) unmount();

  const { root, recorder } = await mountRail({
    rail: "toolbar",
    reason: "viewing-mode",
    components,
  });
  const triggers = hostPopoverEditTriggers(root);
  expect(triggers.length).toBe(editableTriggers.length);
  for (const trigger of triggers) {
    const name = controlName(trigger);
    recorder.editAttempts = 0;
    await activate(trigger);
    expect({
      name,
      attempts: recorder.editAttempts,
      panel: root.querySelector(".host-popover__panel") !== null,
    }).toEqual({ name, attempts: 1, panel: false });
  }
});

test("read-only color stand-ins show and name the current color", async () => {
  const gate = { description: "Read only", onEditAttempt: () => {} };
  const cases = [
    {
      props: { mode: "text", label: "Font color", value: { rgb: "c00000" } },
      name: "Font color #C00000",
      swatch: "#C00000",
    },
    {
      props: { mode: "text", label: "Font color", value: { auto: true } },
      name: "Font color Automatic",
      swatch: "#000000",
    },
    {
      props: { mode: "text", label: "Font color" },
      name: "Font color Automatic",
      swatch: "#000000",
    },
    // A theme color resolves through the document theme, not its fallback rgb.
    {
      props: {
        mode: "text",
        label: "Font color",
        value: { themeColor: "accent1", rgb: "111111" },
        theme: { colorScheme: { accent1: "123456" } },
      },
      name: "Font color #123456",
      swatch: "#123456",
    },
    {
      props: { mode: "text", label: "Font color", value: { rgb: "auto" } },
      name: "Font color Automatic",
      swatch: "#000000",
    },
    {
      props: { mode: "border", label: "Border color", value: "auto" },
      name: "Border color Automatic",
      swatch: "#000000",
    },
    {
      props: { mode: "highlight", label: "Cell fill color", value: "auto" },
      name: "Cell fill color No color",
      swatch: "transparent",
    },
    {
      props: { mode: "highlight", label: "Highlight color", value: "yellow" },
      name: "Highlight color #FFFF00",
      swatch: "#FFFF00",
    },
    {
      props: { mode: "border", label: "Border color", value: "0070C0" },
      name: "Border color #0070C0",
      swatch: "#0070C0",
    },
    // An empty fill and a white one look and read differently.
    {
      props: { mode: "highlight", label: "Cell fill color" },
      name: "Cell fill color No color",
      swatch: "transparent",
    },
    {
      props: { mode: "highlight", label: "Cell fill color", value: "FFFFFF" },
      name: "Cell fill color #FFFFFF",
      swatch: "#FFFFFF",
    },
  ] as const;
  for (const { props, name, swatch } of cases) {
    const container = document.createElement("div");
    document.body.append(container);
    const app = createApp({
      render: () => h(ReadOnlyColorPicker, { gate, ...props }),
    });
    app.mount(container);
    unmounts.push(() => {
      app.unmount();
      container.remove();
    });
    const control =
      container.querySelector<HTMLElement>("button") ??
      panic(`Expected the ${name} stand-in`);
    const bar =
      control.querySelector<HTMLElement>(".folio-read-only-color__swatch") ??
      panic(`Expected the ${name} swatch`);
    const expected = document.createElement("span");
    expected.style.background = swatch;
    expect({
      name: control.getAttribute("aria-label"),
      gated: control.getAttribute("aria-disabled"),
      swatch: bar.style.background,
      none: bar.classList.contains("is-none"),
    }).toEqual({
      name,
      gated: "true",
      swatch: expected.style.background,
      none: swatch === "transparent",
    });
  }
});

// Pickers that keep their own open state across a read-only spell.
const GATED_POPUPS: Record<Rail, readonly string[]> = {
  toolbar: ["Borders", "Table options"],
  "formatting-bar": ["Alignment Align Left"],
};

for (const rail of RAILS) {
  test(`${rail}: an edit popup open when editing stops stays closed when editing resumes`, async () => {
    const { root: probe } = await mountRail({ rail, reason: null });
    const count = editControls(probe, rail).length;
    for (const unmount of unmounts.splice(0)) unmount();

    const opened: string[] = [];
    for (let index = 0; index < count; index++) {
      const { root, setReason } = await mountRail({ rail, reason: null });
      const control =
        editControls(root, rail)[index] ?? panic(`Expected control ${index}`);
      const name = controlName(control);
      if (control.tagName === "BUTTON") await activate(control);
      if (document.querySelector(POPUP_SELECTOR) !== null) {
        opened.push(name);
        await setReason("viewing-mode");
        const whileReadOnly = document.querySelector(POPUP_SELECTOR) !== null;
        await setReason(null);
        expect({
          name,
          whileReadOnly,
          afterUnlock: document.querySelector(POPUP_SELECTOR) !== null,
        }).toEqual({ name, whileReadOnly: false, afterUnlock: false });
      }
      for (const unmount of unmounts.splice(0)) unmount();
    }
    expect(opened).toEqual(expect.arrayContaining(GATED_POPUPS[rail]));
  });
}

test("toolbar: a menu opened from the keyboard applies an option on Enter", async () => {
  const { root: probe } = await mountRail({ rail: "toolbar", reason: null });
  const triggers = [
    ...probe.querySelectorAll<HTMLElement>(".toolbar-dropdown__trigger"),
  ].map(controlName);
  for (const unmount of unmounts.splice(0)) unmount();
  // Style, zoom, font, alignment and line spacing.
  expect(triggers.length).toBe(5);

  const OPTION_SELECTOR = ".toolbar-dropdown__item, .align-strip__btn";
  for (const name of [...triggers, "Font size"]) {
    const { root, recorder } = await mountRail({
      rail: "toolbar",
      reason: null,
    });
    if (name === "Font size") {
      const field =
        root.querySelector<HTMLElement>(".size-input") ??
        panic("Expected the font size field");
      field.focus();
      field.dispatchEvent(new FocusEvent("focus"));
      await nextTick();
    } else {
      const trigger =
        [
          ...root.querySelectorAll<HTMLElement>(".toolbar-dropdown__trigger"),
        ].find((control) => controlName(control) === name) ??
        panic(`Expected the ${name} trigger`);
      await keyboardPress(trigger);
    }
    const options = [...root.querySelectorAll<HTMLElement>(OPTION_SELECTOR)];
    expect({ name, options: options.length > 0 }).toEqual({
      name,
      options: true,
    });
    for (const option of options) {
      recorder.actions.length = 0;
      await keyboardPress(option);
      expect({
        name,
        option: option.getAttribute("title") ?? option.textContent?.trim(),
        acted: recorder.actions.length > 0,
      }).toEqual({
        name,
        option: option.getAttribute("title") ?? option.textContent?.trim(),
        acted: true,
      });
      if (root.querySelector(OPTION_SELECTOR) === null) break;
    }
    for (const unmount of unmounts.splice(0)) unmount();
  }
});

test("toolbar: Tab from the font size field reaches a preset that Enter applies", async () => {
  const { root, recorder } = await mountRail({ rail: "toolbar", reason: null });
  const field =
    root.querySelector<HTMLElement>(".size-input") ??
    panic("Expected the font size field");
  field.focus();
  await nextTick();
  // happy-dom moves no focus on Tab: focus the next control in tab order.
  const tabbable = [
    ...root.querySelectorAll<HTMLElement>("button:not([disabled]), input"),
  ];
  const next =
    tabbable[tabbable.indexOf(field) + 1] ?? panic("Expected a next control");
  next.focus();
  await nextTick();
  expect({
    inList: next.closest(".size-menu") !== null,
    connected: next.isConnected,
    focused: document.activeElement === next,
  }).toEqual({ inList: true, connected: true, focused: true });
  await keyboardPress(next);
  expect(recorder.actions).toEqual(["command:setFontSize"]);
});
