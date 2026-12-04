import { panic } from "better-result";
import { afterAll, afterEach, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";
import { EditorView } from "prosemirror-view";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import {
  type EditorReadOnlyReason,
  READ_ONLY_REASON_MESSAGE_KEY,
  type ToolbarReadOnly,
} from "@stll/folio-core/managers/EditorModeManager";
import { schema } from "@stll/folio-core/prosemirror/schema";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../test/vueSfcLoader";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

registerVueSfcLoader();

const { createApp, h, nextTick, shallowRef } = await import("vue");
const { default: Toolbar } = await import("./Toolbar.vue");
const { default: FormattingBar } = await import("./FormattingBar.vue");
const { default: TableToolbar } = await import("./ui/TableToolbar.vue");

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
};

type Mounted = {
  root: HTMLElement;
  recorder: Recorder;
};

const unmounts: (() => void)[] = [];
afterEach(() => {
  for (const unmount of unmounts.splice(0)) unmount();
});

const mountRail = async ({
  rail,
  reason,
  unlockOnAttempt = false,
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
    render: () =>
      rail === "toolbar"
        ? h(
            Toolbar,
            {
              view,
              getCommands,
              stateTick: 0,
              canUndo: true,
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
            },
          )
        : h(FormattingBar, {
            readOnly: readOnly(),
            canUndo: true,
            canRedo: true,
            currentFormatting: { indentLeft: 720 },
            onFormat: record("format"),
            onUndo: record("undo"),
            onRedo: record("redo"),
          }),
  });
  app.mount(container);
  await nextTick();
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
  return { root, recorder };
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
    "Font color",
    "Bullet List",
    "Toggle Track Changes",
    "Image Properties",
    "Borders",
    "Table options",
  ],
  "formatting-bar": ["Undo", "Bold", "Font color", "Bullet List"],
};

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
  expect(REASONS.length).toBe(3);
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
      expect({ name, kept }).toEqual({ name, kept: true });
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
    // Enter and Space belong to the focused control's own click.
    target.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Enter", bubbles: true }),
    );
    expect({
      editAttempts: recorder.editAttempts,
      actions: recorder.actions,
    }).toEqual({ editAttempts: 1, actions: [] });
  });
}

for (const rail of RAILS) {
  test(`${rail}: while editable, the same controls act and report nothing`, async () => {
    const { root: gatedRoot } = await mountRail({
      rail,
      reason: "viewing-mode",
    });
    const gatedCount = gatedControls(gatedRoot).length;
    const { root: probe } = await mountRail({ rail, reason: null });
    expect(gatedControls(probe)).toEqual([]);
    const editable = allControls(probe).filter(
      (control) =>
        !control.hasAttribute("disabled") &&
        !NON_EDIT_CONTROLS[rail].includes(controlName(control)),
    );
    // Split color buttons (apply | menu) stand in as one control.
    expect(editable.length).toBeGreaterThanOrEqual(gatedCount);

    for (let index = 0; index < editable.length; index++) {
      const { root, recorder } = await mountRail({ rail, reason: null });
      const control =
        allControls(root).filter(
          (element) =>
            !element.hasAttribute("disabled") &&
            !NON_EDIT_CONTROLS[rail].includes(controlName(element)),
        )[index] ?? panic(`Expected control ${index}`);
      const name = controlName(control);
      // happy-dom does not drive native form controls; enabled is as far as
      // they go here.
      if (control.tagName !== "BUTTON") continue;
      await activate(control);
      expect({
        name,
        ran:
          recorder.actions.length > 0 ||
          document.querySelector(POPUP_SELECTOR) !== null,
        editAttempts: recorder.editAttempts,
      }).toEqual({ name, ran: true, editAttempts: 0 });
      for (const unmount of unmounts.splice(0)) unmount();
    }
  });
}
