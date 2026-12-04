import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act } from "react";
import { createRoot, type Root } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, afterEach, expect, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import {
  type EditorReadOnlyReason,
  READ_ONLY_REASON_MESSAGE_KEY,
  type ToolbarReadOnly,
} from "@stll/folio-core/managers/EditorModeManager";

import { DocxEditorToolbar } from "./DocxEditorToolbar";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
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
  expect(REASONS.length).toBe(3);
  expect(new Set(REASON_DESCRIPTION.values()).size).toBe(REASONS.length);
});

// The format painter arms its one-shot paint after the double-click window.
const FORMAT_PAINTER_ARM_MS = 350;

type Recorder = {
  /** Every document-changing toolbar callback that fired, by name. */
  actions: string[];
  editAttempts: number;
};

const POPUP_SELECTOR = '[role="listbox"], [role="dialog"], [role="menu"]';

const mounted: { root: Root; container: HTMLElement }[] = [];
afterEach(async () => {
  for (const { root, container } of mounted.splice(0)) {
    await act(async () => root.unmount());
    container.remove();
  }
});

// Outdent needs an indent to act on; accept/reject need an active change.
const CURRENT_FORMATTING = { indentLeft: 720 };
const ACTIVE_TRACKED_CHANGE = {
  type: "insertion",
  author: "Reviewer",
  date: null,
  heldByLock: { accept: false, reject: false },
} as const;
const DISPLAY_MODE_ITEMS = [
  { value: "all-markup", label: "All Markup" },
] as const;
const NO_AUTHORS: readonly string[] = [];
const NO_VISIBLE_AUTHORS: ReadonlySet<string> = new Set();

const toolbarReadOnly = (
  reason: EditorReadOnlyReason | null,
  recorder: Recorder,
): ToolbarReadOnly | null =>
  reason === null
    ? null
    : {
        reason,
        onEditAttempt: () => {
          recorder.editAttempts += 1;
        },
      };

const renderToolbar = async (
  reason: EditorReadOnlyReason | null,
): Promise<{ toolbar: HTMLElement; recorder: Recorder }> => {
  const recorder: Recorder = { actions: [], editAttempts: 0 };
  const record = (name: string) => () => {
    recorder.actions.push(name);
  };
  const readOnly = toolbarReadOnly(reason, recorder);
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  mounted.push({ root, container });
  await act(async () =>
    root.render(
      <IntlProvider locale="en" timeZone="UTC" messages={MESSAGES}>
        <DocxEditorToolbar
          readOnly={readOnly}
          enableShortcuts={false}
          currentFormatting={CURRENT_FORMATTING}
          onFormat={record("format")}
          onUndo={record("undo")}
          onRedo={record("redo")}
          canUndo
          canRedo
          onFormatPainter={record("formatPainter")}
          onInsertImage={record("insertImage")}
          onInsertTable={record("insertTable")}
          onInsertPageBreak={record("insertPageBreak")}
          onInsertTOC={record("insertTOC")}
          onInsertSymbol={record("insertSymbol")}
          zoom={1}
          onZoomChange={record("zoom")}
          showReviewControls
          trackChangesOn={false}
          toggleTrackChanges={record("toggleTrackChanges")}
          displayMode="all-markup"
          displayModeItems={DISPLAY_MODE_ITEMS}
          handleDisplayModeChange={record("displayMode")}
          commentsCount={0}
          showCommentsSidebar={false}
          visibleCommentAuthorCount={0}
          commentVisibilityLabel="Comments"
          allCommentAuthorsVisible
          handleAllCommentAuthorsCheckedChange={record("commentAuthors")}
          hideAllCommentAuthors={record("hideCommentAuthors")}
          commentAuthors={NO_AUTHORS}
          visibleCommentAuthorSet={NO_VISIBLE_AUTHORS}
          setCommentAuthorVisible={record("commentAuthor")}
          activeTrackedChange={ACTIVE_TRACKED_CHANGE}
          handleAcceptActiveChange={record("accept")}
          handleRejectActiveChange={record("reject")}
          handlePreviousChange={record("previousChange")}
          handleNextChange={record("nextChange")}
          outlineToggle="absent"
          onToggleOutline={record("outline")}
          commentsShown={false}
          commentCount={0}
          onToggleComments={record("comments")}
        />
      </IntlProvider>,
    ),
  );
  const toolbar =
    container.querySelector<HTMLElement>('[role="toolbar"]') ??
    panic("Expected the toolbar to mount");
  return { toolbar, recorder };
};

const gatedControls = (toolbar: HTMLElement): HTMLElement[] => [
  ...toolbar.querySelectorAll<HTMLElement>('[aria-disabled="true"]'),
];

const controlName = (control: HTMLElement): string =>
  control.getAttribute("aria-label") ??
  control.getAttribute("data-testid") ??
  panic(`Expected a named control: ${control.outerHTML}`);

/** The editable twin of a gated control: same accessible name or test id. */
const findEditableTwin = (
  toolbar: HTMLElement,
  gated: HTMLElement,
): HTMLElement => {
  const names = [
    gated.getAttribute("aria-label"),
    gated.getAttribute("data-testid"),
  ].filter((name) => name !== null);
  const matches = [...toolbar.querySelectorAll<HTMLElement>("*")].filter(
    (element) =>
      element.getAttribute("role") !== "group" &&
      names.some(
        (name) =>
          element.getAttribute("aria-label") === name ||
          element.getAttribute("data-testid") === name,
      ),
  );
  expect(matches.map(controlName)).toEqual([controlName(gated)]);
  return matches[0] ?? panic("Expected one editable twin");
};

const activate = async (control: HTMLElement) => {
  await act(async () => {
    control.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        button: 0,
        pointerType: "mouse",
      }),
    );
    control.dispatchEvent(
      new MouseEvent("mousedown", { bubbles: true, button: 0 }),
    );
    control.dispatchEvent(
      new PointerEvent("pointerup", {
        bubbles: true,
        button: 0,
        pointerType: "mouse",
      }),
    );
    control.dispatchEvent(
      new MouseEvent("mouseup", { bubbles: true, button: 0 }),
    );
    control.click();
  });
};

const popupOpened = (control: HTMLElement): boolean =>
  control.getAttribute("aria-expanded") === "true" ||
  document.querySelector(POPUP_SELECTOR) !== null;

test.each(REASONS)(
  "while read-only (%s), every edit control stays reachable and reports the attempt",
  async (reason) => {
    const description =
      REASON_DESCRIPTION.get(reason) ?? panic(`No description for ${reason}`);
    const { toolbar, recorder } = await renderToolbar(reason);
    const gated = gatedControls(toolbar);

    const names = gated.map(controlName);
    expect(names).toEqual(
      expect.arrayContaining(["Toggle Track Changes", "Undo", "Bold"]),
    );

    for (const control of gated) {
      const name = controlName(control);
      // Keyboard activation (Enter, Space) of a native button is its click.
      expect({ name, tag: control.tagName }).toEqual({ name, tag: "BUTTON" });
      expect({ name, disabled: control.hasAttribute("disabled") }).toEqual({
        name,
        disabled: false,
      });
      expect({ name, title: control.getAttribute("title") }).toEqual({
        name,
        title: description,
      });

      await act(async () => control.focus());
      expect({ name, focused: document.activeElement === control }).toEqual({
        name,
        focused: true,
      });

      recorder.editAttempts = 0;
      await activate(control);
      expect({
        name,
        editAttempts: recorder.editAttempts,
        actions: recorder.actions,
        popupOpened: popupOpened(control),
      }).toEqual({ name, editAttempts: 1, actions: [], popupOpened: false });
    }

    // Nothing deferred (the format painter's arm) fires later either.
    await act(
      () =>
        new Promise((resolve) => setTimeout(resolve, FORMAT_PAINTER_ARM_MS)),
    );
    expect(recorder.actions).toEqual([]);
  },
);

test("while editable, the same controls are enabled and run their action", async () => {
  const { toolbar: gatedToolbar } = await renderToolbar("viewing-mode");
  const gated = gatedControls(gatedToolbar);
  const { toolbar, recorder } = await renderToolbar(null);

  expect(gatedControls(toolbar)).toEqual([]);
  for (const gatedControl of gated) {
    const control = findEditableTwin(toolbar, gatedControl);
    const name = controlName(control);
    expect({ name, disabled: control.hasAttribute("disabled") }).toEqual({
      name,
      disabled: false,
    });

    // happy-dom never opens a Base UI select, so an enabled listbox trigger
    // is as far as an editable select can be driven here.
    if (control.getAttribute("aria-haspopup") === "listbox") continue;

    recorder.actions.length = 0;
    await activate(control);
    if (recorder.actions.length === 0 && !popupOpened(control)) {
      await act(
        () =>
          new Promise((resolve) => setTimeout(resolve, FORMAT_PAINTER_ARM_MS)),
      );
    }
    expect({
      name,
      ran: recorder.actions.length > 0 || popupOpened(control),
    }).toEqual({ name, ran: true });
    expect(recorder.editAttempts).toBe(0);

    // Close any popup the control opened before the next one.
    await act(async () => {
      document.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
      );
    });
  }
});
