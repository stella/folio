import { afterEach, beforeEach, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { observeToolbarMenuEscFocus } from "./toolbarMenuEscFocus";

let releaseDom = () => {};
beforeEach(() => {
  releaseDom = acquireHarnessDom();
});
afterEach(() => {
  document.body.replaceChildren();
  releaseDom();
});

const flushMicrotasks = () =>
  new Promise<void>((resolve) => queueMicrotask(resolve));

const makeBar = () => {
  const toolbar = document.body.appendChild(document.createElement("div"));
  const editor = document.body.appendChild(document.createElement("div"));
  editor.tabIndex = 0;
  let focusCount = 0;
  const focusEditor = () => {
    focusCount += 1;
    editor.focus();
  };
  const stop = observeToolbarMenuEscFocus({ toolbar, focusEditor });
  return { toolbar, editor, getFocusCount: () => focusCount, stop };
};

const makeTrigger = (toolbar: HTMLElement, label: string) => {
  const btn = toolbar.appendChild(document.createElement("button"));
  btn.setAttribute("aria-haspopup", "menu");
  btn.setAttribute("aria-expanded", "false");
  btn.setAttribute("aria-label", label);
  return btn;
};

test("nested overflow menu: first Esc closes inner menu, second Esc closes overflow and restores focus", async () => {
  const { toolbar, editor, getFocusCount, stop } = makeBar();
  const overflow = makeTrigger(toolbar, "More formatting");
  try {
    // Mouse opens overflow; inner menu opens inside it.
    overflow.dispatchEvent(new Event("pointerdown", { bubbles: true }));
    overflow.setAttribute("aria-expanded", "true");

    // First Esc closes only the inner menu — overflow remains aria-expanded="true".
    document.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
    );
    await flushMicrotasks();
    expect(getFocusCount()).toBe(0);

    // Second Esc closes overflow itself — now focus returns to the editor.
    document.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
    );
    overflow.setAttribute("aria-expanded", "false");
    await flushMicrotasks();
    expect(getFocusCount()).toBe(1);
    expect(document.activeElement).toBe(editor);
  } finally {
    stop();
  }
});

test("stale state: after a menu closes without Esc, an expanded host toggle in the bar does not hijack a later Esc", async () => {
  const { toolbar, getFocusCount, stop } = makeBar();
  const menuBtn = makeTrigger(toolbar, "Alignment");
  const hostToggle = makeTrigger(toolbar, "Host panel");
  hostToggle.setAttribute("aria-expanded", "true");
  const findInput = document.body.appendChild(document.createElement("input"));
  try {
    // Open menuBtn by mouse, then close it by clicking outside (no Esc).
    menuBtn.dispatchEvent(new Event("pointerdown", { bubbles: true }));
    menuBtn.setAttribute("aria-expanded", "true");
    menuBtn.setAttribute("aria-expanded", "false");

    // Later, user is in a Find input and presses Esc while hostToggle is still expanded.
    findInput.focus();
    document.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
    );
    await flushMicrotasks();
    expect(getFocusCount()).toBe(0);
    expect(document.activeElement).toBe(findInput);
  } finally {
    stop();
  }
});

test("two editors on one page: Esc in one toolbar does not touch the other editor", async () => {
  const first = makeBar();
  const second = makeBar();
  const btn1 = makeTrigger(first.toolbar, "Font");
  const btn2 = makeTrigger(second.toolbar, "Font");
  try {
    btn1.dispatchEvent(new Event("pointerdown", { bubbles: true }));
    btn1.setAttribute("aria-expanded", "true");
    btn2.setAttribute("aria-expanded", "false");

    document.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
    );
    btn1.setAttribute("aria-expanded", "false");
    await flushMicrotasks();
    expect(first.getFocusCount()).toBe(1);
    expect(second.getFocusCount()).toBe(0);
  } finally {
    first.stop();
    second.stop();
  }
});

test("ignores Escape during IME composition or when already defaultPrevented", async () => {
  const { toolbar, getFocusCount, stop } = makeBar();
  const btn = makeTrigger(toolbar, "Font");
  try {
    btn.dispatchEvent(new Event("pointerdown", { bubbles: true }));
    btn.setAttribute("aria-expanded", "true");

    const composing = new KeyboardEvent("keydown", {
      key: "Escape",
      bubbles: true,
    });
    Object.defineProperty(composing, "isComposing", { value: true });
    document.dispatchEvent(composing);
    await flushMicrotasks();
    expect(getFocusCount()).toBe(0);

    const prevented = new KeyboardEvent("keydown", {
      key: "Escape",
      bubbles: true,
      cancelable: true,
    });
    prevented.preventDefault();
    document.dispatchEvent(prevented);
    await flushMicrotasks();
    expect(getFocusCount()).toBe(0);
  } finally {
    stop();
  }
});
