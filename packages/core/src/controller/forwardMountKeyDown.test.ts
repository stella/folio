import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import type { EditorView } from "prosemirror-view";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { forwardMountKeyDown, forwardMountPaste } from "./forwardMountKeyDown";

describe("forwardMountKeyDown", () => {
  let releaseDom: (() => void) | undefined;

  beforeAll(() => {
    releaseDom = acquireHarnessDom();
  });

  afterAll(() => {
    releaseDom?.();
  });

  test("runs handleDOMEvents.keydown before handleKeyDown and stops when it handles the event", () => {
    const dom = document.createElement("div");
    const outer = document.createElement("div");
    document.body.append(dom, outer);

    const calls: string[] = [];
    const stubView = {
      dom,
      focus: () => calls.push("focus"),
      someProp: (name: string, fn: (value: unknown) => unknown): unknown => {
        if (name === "handleDOMEvents") {
          return fn({
            keydown: (_v: EditorView, e: KeyboardEvent) => {
              calls.push(`dom:${e.key}`);
              e.preventDefault();
              return true;
            },
          });
        }
        if (name === "handleKeyDown") {
          return fn((_v: EditorView, e: KeyboardEvent) => {
            calls.push(`keymap:${e.key}`);
            return true;
          });
        }
        return undefined;
      },
    };

    try {
      const event = new KeyboardEvent("keydown", {
        key: "Delete",
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      });
      Object.defineProperty(event, "target", { value: outer });

      const handled = forwardMountKeyDown({
        // SAFETY: minimal EditorView stub exercising only focus, dom, and someProp.
        // oxlint-disable-next-line typescript/no-unsafe-type-assertion -- unit stub for EditorView
        view: stubView as unknown as EditorView,
        event,
      });

      expect(handled).toBe(true);
      expect(calls).toEqual(["focus", "dom:Delete"]);
      expect(event.defaultPrevented).toBe(true);
    } finally {
      dom.remove();
      outer.remove();
    }
  });

  test("falls through to handleKeyDown when handleDOMEvents.keydown returns false", () => {
    const dom = document.createElement("div");
    const outer = document.createElement("div");
    document.body.append(dom, outer);

    const calls: string[] = [];
    const stubView = {
      dom,
      focus: () => calls.push("focus"),
      someProp: (name: string, fn: (value: unknown) => unknown): unknown => {
        if (name === "handleDOMEvents") {
          return fn({
            keydown: () => {
              calls.push("dom:pass");
              return false;
            },
          });
        }
        if (name === "handleKeyDown") {
          return fn((_v: EditorView, e: KeyboardEvent) => {
            calls.push(`keymap:${e.key}`);
            return true;
          });
        }
        return undefined;
      },
    };

    try {
      const event = new KeyboardEvent("keydown", {
        key: "Enter",
        bubbles: true,
        cancelable: true,
      });
      Object.defineProperty(event, "target", { value: outer });

      const handled = forwardMountKeyDown({
        // SAFETY: minimal EditorView stub exercising only focus, dom, and someProp.
        // oxlint-disable-next-line typescript/no-unsafe-type-assertion -- unit stub for EditorView
        view: stubView as unknown as EditorView,
        event,
      });

      expect(handled).toBe(true);
      expect(calls).toEqual(["focus", "dom:pass", "keymap:Enter"]);
      expect(event.defaultPrevented).toBe(true);
    } finally {
      dom.remove();
      outer.remove();
    }
  });
});

describe("forwardMountPaste", () => {
  let releaseDom: (() => void) | undefined;

  beforeAll(() => {
    releaseDom = acquireHarnessDom();
  });

  afterAll(() => {
    releaseDom?.();
  });

  const pasteInto = (html: string) => {
    const root = document.createElement("div");
    root.innerHTML = html;
    document.body.append(root);
    const dom = root.querySelector("[data-view]");
    const target = root.querySelector("[data-target]");
    let received = 0;
    dom?.addEventListener("paste", () => {
      received += 1;
    });
    const view = { dom, focus: () => {} };
    const event = new ClipboardEvent("paste", {
      bubbles: true,
      cancelable: true,
    });
    Object.defineProperty(event, "target", { value: target });
    // SAFETY: the function reads only dom and focus.
    // oxlint-disable-next-line typescript/no-unsafe-type-assertion -- unit stub for EditorView
    forwardMountPaste(view as unknown as EditorView, event);
    root.remove();
    return { received, stopped: event.defaultPrevented };
  };

  test.each([
    ["the pages", "<div data-target></div><div data-view></div>"],
    [
      "the pages of an editor shown in a dialog",
      "<div role='dialog'><div data-target></div><div data-view></div></div>",
    ],
  ])("a paste into %s reaches the view once", (_name, html) => {
    expect(pasteInto(html)).toEqual({ received: 1, stopped: true });
  });

  test.each([
    [
      "a dialog",
      "<div role='dialog'><p data-target></p></div><div data-view></div>",
    ],
    [
      "another editable element",
      "<div contenteditable=''><p data-target></p></div><div data-view></div>",
    ],
    [
      "a header",
      "<div data-hf-r-id='rId1'><p data-target></p></div><div data-view></div>",
    ],
    ["the view itself", "<div data-view><p data-target></p></div>"],
  ])("a paste into %s is left alone", (_name, html) => {
    expect(pasteInto(html)).toEqual({ received: 0, stopped: false });
  });
});
