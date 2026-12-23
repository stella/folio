import { afterAll, beforeAll, describe, expect, test } from "bun:test";
import type { EditorView } from "prosemirror-view";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { forwardMountKeyDown } from "./forwardMountKeyDown";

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
