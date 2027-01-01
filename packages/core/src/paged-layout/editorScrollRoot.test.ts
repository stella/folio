import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { afterAll, describe, expect, test } from "bun:test";

import {
  armOverlayCaretReveal,
  getEditorScrollInset,
  getEditorScrollRoot,
  getEditorViewport,
  getEditorVisibleBounds,
  revealCaretBelowOverlay,
  scrollEditorBy,
  scrollEditorElementIntoView,
  scrollEditorTo,
  setEditorScrollInset,
} from "./editorScrollRoot";

afterAll(() => GlobalRegistrator.unregister());

const fixture = () => {
  const host = document.createElement("div");
  const root = document.createElement("div");
  root.setAttribute("data-folio-scroll", "");
  const viewport = document.createElement("div");
  const target = document.createElement("div");
  document.body.replaceChildren(host);
  host.append(root);
  root.append(viewport);
  viewport.append(target);
  Object.defineProperties(root, {
    clientTop: { value: 2, configurable: true },
    clientHeight: { value: 300, configurable: true },
    clientWidth: { value: 800, configurable: true },
  });
  root.getBoundingClientRect = () => new DOMRect(0, 100, 800, 304);
  target.getBoundingClientRect = () => new DOMRect(0, 702, 400, 40);
  host.scrollTop = 77;
  root.scrollTop = 200;
  return { host, root, viewport, target };
};

describe("editor scroll root ownership", () => {
  test("resolves the same marked root from every descendant even without overflow", () => {
    const { root, viewport, target } = fixture();
    for (const element of [root, viewport, target]) {
      expect(getEditorScrollRoot(element)).toBe(root);
    }
    expect(getEditorScrollRoot(null)).toBeNull();
    expect(getEditorScrollRoot(document.createElement("div"))).toBeNull();
  });

  test("absolute and relative scroll writes move only the editor root", () => {
    const { root, host, target, viewport } = fixture();
    scrollEditorTo(target, { top: 450, left: 25, behavior: "instant" });
    scrollEditorBy(viewport, 12);
    expect(root.scrollTop).toBe(462);
    expect(root.scrollLeft).toBe(25);
    expect(viewport.scrollTop).toBe(0);
    expect(host.scrollTop).toBe(77);
  });

  test("alignment stays in root pixels across target scale and scroll offsets", () => {
    for (const scrollTop of [0, 200, 1000]) {
      for (const scale of [0.5, 1, 2]) {
        for (const block of ["start", "center", "end", "nearest"] as const) {
          const { root, host, viewport, target } = fixture();
          root.scrollTop = scrollTop;
          target.getBoundingClientRect = () =>
            new DOMRect(0, 702, 400, 40 * scale);
          scrollEditorElementIntoView(target, {
            block,
            margin: 24,
            behavior: "instant",
          });
          const expected = {
            start: scrollTop + 600 - 24,
            center: scrollTop + 600 - (300 - 40 * scale) / 2,
            end: scrollTop + 600 + 40 * scale - 300 + 24,
            nearest: scrollTop + 600 + 40 * scale - 300 + 24,
          };
          expect(root.scrollTop).toBe(expected[block]);
          expect(host.scrollTop).toBe(77);
          expect(viewport.scrollTop).toBe(0);
        }
      }
    }
  });

  test("a target lands below the part of the root that floating chrome covers", () => {
    const inset = 60;
    for (const block of ["start", "center", "end", "nearest"] as const) {
      for (const offset of [-500, 0, 70, 700]) {
        const { root, target } = fixture();
        root.setAttribute("data-folio-toolbar-overlay", "");
        root.style.scrollPaddingTop = `${inset}px`;
        root.scrollTop = 1000;
        const visibleTop = 102;
        target.getBoundingClientRect = () =>
          new DOMRect(0, visibleTop + offset, 400, 40);
        scrollEditorElementIntoView(target, { block, behavior: "instant" });
        const landed = offset - (root.scrollTop - 1000);
        expect(landed).toBeGreaterThanOrEqual(inset);
        expect(landed + 40).toBeLessThanOrEqual(300);
        if (block === "start") expect(landed).toBe(inset);
        if (block === "center") expect(landed + 20).toBe((inset + 300) / 2);
      }
    }
  });

  // The asked edge wins, as in the browser's own scrolling: a target taller
  // than the visible part is cut where it would be in a shorter root.
  test("covered height acts as a root that much shorter, for every alignment", () => {
    const inset = 60;
    const land = (
      block: "start" | "center" | "end" | "nearest",
      size: number,
      offset: number,
      covered: number,
    ) => {
      const { root, target } = fixture();
      const visibleHeight = 240;
      Object.defineProperty(root, "clientHeight", {
        value: visibleHeight + covered,
      });
      root.setAttribute("data-folio-toolbar-overlay", "");
      root.style.scrollPaddingTop = `${covered}px`;
      root.scrollTop = 2000;
      target.getBoundingClientRect = () =>
        new DOMRect(0, 102 + covered + offset, 400, size);
      scrollEditorElementIntoView(target, {
        block,
        margin: 8,
        behavior: "instant",
      });
      return offset - (root.scrollTop - 2000);
    };
    for (const block of ["start", "center", "end", "nearest"] as const) {
      for (const size of [0, 40, 224, 240, 300, 900]) {
        for (const offset of [-700, -20, 0, 100, 239, 700]) {
          expect(land(block, size, offset, inset)).toBe(
            land(block, size, offset, 0),
          );
        }
      }
    }
  });

  test("the visible bounds start below the covered part", () => {
    const { root } = fixture();
    expect(getEditorVisibleBounds(root)).toEqual({ top: 100, bottom: 404 });
    root.setAttribute("data-folio-toolbar-overlay", "");
    root.style.scrollPaddingTop = "60px";
    expect(getEditorVisibleBounds(root)).toEqual({ top: 160, bottom: 404 });
  });

  test("nearest leaves an already visible target and all ancestors still", () => {
    const { root, host, target } = fixture();
    target.getBoundingClientRect = () => new DOMRect(0, 160, 400, 40);
    scrollEditorElementIntoView(target, {
      block: "nearest",
      margin: 40,
      behavior: "instant",
    });
    expect(root.scrollTop).toBe(200);
    expect(host.scrollTop).toBe(77);
  });

  test("horizontal nearest moves only the root and preserves oversized intersections", () => {
    for (const [left, width, expected] of [
      [850, 100, 175],
      [-50, 100, 0],
      [-50, 900, 25],
      [850, 900, 875],
    ] as const) {
      const { root, host, viewport, target } = fixture();
      root.scrollLeft = 25;
      target.getBoundingClientRect = () => new DOMRect(left, 160, width, 40);
      scrollEditorElementIntoView(target, {
        block: "nearest",
        behavior: "instant",
      });
      expect(root.scrollLeft).toBe(expected);
      expect(host.scrollTop).toBe(77);
      expect(viewport.scrollLeft).toBe(0);
    }
  });

  test("nearest preserves a target spanning both visible vertical edges", () => {
    const { root, target } = fixture();
    target.getBoundingClientRect = () => new DOMRect(0, 50, 400, 500);
    scrollEditorElementIntoView(target, {
      block: "nearest",
      margin: 40,
      behavior: "instant",
    });
    expect(root.scrollTop).toBe(200);
  });

  test("unmarked hosts cannot become scroll targets", () => {
    const { host, root, target } = fixture();
    root.removeAttribute("data-folio-scroll");
    scrollEditorTo(target, { top: 500 });
    scrollEditorBy(target, 100);
    scrollEditorElementIntoView(target);
    expect(root.scrollTop).toBe(200);
    expect(host.scrollTop).toBe(77);
  });

  test("clamps inset >= clientHeight so viewport height is non-negative and bounds are not inverted", () => {
    const { root, target } = fixture();
    Object.defineProperty(root, "clientHeight", {
      value: 40,
      configurable: true,
    });
    root.getBoundingClientRect = () => new DOMRect(0, 100, 800, 44);
    root.setAttribute("data-folio-toolbar-overlay", "");
    root.style.scrollPaddingTop = "64px";
    expect(getEditorViewport(root).height).toBeGreaterThanOrEqual(0);
    const bounds = getEditorVisibleBounds(root);
    expect(bounds.top).toBeLessThanOrEqual(bounds.bottom);

    Object.defineProperty(root, "clientHeight", {
      value: 100,
      configurable: true,
    });
    root.style.scrollPaddingTop = "60px";
    root.scrollTop = 500;
    target.getBoundingClientRect = () => new DOMRect(0, 122, 400, 20);
    scrollEditorElementIntoView(target, {
      block: "nearest",
      margin: 25,
      behavior: "instant",
    });
    const landedTop = 20 - (root.scrollTop - 500);
    expect(landedTop).toBeGreaterThanOrEqual(60);
  });

  test("resolves percentage scroll-padding-top against clientHeight", () => {
    const { root } = fixture();
    Object.defineProperty(root, "clientHeight", {
      value: 800,
      configurable: true,
    });
    root.setAttribute("data-folio-toolbar-overlay", "");
    root.style.scrollPaddingTop = "10%";
    expect(getEditorScrollInset(root)).toBe(80);
  });

  test("row mode ignores host scroll-padding-top and avoids getComputedStyle", () => {
    const { root } = fixture();
    root.style.scrollPaddingTop = "40px";
    const original = window.getComputedStyle;
    let calls = 0;
    window.getComputedStyle = ((
      ...args: Parameters<typeof getComputedStyle>
    ) => {
      calls += 1;
      return original(...args);
    }) as typeof getComputedStyle;
    try {
      expect(getEditorScrollInset(root)).toBe(0);
      expect(getEditorViewport(root).height).toBe(300);
      expect(getEditorVisibleBounds(root)).toEqual({ top: 100, bottom: 404 });
      expect(calls).toBe(0);
    } finally {
      window.getComputedStyle = original;
    }
  });

  test("revealCaretBelowOverlay reveals on first armed call and ignores unarmed remote edits", () => {
    const { host, root, target } = fixture();
    setEditorScrollInset(root, 60, host);
    root.scrollTop = 500;
    // Without local arming (e.g. remote colleague edit or manual scroll): no jump.
    expect(
      revealCaretBelowOverlay(target, { left: 100, top: 120, height: 18 }),
    ).toBe(false);
    expect(root.scrollTop).toBe(500);
    // First armed call reveals a caret sitting behind the bar immediately.
    armOverlayCaretReveal(host);
    expect(
      revealCaretBelowOverlay(target, { left: 100, top: 120, height: 18 }),
    ).toBe(true);
    expect(root.scrollTop).toBeLessThan(500);
    // One-shot: a subsequent unarmed update does not jump again.
    const settled = root.scrollTop;
    expect(
      revealCaretBelowOverlay(target, { left: 100, top: 120, height: 18 }),
    ).toBe(false);
    expect(root.scrollTop).toBe(settled);
    setEditorScrollInset(root, null, host);
  });
});
