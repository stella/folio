import { afterAll, beforeAll, describe, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { getEditorScrollInset } from "../paged-layout/editorScrollRoot";
import { observeToolbarOverlay } from "./observeToolbarOverlay";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

describe("observeToolbarOverlay", () => {
  test("measures the scrollbar and the height the toolbar covers until it stops", () => {
    const host = document.createElement("div");
    const frame = document.createElement("div");
    const scrollContainer = document.createElement("div");
    document.body.replaceChildren(host);
    host.append(frame, scrollContainer);
    Object.defineProperties(frame, {
      offsetHeight: { value: 56, configurable: true },
    });
    Object.defineProperties(scrollContainer, {
      offsetWidth: { value: 814, configurable: true },
      clientWidth: { value: 800, configurable: true },
      clientHeight: { value: 700, configurable: true },
    });
    const sides = () =>
      ["left", "right"].map((side) =>
        host.style.getPropertyValue(`--folio-toolbar-scrollbar-${side}`),
      );
    const observe = () =>
      observeToolbarOverlay({ frame, host, scrollContainer });
    let stop = observe();
    try {
      expect(host.style.getPropertyValue("--folio-toolbar-inset")).toBe("56px");
      expect(sides()).toEqual(["0px", "14px"]);
      expect(getEditorScrollInset(scrollContainer)).toBe(56);
    } finally {
      stop();
    }
    expect(getEditorScrollInset(scrollContainer)).toBe(0);
    expect(sides()).toEqual(["", ""]);
    // A scrollbar at the left pushes the content, whatever the direction.
    Object.defineProperty(scrollContainer, "clientLeft", { value: 14 });
    stop = observe();
    expect(sides()).toEqual(["14px", "0px"]);
    stop();
  });
});
