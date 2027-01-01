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
  test("excludes horizontal borders from the measured scrollbar width and caches inset", () => {
    const host = document.createElement("div");
    const frame = document.createElement("div");
    const scrollContainer = document.createElement("div");
    document.body.replaceChildren(host);
    host.append(frame, scrollContainer);
    Object.defineProperties(frame, {
      offsetHeight: { value: 56, configurable: true },
    });
    Object.defineProperties(scrollContainer, {
      offsetWidth: { value: 818, configurable: true },
      clientWidth: { value: 800, configurable: true },
      clientHeight: { value: 700, configurable: true },
    });
    scrollContainer.style.borderLeftWidth = "2px";
    scrollContainer.style.borderRightWidth = "2px";
    const stop = observeToolbarOverlay({ frame, host, scrollContainer });
    try {
      expect(host.style.getPropertyValue("--folio-toolbar-inset")).toBe("56px");
      expect(host.style.getPropertyValue("--folio-toolbar-scrollbar")).toBe(
        "14px",
      );
      expect(getEditorScrollInset(scrollContainer)).toBe(56);
    } finally {
      stop();
    }
    expect(getEditorScrollInset(scrollContainer)).toBe(0);
  });
});
