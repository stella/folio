import { panic } from "better-result";
import { expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../layout-engine/measure/measureProvider";
import { testPageFields } from "./__tests__/testPageFields";
import { bindListMarkerActions } from "./listMarkerActions";
import { renderParagraphFragment } from "./renderParagraph";

function paint(paraId: string) {
  return renderParagraphFragment(
    {
      kind: "paragraph",
      blockId: "p1",
      x: 0,
      y: 0,
      width: 400,
      height: 14,
      fromLine: 0,
      toLine: 1,
    },
    {
      kind: "paragraph",
      id: "p1",
      paraId,
      runs: [{ kind: "text", text: "Item" }],
      attrs: { listMarker: "1.", indent: { left: 48, hanging: 24 } },
    },
    {
      kind: "paragraph",
      lines: [
        {
          fromRun: 0,
          fromChar: 0,
          toRun: 0,
          toChar: 4,
          width: 40,
          ascent: 10,
          descent: 3,
          lineHeight: 14,
        },
      ],
      totalHeight: 14,
    },
    { ...testPageFields(), section: "body" },
    { document },
  );
}

test("marker actions use the painted paragraph id for pointer and keyboard input across repaints", async () => {
  const release = acquireHarnessDom();
  const installed = getMeasureProvider();
  try {
    setMeasureProvider({ ...installed, measureTextWidth: () => 10 });
    const root = document.createElement("div");
    document.body.append(root);
    root.append(paint("12345678"), paint("00000001"));
    const calls: string[] = [];
    const unbind = bindListMarkerActions(root, (paraId) =>
      paraId === "00000001"
        ? undefined
        : {
            label: "Complete item",
            pressed: false,
            activate: (id) => calls.push(id),
          },
    );
    const button = () =>
      root.querySelector<HTMLElement>('[role="button"]') ??
      panic("No marker button");
    expect(root.querySelectorAll('[role="button"]').length).toBe(1);
    const first = button();
    expect(first.tabIndex).toBe(0);
    expect(first.getAttribute("aria-pressed")).toBe("false");
    expect(first.getAttribute("aria-label")).toBe("Complete item");
    first.click();
    for (const key of ["Enter", " ", "ArrowUp"])
      first.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true }));
    expect(calls).toEqual(["12345678", "12345678", "12345678"]);
    await new Promise<void>((resolve) => {
      const observer = new MutationObserver(() => {
        observer.disconnect();
        resolve();
      });
      observer.observe(root, {
        attributes: true,
        attributeFilter: ["role"],
        subtree: true,
      });
      root.replaceChildren(paint("00000002"));
    });
    first.click();
    button().click();
    expect(calls).toEqual(["12345678", "12345678", "12345678", "00000002"]);
    const last = button();
    unbind();
    expect(last.hasAttribute("role")).toBe(false);
    last.click();
    expect(calls).toHaveLength(4);
    root.setAttribute("aria-hidden", "true");
    const controls = document.createElement("div");
    let pressed = false;
    const stop = bindListMarkerActions(
      root,
      (paraId) => ({
        label: paraId,
        pressed,
        activate: () => {
          pressed = !pressed;
        },
      }),
      controls,
    );
    expect(root.querySelector('[tabindex="0"]')).toBeNull();
    const external =
      controls.querySelector("button") ??
      panic("Missing accessible marker control.");
    external.click();
    expect(external.getAttribute("aria-pressed")).toBe("true");
    const paragraph =
      root.querySelector<HTMLElement>("[data-para-id]") ??
      panic("Missing paragraph.");
    await new Promise<void>((resolve) => {
      const observer = new MutationObserver(() => {
        observer.disconnect();
        resolve();
      });
      observer.observe(controls, { childList: true });
      paragraph.dataset["paraId"] = "00000003";
    });
    expect(controls.textContent).toBe("00000003");
    stop();
    expect(controls.childElementCount).toBe(0);

    root.remove();
  } finally {
    setMeasureProvider(installed);
    release();
  }
});
