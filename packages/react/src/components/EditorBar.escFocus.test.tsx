import { act, useEffect, useEffectEvent, useRef } from "react";
import { createRoot } from "react-dom/client";

import { afterEach, beforeEach, expect, mock, test } from "bun:test";

import { observeToolbarMenuEscFocus } from "@stll/folio-core/controller/toolbarMenuEscFocus";

import { acquireHarnessDom } from "../../../../test/harnessDom";

let releaseDom = () => {};
beforeEach(() => {
  releaseDom = acquireHarnessDom();
});
afterEach(() => {
  document.body.replaceChildren();
  releaseDom();
});

function ToolbarHost({ onRefocusEditor }: { onRefocusEditor: () => void }) {
  const barRef = useRef<HTMLDivElement>(null);
  const refocusOnMenuEsc = useEffectEvent(() => onRefocusEditor());
  useEffect(() => {
    if (!barRef.current) return undefined;
    return observeToolbarMenuEscFocus({
      toolbar: barRef.current,
      focusEditor: refocusOnMenuEsc,
    });
  }, []);
  return (
    <div ref={barRef} role="toolbar">
      <button aria-expanded="false" aria-haspopup="menu" type="button" />
    </div>
  );
}

test("re-rendering with a new onRefocusEditor while a menu is open preserves openedBy and calls the newest callback", async () => {
  const container = document.body.appendChild(document.createElement("div"));
  const root = createRoot(container);
  const firstCallback = mock(() => {});
  const secondCallback = mock(() => {});

  await act(async () => {
    root.render(<ToolbarHost onRefocusEditor={firstCallback} />);
  });
  const btn = container.querySelector<HTMLButtonElement>("button")!;
  btn.dispatchEvent(new Event("pointerdown", { bubbles: true }));
  btn.setAttribute("aria-expanded", "true");

  // Host re-renders with a new callback identity while the menu is still open.
  await act(async () => {
    root.render(<ToolbarHost onRefocusEditor={secondCallback} />);
  });

  document.dispatchEvent(
    new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
  );
  btn.setAttribute("aria-expanded", "false");
  await new Promise<void>((resolve) => queueMicrotask(resolve));

  expect(firstCallback).not.toHaveBeenCalled();
  expect(secondCallback).toHaveBeenCalledTimes(1);

  await act(async () => {
    root.unmount();
  });
});
