import { compileScript, parse } from "@vue/compiler-sfc";
import { panic } from "better-result";
import { plugin } from "bun";
import { afterAll, expect, test } from "bun:test";

import {
  type EditorReadOnlyReason,
  READ_ONLY_REASON_MESSAGE_KEY,
  type ToolbarReadOnly,
} from "@stll/folio-core/managers/EditorModeManager";

import { acquireHarnessDom } from "../../../../test/harnessDom";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

plugin({
  name: "review-controls-sfc-test",
  setup(build) {
    build.onLoad(
      { filter: /\/packages\/vue\/src\/.*\.vue$/ },
      async ({ path }) => {
        const { descriptor } = parse(await Bun.file(path).text(), {
          filename: path,
        });
        const compiled = compileScript(descriptor, {
          id: path,
          inlineTemplate: true,
        });
        return { contents: compiled.content, loader: "ts" };
      },
    );
  },
});

const { createApp, h, nextTick } = await import("vue");
const { default: ReviewControls } = await import("./ReviewControls.vue");

const isReason = (value: string): value is EditorReadOnlyReason =>
  Object.hasOwn(READ_ONLY_REASON_MESSAGE_KEY, value);
const REASONS = Object.keys(READ_ONLY_REASON_MESSAGE_KEY).filter(isReason);

type Mounted = {
  toggle: HTMLButtonElement;
  toggled: () => number;
  unmount: () => void;
};

const mountControls = async (
  readOnly: ToolbarReadOnly | null,
): Promise<Mounted> => {
  const container = document.createElement("div");
  document.body.append(container);
  let toggles = 0;
  const app = createApp({
    render: () =>
      h(ReviewControls, {
        trackChangesOn: false,
        displayMode: "all-markup",
        readOnly,
        onToggleTrackChanges: () => {
          toggles += 1;
        },
      }),
  });
  app.mount(container);
  await nextTick();
  const toggle =
    container.querySelector<HTMLButtonElement>(".review-controls__toggle") ??
    panic("Expected the track-changes toggle to mount");
  return {
    toggle,
    toggled: () => toggles,
    unmount: () => {
      app.unmount();
      container.remove();
    },
  };
};

test("while read-only, the track-changes toggle stays reachable and reports the attempt", async () => {
  const titles = new Set<string>();
  for (const reason of REASONS) {
    let attempts = 0;
    const { toggle, toggled, unmount } = await mountControls({
      reason,
      onEditAttempt: () => {
        attempts += 1;
      },
    });
    try {
      expect({ reason, disabled: toggle.hasAttribute("disabled") }).toEqual({
        reason,
        disabled: false,
      });
      expect(toggle.getAttribute("aria-disabled")).toBe("true");
      // The tooltip keeps the control's name and ends with the reason.
      const [name, reasonText] = (toggle.getAttribute("title") ?? "").split(
        "\n",
      );
      expect(name).toBe(toggle.getAttribute("aria-label") ?? "");
      expect(reasonText ?? "").not.toBe("");
      titles.add(reasonText ?? "");

      toggle.focus();
      expect(document.activeElement).toBe(toggle);

      toggle.click();
      // A double-click's second click is the same press.
      toggle.dispatchEvent(
        new MouseEvent("click", { bubbles: true, cancelable: true, detail: 2 }),
      );
      await nextTick();
      expect({ reason, attempts, toggled: toggled() }).toEqual({
        reason,
        attempts: 1,
        toggled: 0,
      });
    } finally {
      unmount();
    }
  }
  expect(titles.size).toBe(REASONS.length);
});

test("while editable, the track-changes toggle toggles", async () => {
  const { toggle, toggled, unmount } = await mountControls(null);
  try {
    expect(toggle.hasAttribute("aria-disabled")).toBe(false);
    toggle.click();
    await nextTick();
    expect(toggled()).toBe(1);
  } finally {
    unmount();
  }
});
