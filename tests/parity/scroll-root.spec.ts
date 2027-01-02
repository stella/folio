import { test } from "@playwright/test";
import type { Page } from "@playwright/test";

import {
  PAGED_SCROLL_NAVIGATION_CASES,
  SCROLL_NAVIGATION_CASES,
  SCROLL_TARGET_PARA_ID,
  SCROLL_TARGET_TEXT,
} from "../../packages/playground/src/scrollParityBridge";
import { buildScrollRootDocument } from "../support/scrollRootDocument";
import {
  ensureLiveView,
  expect,
  forEachAdapter,
  isWebKit,
  openCanonicalEditor,
} from "./parity-fixture";
import type { AdapterFixture } from "./parity-fixture";
import { PLAYGROUND_HOSTS } from "./playgroundHosts";

// The former React-only assertion used toBeVisible(), which accepts elements
// outside an overflow viewport. Assert actual viewport overlap and scrollTop:
// scrolling the non-overflowing pages viewport cannot satisfy this oracle.
for (const handle of ["document", "paged"] as const) {
  forEachAdapter(
    `scrollToPage(3) moves the real scroll root through the ${handle} ref`,
    async (adapter, { page }) => {
      await openScrollFixture(page, adapter);
      expect(
        await page.evaluate(() => window.__folioParity?.getTotalPages()),
      ).toBeGreaterThan(2);
      const before = await page.evaluate(() =>
        window.__folioParity?.readScrollViewport(3),
      );
      expect(before).not.toBeNull();
      expect(before?.rootMatches).toBe(true);
      expect(before?.scrollHeight).toBeGreaterThan(before?.clientHeight ?? 0);
      expect(before?.pageTop).toBeGreaterThan(before?.viewportBottom ?? 0);
      expect(
        await page.evaluate(
          (apiHandle) => window.__folioParity?.scrollToPage(3, apiHandle),
          handle,
        ),
      ).toBe(true);
      await expect(async () => {
        const after = await page.evaluate(() =>
          window.__folioParity?.readScrollViewport(3),
        );
        expect(after?.scrollTop).toBeGreaterThan(before?.scrollTop ?? 0);
        expect(after?.pageTop).toBeLessThan(after?.viewportBottom ?? 0);
        expect(after?.pageBottom).toBeGreaterThan(after?.viewportTop ?? 0);
      }).toPass({ timeout: 5_000 });
    },
  );
}

const TOOLBAR_PLACEMENTS = ["row", "overlay"] as const;
type ScrollFixtureOptions = {
  readyScroll?: boolean;
  toolbar?: (typeof TOOLBAR_PLACEMENTS)[number];
} & Parameters<typeof buildScrollRootDocument>[0];

const openScrollFixture = async (
  page: Page,
  adapter: AdapterFixture,
  {
    readyScroll = false,
    toolbar = "row",
    ...target
  }: ScrollFixtureOptions = {},
) => {
  const bytes = await buildScrollRootDocument(target);
  await page.route("**/fixtures/scroll-root.docx", (route) =>
    route.fulfill({
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      body: Buffer.from(bytes),
    }),
  );
  // Both hosts must be shorter than a page. Outer host scrolling also catches
  // scrollIntoView accidentally propagating to ancestors of the editor root.
  await page.setViewportSize({ width: 1280, height: 600 });
  await page.emulateMedia({ reducedMotion: "reduce" });
  await openCanonicalEditor(
    page,
    adapter,
    `scroll-root.docx&toolbar=${toolbar}${readyScroll ? "&readyScroll=500" : ""}`,
  );
  await ensureLiveView(page);
  expect(await toolbarOverlayBottom(page)).toEqual(
    toolbar === "overlay" ? expect.any(Number) : null,
  );
  await page.evaluate(() => {
    document.documentElement.style.height = "2200px";
    window.scrollTo({ top: 120, behavior: "instant" });
  });
  expect(await page.evaluate(() => window.scrollY)).toBe(120);
};

/** Where the page comes out from under a floating toolbar and the ruler. */
const toolbarOverlayBottom = async (page: Page): Promise<number | null> =>
  await page.evaluate(() => {
    const toolbar = document.querySelector(".folio-toolbar-overlay");
    const ruler = document.querySelector(
      '[data-testid="folio-horizontal-ruler"]',
    );
    if (!toolbar) return null;
    if (!ruler) throw new TypeError("The ruler is missing");
    return Math.max(
      toolbar.getBoundingClientRect().bottom,
      ruler.getBoundingClientRect().bottom,
    );
  });

/**
 * Navigation that, in WebKit, also scrolls the page around the editor back to
 * its top. The editor itself lands on the target. A case that starts to keep
 * the host page in place turns red here: take it off the list.
 */
const WEBKIT_SCROLLS_HOST_PAGE: ReadonlySet<string> = new Set([
  "row vue scrollToPage",
  "row vue scrollToParaId",
  "row vue scrollToAIEditOperation",
  "row vue scrollToBlock",
  "row vue scrollToSuggestion",
  "row vue scrollToContentControl",
  "row vue showInDocument",
  "paged row vue scrollToPosition",
  "row vue page not painted",
  "row react scrollToAIEditOperation",
  "row react scrollToBlock",
  "row react scrollToSuggestion",
  "overlay react scrollToAIEditOperation",
  "overlay react scrollToSuggestion",
]);

const expectHostPageScrollInWebKit = (page: Page, navigation: string) =>
  test.fail(
    isWebKit(page) && WEBKIT_SCROLLS_HOST_PAGE.has(navigation),
    "WebKit scrolls the host page to its top along with the editor",
  );

const expectTargetInScrollRoot = async (
  page: Page,
  method?: keyof typeof SCROLL_NAVIGATION_CASES,
) => {
  await expect(async () => {
    const state = await page.evaluate(
      (api) => window.__folioScrollParity?.readTarget(api),
      method,
    );
    expect(state).not.toBeNull();
    expect(state?.scrollTop).toBeGreaterThan(0);
    expect(state?.top).toBeGreaterThanOrEqual(state?.viewportTop ?? Infinity);
    expect(state?.top).toBeGreaterThanOrEqual(
      (await toolbarOverlayBottom(page)) ?? -Infinity,
    );
    expect(state?.top).toBeLessThan(state?.viewportBottom ?? -Infinity);
    expect(state?.bottom).toBeLessThanOrEqual(
      state?.viewportBottom ?? -Infinity,
    );
    expect(await page.evaluate(() => window.scrollY)).toBe(120);
  }).toPass({ timeout: 5_000 });
};

for (const toolbar of TOOLBAR_PLACEMENTS)
  for (const { method } of Object.values(SCROLL_NAVIGATION_CASES)) {
    forEachAdapter(
      `public ${method} reveals its target in the scroll root (toolbar ${toolbar})`,
      async (adapter, { page }) => {
        expectHostPageScrollInWebKit(
          page,
          `${toolbar} ${adapter.name} ${method}`,
        );
        await openScrollFixture(page, adapter, { toolbar });
        if (method === "scrollToSuggestion") {
          expect(
            await page.evaluate(() =>
              window.__folioScrollParity?.prepareSuggestion(),
            ),
          ).toBe(true);
          await page.evaluate(
            () =>
              new Promise<void>((resolve) =>
                requestAnimationFrame(() =>
                  requestAnimationFrame(() => resolve()),
                ),
              ),
          );
        }
        const before = await page.evaluate(
          (api) => window.__folioScrollParity?.readTarget(api),
          method,
        );
        expect(before?.scrollTop).toBe(0);
        expect(before?.top).toBeGreaterThan(before?.viewportBottom ?? Infinity);
        expect(
          await page.evaluate(
            (api) => window.__folioScrollParity?.navigate(api),
            method,
          ),
        ).toBe(true);
        await expectTargetInScrollRoot(page, method);
        // From below, the target arrives at the top edge, where a floating
        // toolbar would cover it.
        await page.evaluate(() => {
          const root = document.querySelector("[data-folio-scroll]");
          root?.scrollTo({ top: root.scrollHeight, behavior: "instant" });
        });
        await page.evaluate(
          (api) => window.__folioScrollParity?.navigate(api),
          method,
        );
        await expectTargetInScrollRoot(page, method);
      },
    );
  }

// Only the pages near the viewport are painted: a paragraph on a far page is
// found in the document, and scrolling to it paints its page.
forEachAdapter(
  "scrollToParaId reveals a paragraph on a page not painted yet",
  async (adapter, { page }) => {
    expectHostPageScrollInWebKit(page, `row ${adapter.name} page not painted`);
    await openScrollFixture(page, adapter, { fillerPages: 30 });
    expect(
      await page.evaluate(
        (paraId) =>
          document.querySelector(`.layout-paragraph[data-para-id="${paraId}"]`),
        SCROLL_TARGET_PARA_ID,
      ),
    ).toBeNull();
    expect(
      await page.evaluate(() =>
        window.__folioScrollParity?.navigate("scrollToParaId"),
      ),
    ).toBe(true);
    await expectTargetInScrollRoot(page, "scrollToParaId");
  },
);

for (const toolbar of TOOLBAR_PLACEMENTS)
  for (const { method } of Object.values(PAGED_SCROLL_NAVIGATION_CASES)) {
    forEachAdapter(
      `paged ${method} reveals page-three target in the scroll root (toolbar ${toolbar})`,
      async (adapter, { page }) => {
        expectHostPageScrollInWebKit(
          page,
          `paged ${toolbar} ${adapter.name} ${method}`,
        );
        await openScrollFixture(page, adapter, { toolbar });
        expect(
          await page.evaluate(
            (api) => window.__folioScrollParity?.navigatePaged(api),
            method,
          ),
        ).toBe(true);
        await expectTargetInScrollRoot(page);
      },
    );
  }

forEachAdapter(
  "host scroll in onEditorViewReady survives document readiness",
  async (adapter, { page }) => {
    await openScrollFixture(page, adapter, { readyScroll: true });
    const before = await page.evaluate(() =>
      window.__folioScrollParity?.readReady(),
    );
    if (adapter.name === "vue") {
      // Vue creates a new view during a buffer reload. Preserved pages let the
      // host's real callback set a nonzero scroll position before readiness.
      expect(
        await page.evaluate(() => window.__folioScrollParity?.reloadForReady()),
      ).toBe(true);
      await ensureLiveView(page);
    }
    // React buffer reload updates the same EditorView and emits no new view
    // lifecycle signal. openScrollFixture creates its first lazy view only
    // after pages are painted, which is the real host callback sequence.
    const ready = await page.evaluate(() =>
      window.__folioScrollParity?.readReady(),
    );
    if (adapter.name === "vue") {
      expect(ready?.count).toBeGreaterThan(before?.count ?? 0);
    } else {
      expect(ready?.count).toBe(1);
    }
    expect(ready?.appliedTop).toBe(500);
    expect(ready?.scrollTop).toBe(500);
    // Wait across the paint that previously reset the callback's scroll request.
    await page.evaluate(
      () =>
        new Promise<void>((resolve) =>
          requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
        ),
    );
    expect(
      (await page.evaluate(() => window.__folioScrollParity?.readReady()))
        ?.scrollTop,
    ).toBe(500);
  },
);

// React exposes onEditorViewReady; it has no Vue-style `ready` event.
test("host scroll in Vue ready event survives the next paint [vue]", async ({
  page,
}) => {
  const adapter = {
    name: "vue",
    baseUrl: PLAYGROUND_HOSTS.vue,
  } as const;
  const bytes = await buildScrollRootDocument();
  await page.route("**/fixtures/scroll-root.docx", (route) =>
    route.fulfill({
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      body: Buffer.from(bytes),
    }),
  );
  await page.setViewportSize({ width: 1280, height: 600 });
  await openCanonicalEditor(page, adapter, "scroll-root.docx&readyEventScroll");
  await ensureLiveView(page);
  const before = await page.evaluate(() =>
    window.__folioScrollParity?.readReady(),
  );
  expect(
    await page.evaluate(() => window.__folioScrollParity?.reloadForReady()),
  ).toBe(true);
  await ensureLiveView(page);
  await expect(async () => {
    const state = await page.evaluate(() =>
      window.__folioScrollParity?.readReady(),
    );
    expect(state?.eventCount).toBeGreaterThan(before?.eventCount ?? 0);
    expect(state?.eventAppliedTop).toBe(500);
    expect(state?.scrollTop).toBe(500);
  }).toPass({ timeout: 5_000 });
  await page.evaluate(
    () =>
      new Promise<void>((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
      ),
  );
  expect(
    (await page.evaluate(() => window.__folioScrollParity?.readReady()))
      ?.scrollTop,
  ).toBe(500);
});

// Until a far page is drawn, the places on it are only estimated.
forEachAdapter(
  "a passage highlighted on a far page sits on its drawn text",
  async (adapter, { page }) => {
    await openScrollFixture(page, adapter, {
      fillerPages: 40,
      numbered: true,
    });
    await page.evaluate(() =>
      window.__folioScrollParity?.navigate("highlightPassage"),
    );
    await expect(async () => {
      const places = await page.evaluate((text) => {
        const run = [
          ...document.querySelectorAll<HTMLElement>(".layout-run"),
        ].find((element) => element.textContent === text);
        const box = (element: Element | undefined) => {
          if (!element) return null;
          const { left, right, top } = element.getBoundingClientRect();
          return [left, right, top].map((edge) => Math.round(edge));
        };
        return {
          text: box(run),
          highlights: [
            ...document.querySelectorAll(".folio-passage-highlight"),
          ].map(box),
        };
      }, SCROLL_TARGET_TEXT);
      expect(places.text).not.toBeNull();
      expect(places.highlights).toHaveLength(1);
      const highlight = places.highlights.at(0) ?? [];
      for (const [index, edge] of (places.text ?? []).entries()) {
        expect(Math.abs(edge - (highlight[index] ?? 0))).toBeLessThanOrEqual(1);
      }
    }).toPass({ timeout: 5_000 });
  },
);

for (const { loaded, fillerPages } of [
  { loaded: "a shorter document", fillerPages: 0 },
  { loaded: "the same document", fillerPages: 40 },
]) {
  forEachAdapter(
    `a highlighted passage goes when ${loaded} is loaded`,
    async (adapter, { page }) => {
      const errors: string[] = [];
      page.on("pageerror", (error) => errors.push(error.message));
      await openScrollFixture(page, adapter, { fillerPages: 40 });
      await page.evaluate(() =>
        window.__folioScrollParity?.navigate("highlightPassage"),
      );
      const highlight = page.locator(".folio-passage-highlight");
      await expect(highlight).toHaveCount(1);
      const next = [...(await buildScrollRootDocument({ fillerPages }))];
      await page.evaluate(
        (bytes) => window.__folioScrollParity?.loadFlowDocument(bytes),
        next,
      );
      await expect(highlight).toHaveCount(0);
      await expect
        .poll(() => page.evaluate(() => window.__folioParity?.getTotalPages()))
        .toBe(4 + fillerPages);
      expect(errors).toEqual([]);
    },
  );
}

forEachAdapter(
  "a passage highlighted before the first layout goes with its document",
  async (adapter, { page }) => {
    await openScrollFixture(page, adapter);
    const source = [...(await buildScrollRootDocument())];
    const highlighted = await page.evaluate(async (bytes) => {
      const bridge = window.__folioScrollParity;
      const { fonts } = document;
      const load = fonts.load.bind(fonts);
      // The document stays without a layout while its fonts load.
      fonts.load = () => new Promise(() => {});
      await bridge?.loadFlowDocument(bytes);
      const found = bridge?.navigate("highlightPassage");
      fonts.load = load;
      await bridge?.loadFlowDocument(bytes);
      return found;
    }, source);
    expect(highlighted).toBe(true);
    await expect
      .poll(() => page.evaluate(() => window.__folioParity?.getTotalPages()))
      .toBe(4);
    // A highlight left over is placed in the frames after the layout.
    await page.evaluate(
      () =>
        new Promise<void>((resolve) =>
          requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
        ),
    );
    await expect(page.locator(".folio-passage-highlight")).toHaveCount(0);
  },
);

forEachAdapter(
  "a highlighted paragraph leaves the picture beside it free",
  async (adapter, { page }) => {
    await openScrollFixture(page, adapter, { beside: "picture" });
    await page.evaluate(() =>
      window.__folioScrollParity?.navigate("highlightPassage"),
    );
    await expect(async () => {
      const { picture, highlights } = await page.evaluate(() => {
        const box = (element: Element) => {
          const { left, right, top, bottom } = element.getBoundingClientRect();
          return { left, right, top, bottom };
        };
        return {
          picture: [
            ...document.querySelectorAll(".layout-page-floating-image"),
          ].map(box),
          highlights: [
            ...document.querySelectorAll(".folio-passage-highlight"),
          ].map(box),
        };
      });
      expect(picture).toHaveLength(1);
      expect(highlights.length).toBeGreaterThan(1);
      for (const highlight of highlights) {
        for (const { left, right, top, bottom } of picture) {
          const isApart =
            highlight.right <= left + 1 ||
            highlight.left >= right - 1 ||
            highlight.bottom <= top + 1 ||
            highlight.top >= bottom - 1;
          expect(isApart).toBe(true);
        }
      }
    }).toPass({ timeout: 5_000 });
  },
);
