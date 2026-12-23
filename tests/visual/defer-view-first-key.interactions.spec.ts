import { expect, type Page, test } from "@playwright/test";

import type {} from "../parity/canonicalBridge";
import { reactPort, vuePort } from "../parity/canonicalInteractionAssertions";

type Adapter = "React" | "Vue";

type Snapshot = {
  text: string;
  paragraphs: number;
  anchor: number;
  head: number;
  bold: boolean;
  indentLeft: number | null;
  indentFirstLine: number | null;
  scrollTop: number;
  mounted: boolean;
};

const HIDDEN_PM_SELECTOR =
  ".paged-editor__hidden-pm .ProseMirror, .docx-editor-vue__hidden-pm .ProseMirror";

const CONTAINER_SELECTOR: Record<Adapter, string> = {
  React: ".paged-editor",
  Vue: ".docx-editor-vue__pages-viewport",
};

const SCROLL_SELECTOR: Record<Adapter, string> = {
  React: ".paged-editor",
  Vue: ".docx-editor-vue__editor-scroll",
};

const MULTI_PAGE_FIXTURE = "docx-editor-demo.docx";

const readSnapshot = async (page: Page, adapter: Adapter): Promise<Snapshot> =>
  page.evaluate(
    ({ sel, pmSel }) => {
      // Read DOM mount state BEFORE getView() so readSnapshot never masks an
      // unmounted view by forcing a mount.
      const mounted = document.querySelector(pmSel) !== null;
      const view = globalThis.__folioPlayground
        ?.getEditorRef()
        ?.getEditorRef()
        ?.getView();
      const scrollEl =
        document.querySelector<HTMLElement>(sel) ?? document.documentElement;
      if (!view) {
        return {
          text: "",
          paragraphs: 0,
          anchor: 0,
          head: 0,
          bold: false,
          indentLeft: null,
          indentFirstLine: null,
          scrollTop: scrollEl.scrollTop,
          mounted,
        };
      }
      let paragraphs = 0;
      view.state.doc.descendants((node) => {
        if (node.type.name === "paragraph") paragraphs += 1;
      });
      const { anchor, head, $from } = view.state.selection;
      const stored = view.state.storedMarks ?? $from.marks();
      const bold = stored.some((m) => m.type.name === "bold");
      const firstAttrs = view.state.doc.firstChild?.attrs ?? {};
      const indentLeft =
        typeof firstAttrs["indentLeft"] === "number"
          ? firstAttrs["indentLeft"]
          : null;
      const indentFirstLine =
        typeof firstAttrs["indentFirstLine"] === "number"
          ? firstAttrs["indentFirstLine"]
          : null;
      return {
        text: view.state.doc.textContent,
        paragraphs,
        anchor,
        head,
        bold,
        indentLeft,
        indentFirstLine,
        scrollTop: scrollEl.scrollTop,
        mounted,
      };
    },
    { sel: SCROLL_SELECTOR[adapter], pmSel: HIDDEN_PM_SELECTOR },
  );

const openInMode = async (
  page: Page,
  adapter: Adapter,
  port: number,
  mode: "gap" | "mounted",
  fixture = MULTI_PAGE_FIXTURE,
): Promise<void> => {
  if (mode === "gap") {
    // Hold only the deferred-mount rAF and 100 ms fallback timer once page 1
    // is in the DOM and the hidden editor has not mounted yet (never block
    // MessageChannel, which React's scheduler needs to commit initial render).
    await page.addInitScript((pmSel: string) => {
      const origSetTimeout = window.setTimeout.bind(window);
      const origRaf = window.requestAnimationFrame.bind(window);
      const shouldHold = (): boolean =>
        document.querySelector(".layout-page") !== null &&
        document.querySelector(pmSel) === null;
      window.setTimeout = ((
        fn: TimerHandler,
        delay?: number,
        ...args: unknown[]
      ) => {
        if (delay === 100 && document.querySelector(pmSel) === null) {
          return origSetTimeout(fn, 60_000, ...args);
        }
        return origSetTimeout(fn, delay, ...args);
      }) as typeof window.setTimeout;
      window.requestAnimationFrame = ((cb: FrameRequestCallback) => {
        if (shouldHold()) {
          return origSetTimeout(() => cb(performance.now()), 60_000);
        }
        return origRaf(cb);
      }) as typeof window.requestAnimationFrame;
    }, HIDDEN_PM_SELECTOR);
  }

  await page.goto(
    `http://localhost:${port}/?session=canonical&file=${encodeURIComponent(fixture)}`,
  );
  await page.waitForSelector(".layout-page", { timeout: 20_000 });
  await expect
    .poll(() => page.locator(".layout-page").count(), { timeout: 20_000 })
    .toBeGreaterThanOrEqual(2);

  if (mode === "mounted") {
    await page.waitForSelector(HIDDEN_PM_SELECTOR, { timeout: 20_000 });
  }

  // Ensure the container itself is focusable and focused (not view.dom).
  // In "gap" mode, suppress focusin/focus ONLY during this synchronous setup
  // focus so the deferred-view capture listener is NOT tripped before the key
  // under test is pressed (otherwise the view would mount on focusin instead
  // of on keydown).
  await page.evaluate(
    ({ sel, suppressFocus }) => {
      const el = document.querySelector<HTMLElement>(sel);
      if (!el) throw new Error(`Missing container ${sel}`);
      if (!el.hasAttribute("tabindex")) el.setAttribute("tabindex", "-1");
      if (suppressFocus) {
        const stop = (e: Event): void => {
          e.stopImmediatePropagation();
        };
        window.addEventListener("focusin", stop, true);
        window.addEventListener("focus", stop, true);
        try {
          el.focus();
        } finally {
          window.removeEventListener("focusin", stop, true);
          window.removeEventListener("focus", stop, true);
        }
      } else {
        el.focus();
      }
    },
    { sel: CONTAINER_SELECTOR[adapter], suppressFocus: mode === "gap" },
  );
};

const clickMiddleOfFirstTextRun = async (page: Page): Promise<void> => {
  const target = page
    .locator(".layout-page")
    .first()
    .locator("span")
    .filter({ hasText: /\S/ })
    .first();
  const box = await target.boundingBox();
  if (!box) throw new Error("Missing first text run on page 1");
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
};

type KeyCase = {
  name: string;
  run: (page: Page, adapter: Adapter) => Promise<void>;
  assertVue: (snap: Snapshot, base: Snapshot) => void;
};

const CASES: readonly KeyCase[] = [
  {
    name: "char:a",
    run: async (page) => {
      await page.keyboard.press("a");
    },
    assertVue: (snap, base) => {
      expect(snap.mounted).toBe(true);
      expect(snap.text).toBe(`a${base.text}`);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.anchor).toBe(2);
      expect(snap.head).toBe(2);
    },
  },
  {
    // Sends insertText("@") after Alt+Ctrl keydown; proves focus lands on
    // view.dom during the mount keydown rather than OS AltGr layout mapping.
    name: "altgr-focus-insertText:@",
    run: async (page) => {
      await page.keyboard.down("Alt");
      await page.keyboard.down("Control");
      await page.keyboard.press("KeyV");
      await page.keyboard.up("Control");
      await page.keyboard.up("Alt");
      await page.keyboard.insertText("@");
    },
    assertVue: (snap, base) => {
      expect(snap.mounted).toBe(true);
      expect(snap.text).toBe(`@${base.text}`);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.anchor).toBe(2);
      expect(snap.head).toBe(2);
    },
  },
  {
    name: "Enter",
    run: async (page) => {
      await page.keyboard.press("Enter");
    },
    assertVue: (snap, base) => {
      expect(snap.mounted).toBe(true);
      expect(snap.text).toBe(base.text);
      expect(snap.paragraphs).toBe(base.paragraphs + 1);
      expect(snap.anchor).toBe(3);
      expect(snap.head).toBe(3);
    },
  },
  {
    // Click inside the first line of text during the gap to place the caret
    // inside text, then press Backspace so a character is actually deleted.
    name: "click+Backspace",
    run: async (page) => {
      await clickMiddleOfFirstTextRun(page);
      await page.keyboard.press("Backspace");
    },
    assertVue: (snap, base) => {
      expect(snap.mounted).toBe(true);
      expect(snap.text.length).toBe(base.text.length - 1);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.anchor).toBeGreaterThanOrEqual(1);
    },
  },
  {
    // The modifier's own keydown mounts the view, so Delete reaches it as usual.
    name: "word Delete",
    run: async (page) => {
      const word = process.platform === "darwin" ? "Alt" : "Control";
      await page.keyboard.press(`${word}+Delete`);
    },
    assertVue: (snap, base) => {
      expect(snap.mounted).toBe(true);
      expect(base.text.endsWith(snap.text)).toBe(true);
      expect(base.text.length - snap.text.length).toBeGreaterThan(1);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.anchor).toBe(1);
    },
  },
  {
    name: "ArrowRight",
    run: async (page) => {
      await page.keyboard.press("ArrowRight");
    },
    assertVue: (snap, base) => {
      expect(snap.mounted).toBe(true);
      expect(snap.text).toBe(base.text);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.anchor).toBe(2);
      expect(snap.head).toBe(2);
    },
  },
  {
    name: "Tab",
    run: async (page) => {
      await page.keyboard.press("Tab");
    },
    assertVue: (snap, base) => {
      // At paragraph start of docx-editor-demo.docx, Tab adjusts paragraph
      // indentation rather than inserting a tab character.
      expect(snap.mounted).toBe(true);
      expect(snap.text).toBe(base.text);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.anchor).toBe(1);
      expect(snap.head).toBe(1);
      expect(
        snap.indentFirstLine !== base.indentFirstLine ||
          snap.indentLeft !== base.indentLeft,
      ).toBe(true);
    },
  },
  {
    name: "PageDown",
    run: async (page) => {
      await page.keyboard.press("PageDown");
    },
    assertVue: (snap, base) => {
      // On Linux Chromium moves the caret with PageDown; on macOS it does not.
      // Assert the document is unchanged and the viewport scrolled.
      expect(snap.mounted).toBe(true);
      expect(snap.text).toBe(base.text);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.scrollTop).toBeGreaterThan(0);
    },
  },
  {
    name: "Mod+B",
    run: async (page) => {
      const mod = process.platform === "darwin" ? "Meta" : "Control";
      await page.keyboard.press(`${mod}+b`);
    },
    assertVue: (snap, base) => {
      expect(snap.mounted).toBe(true);
      expect(snap.text).toBe(base.text);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.anchor).toBe(1);
      expect(snap.bold).toBe(!base.bold);
    },
  },
  {
    name: "paste",
    run: async (page, adapter) => {
      await page.evaluate((sel) => {
        // Dispatch on the active element (view.dom after mount, or the focused
        // pages container in the gap) — what a user's paste hits.
        const el =
          (document.activeElement instanceof HTMLElement
            ? document.activeElement
            : null) ?? document.querySelector<HTMLElement>(sel);
        if (!el) return;
        const dt = new DataTransfer();
        dt.setData("text/plain", "PASTED");
        el.dispatchEvent(
          new ClipboardEvent("paste", {
            clipboardData: dt,
            bubbles: true,
            cancelable: true,
          }),
        );
      }, CONTAINER_SELECTOR[adapter]);
    },
    assertVue: (snap, base) => {
      expect(snap.mounted).toBe(true);
      expect(snap.text).toBe(`PASTED${base.text}`);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.anchor).toBe(1 + "PASTED".length);
    },
  },
  {
    // Composition starts directly (no preceding keydown): compositionstart
    // mounts and focuses view.dom, then CDP commits "é".
    name: "cdp-composition",
    run: async (page, adapter) => {
      const client = await page.context().newCDPSession(page);
      try {
        await page.evaluate((sel) => {
          const el =
            (document.activeElement instanceof HTMLElement
              ? document.activeElement
              : null) ?? document.querySelector<HTMLElement>(sel);
          el?.dispatchEvent(
            new CompositionEvent("compositionstart", {
              bubbles: true,
              cancelable: true,
            }),
          );
        }, CONTAINER_SELECTOR[adapter]);
        await client.send("Input.imeSetComposition", {
          text: "é",
          selectionStart: 1,
          selectionEnd: 1,
        });
        await client.send("Input.insertText", { text: "é" });
      } finally {
        await client.detach();
      }
    },
    assertVue: (snap, base) => {
      expect(snap.mounted).toBe(true);
      expect(snap.text).toBe(`é${base.text}`);
      expect(snap.paragraphs).toBe(base.paragraphs);
      expect(snap.anchor).toBe(2);
      expect(snap.head).toBe(2);
    },
  },
];

for (const keyCase of CASES) {
  test(`first key in the gap (${keyCase.name}) matches after-mount snapshot [React]`, async ({
    browser,
  }) => {
    const ctxGap = await browser.newContext();
    const pageGap = await ctxGap.newPage();
    const ctxMounted = await browser.newContext();
    const pageMounted = await ctxMounted.newPage();
    try {
      await openInMode(pageGap, "React", reactPort, "gap");
      await openInMode(pageMounted, "React", reactPort, "mounted");

      const mountedBefore =
        (await pageGap.locator(HIDDEN_PM_SELECTOR).count()) > 0;
      expect(mountedBefore).toBe(false);

      await keyCase.run(pageGap, "React");
      await keyCase.run(pageMounted, "React");
      await pageGap.waitForTimeout(50);
      await pageMounted.waitForTimeout(50);

      const gapSnap = await readSnapshot(pageGap, "React");
      const mountedSnap = await readSnapshot(pageMounted, "React");

      expect(gapSnap.mounted).toBe(true);
      expect(gapSnap).toEqual(mountedSnap);
    } finally {
      await ctxGap.close();
      await ctxMounted.close();
    }
  });
}

test.describe("first key in the gap [Vue]", () => {
  let base: Snapshot;

  test.beforeAll(async ({ browser }) => {
    const ctxBase = await browser.newContext();
    const pageBase = await ctxBase.newPage();
    try {
      await openInMode(pageBase, "Vue", vuePort, "mounted");
      base = await readSnapshot(pageBase, "Vue");
    } finally {
      await ctxBase.close();
    }
  });

  for (const keyCase of CASES) {
    test(`first key in the gap (${keyCase.name}) produces expected snapshot [Vue]`, async ({
      browser,
    }) => {
      const ctxGap = await browser.newContext();
      const pageGap = await ctxGap.newPage();
      try {
        await openInMode(pageGap, "Vue", vuePort, "gap");

        const mountedBefore =
          (await pageGap.locator(HIDDEN_PM_SELECTOR).count()) > 0;
        expect(mountedBefore).toBe(false);

        await keyCase.run(pageGap, "Vue");
        await pageGap.waitForTimeout(50);

        const gapSnap = await readSnapshot(pageGap, "Vue");
        keyCase.assertVue(gapSnap, base);
      } finally {
        await ctxGap.close();
      }
    });
  }
});

for (const [adapter, port] of [
  ["React", reactPort],
  ["Vue", vuePort],
] as const) {
  test(`Enter and Space on a focused role=button inside pages run once without typing into doc [${adapter}]`, async ({
    browser,
  }) => {
    const ctxBase = await browser.newContext();
    const pageBase = await ctxBase.newPage();
    let base: Snapshot;
    try {
      await openInMode(pageBase, adapter, port, "mounted");
      base = await readSnapshot(pageBase, adapter);
    } finally {
      await ctxBase.close();
    }

    for (const key of ["Enter", " "] as const) {
      const ctx = await browser.newContext();
      const page = await ctx.newPage();
      try {
        await openInMode(page, adapter, port, "gap");

        // Insert a focusable role="button" inside the first page (same
        // attributes as list marker actions) and focus it without triggering
        // capture focusin so the button is focused while still in the gap.
        await page.evaluate(() => {
          const pageEl = document.querySelector(".layout-page");
          if (!pageEl) throw new Error("Missing .layout-page");
          const btn = document.createElement("span");
          btn.setAttribute("role", "button");
          btn.setAttribute("tabindex", "0");
          btn.id = "test-list-marker-btn";
          (globalThis as Record<string, unknown>)["__btnActivations"] = 0;
          btn.addEventListener("keydown", (e) => {
            if (e.key === "Enter" || e.key === " ") {
              (globalThis as Record<string, unknown>)["__btnActivations"] =
                ((globalThis as Record<string, unknown>)[
                  "__btnActivations"
                ] as number) + 1;
            }
          });
          pageEl.append(btn);
          const stop = (e: Event): void => {
            e.stopImmediatePropagation();
          };
          window.addEventListener("focusin", stop, true);
          window.addEventListener("focus", stop, true);
          try {
            btn.focus();
          } finally {
            window.removeEventListener("focusin", stop, true);
            window.removeEventListener("focus", stop, true);
          }
        });

        const mountedBefore =
          (await page.locator(HIDDEN_PM_SELECTOR).count()) > 0;
        expect(mountedBefore).toBe(false);

        await page.keyboard.press(key);
        await page.waitForTimeout(40);

        const activations = (await page.evaluate(
          () => (globalThis as Record<string, unknown>)["__btnActivations"],
        )) as number;
        const after = await readSnapshot(page, adapter);
        expect(activations).toBe(1);
        expect(after.text).toBe(base.text);
        expect(after.paragraphs).toBe(base.paragraphs);
        expect(after.anchor).toBe(base.anchor);
      } finally {
        await ctx.close();
      }
    }
  });
}

test("typing right after opening needs no click [Vue]", async ({ page }) => {
  await page.goto(
    `http://localhost:${vuePort}/?session=canonical&file=${MULTI_PAGE_FIXTURE}`,
  );
  await expect
    .poll(
      () =>
        page.evaluate(
          (sel) =>
            document.activeElement !== null &&
            document.activeElement === document.querySelector(sel),
          HIDDEN_PM_SELECTOR,
        ),
      { timeout: 20_000 },
    )
    .toBe(true);
  const before = await readSnapshot(page, "Vue");
  await page.keyboard.press("a");
  await expect
    .poll(async () => (await readSnapshot(page, "Vue")).text)
    .toBe(`a${before.text}`);
});

for (const [adapter, port] of [
  ["React", reactPort],
  ["Vue", vuePort],
] as const) {
  test(`first key Backspace without prior click clears paragraph indent in the gap [${adapter}]`, async ({
    browser,
  }) => {
    const ctxGap = await browser.newContext();
    const pageGap = await ctxGap.newPage();
    const ctxMounted = await browser.newContext();
    const pageMounted = await ctxMounted.newPage();
    try {
      await openInMode(pageGap, adapter, port, "gap");
      await openInMode(pageMounted, adapter, port, "mounted");

      // Build an indented .docx buffer from pageMounted (which is already
      // mounted) so pageGap only calls loadDocumentBuffer (in
      // DOCX_EDITOR_REF_NO_VIEW_KEYS) and never calls getDocument().
      await pageMounted.evaluate(() => {
        const ref = globalThis.__folioPlayground?.getEditorRef();
        const doc = ref?.getDocument();
        if (!ref || !doc) throw new Error("Missing loaded document");
        const clone = structuredClone(doc);
        const first = clone.package.document.content[0];
        if (!first || first.type !== "paragraph") {
          throw new Error("Expected first block to be a paragraph");
        }
        first.formatting = {
          ...first.formatting,
          indentLeft: 720,
        };
        ref.loadDocument(clone);
      });
      await expect
        .poll(async () => (await readSnapshot(pageMounted, adapter)).indentLeft)
        .toBe(720);
      await pageMounted.evaluate((sel) => {
        globalThis.__folioPlayground
          ?.getEditorRef()
          ?.ensureEditorView({ focus: false });
        document.querySelector<HTMLElement>(sel)?.focus();
      }, CONTAINER_SELECTOR[adapter]);

      const indentedBytes = await pageMounted.evaluate(async () => {
        const buf = await globalThis.__folioPlayground?.getEditorRef()?.save();
        if (!buf) throw new Error("Failed to serialize indented document");
        return Array.from(new Uint8Array(buf));
      });

      await pageGap.evaluate(
        async ({ bytes, sel }) => {
          const ref = globalThis.__folioPlayground?.getEditorRef();
          if (!ref) throw new Error("Missing editor ref");
          await ref.loadDocumentBuffer(new Uint8Array(bytes).buffer);
          const el = document.querySelector<HTMLElement>(sel);
          if (!el) throw new Error(`Missing container ${sel}`);
          const stop = (e: Event): void => {
            e.stopImmediatePropagation();
          };
          window.addEventListener("focusin", stop, true);
          window.addEventListener("focus", stop, true);
          try {
            el.focus();
          } finally {
            window.removeEventListener("focusin", stop, true);
            window.removeEventListener("focus", stop, true);
          }
        },
        { bytes: indentedBytes, sel: CONTAINER_SELECTOR[adapter] },
      );

      await pageGap.waitForSelector(".layout-page", { timeout: 20_000 });
      await pageGap.waitForTimeout(40);
      await pageMounted.waitForTimeout(40);
      const mountedBefore =
        (await pageGap.locator(HIDDEN_PM_SELECTOR).count()) > 0;
      expect(mountedBefore).toBe(false);

      const baseMounted = await readSnapshot(pageMounted, adapter);
      expect(baseMounted.indentLeft).toBe(720);

      await pageGap.keyboard.press("Backspace");
      await pageMounted.keyboard.press("Backspace");
      await pageGap.waitForTimeout(50);
      await pageMounted.waitForTimeout(50);

      const gapSnap = await readSnapshot(pageGap, adapter);
      const mountedSnap = await readSnapshot(pageMounted, adapter);
      expect(gapSnap.mounted).toBe(true);
      expect(gapSnap.indentLeft).toBeNull();
      if (adapter === "React") {
        expect(gapSnap).toEqual(mountedSnap);
      }
    } finally {
      await ctxGap.close();
      await ctxMounted.close();
    }
  });
}
