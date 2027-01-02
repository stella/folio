import { expect, type Page } from "@playwright/test";

import { reactPort, vuePort } from "../parity/canonicalInteractionAssertions";
import { test } from "../parity/canonicalTest";
import {
  changed,
  commented,
  type DocumentOptions,
  packageBytes,
  paragraph,
  reference,
  table,
  text,
} from "../support/reviewedDocument";

/**
 * A print in a view of the reader's choice: every story of the document in that
 * view, while the editor keeps its own view, its selection and its document.
 */

const HOSTS = [
  { name: "React", port: reactPort },
  { name: "Vue", port: vuePort },
] as const;
type Host = (typeof HOSTS)[number];

const PRINT_FRAME = 'iframe[aria-hidden="true"]';

declare global {
  // Set by the page, read by the tests below.
  var __prints: { count: number; refuse: boolean };
}

/** Count the browser's prints instead of opening its dialog. */
const countPrints = (page: Page) =>
  page.addInitScript(() => {
    globalThis.__prints = { count: 0, refuse: false };
    globalThis.print = () => {
      const { __prints: prints } = globalThis.parent as typeof globalThis;
      if (prints.refuse) return;
      prints.count += 1;
      globalThis.dispatchEvent(new Event("beforeprint"));
    };
  });

const open = async (page: Page, host: Host, options: DocumentOptions) => {
  await countPrints(page);
  await page.goto(`http://localhost:${host.port}/?session=canonical`);
  await page.waitForSelector(".layout-page");
  expect(
    await page.evaluate(
      (data) => globalThis.__folioCanonical?.loadAnySession(data),
      await packageBytes(options),
    ),
  ).toBe(true);
  await expect(page.locator(".layout-page").first()).toContainText("START");
};

type Choice = {
  view: "all-markup" | "simple-markup" | "no-markup" | "original";
  comments: boolean;
};

/** Keeps the prepared print in the page, as a host keeps it for its button. */
const prepare = async (page: Page, choice: Choice) => {
  const handle = await page.evaluateHandle(
    (chosen) =>
      globalThis.__folioPlayground?.getEditorRef()?.preparePrint(chosen),
    choice,
  );
  expect(await handle.evaluate((prepared) => Boolean(prepared))).toBe(true);
  return {
    print: () => handle.evaluate((prepared) => prepared?.print()),
    printTwice: () =>
      handle.evaluate((prepared) =>
        Promise.all([prepared?.print(), prepared?.print()]),
      ),
    dispose: () => handle.evaluate((prepared) => prepared?.dispose()),
  };
};

const paper = (page: Page) => page.frameLocator(PRINT_FRAME);
const reviewState = (page: Page) =>
  page.evaluate(() =>
    globalThis.__folioPlayground?.getEditorRef()?.getReviewState(),
  );
const printCount = (page: Page) =>
  page.evaluate(() => globalThis.__prints.count);

const PLACES = [
  "BODY",
  "CELL",
  "HEADER",
  "FOOTER",
  "FOOTNOTE",
  "ENDNOTE",
] as const;
const inPlace = (place: (typeof PLACES)[number]) =>
  changed(`${place}KEPT`, {
    before: `${place}STRUCK`,
    after: `${place}ADDED`,
  });
const REVIEWED = {
  stories: true,
  comment: text("Remark"),
  contents: {
    header: inPlace("HEADER"),
    footer: inPlace("FOOTER"),
    footnotes: inPlace("FOOTNOTE"),
    endnotes: inPlace("ENDNOTE"),
  },
  body: [
    paragraph(text("START")),
    paragraph(
      `${inPlace("BODY")}${reference("footnote")}${reference("endnote")}`,
    ),
    table([[paragraph(text("plain")), paragraph(inPlace("CELL"))]]),
    paragraph(commented("REMARKED")),
    paragraph(text("plain")),
  ].join(""),
} satisfies DocumentOptions;

const VIEWS = {
  "all-markup": { struck: true, added: true, lines: true },
  "simple-markup": { struck: false, added: true, lines: true },
  "no-markup": { struck: false, added: true, lines: false },
  original: { struck: true, added: false, lines: false },
} as const;

for (const host of HOSTS) {
  test(`each view prints in full while the screen stays as it is [${host.name}]`, async ({
    page,
  }) => {
    await open(page, host, REVIEWED);
    const screen = page.locator(".paged-editor__pages").first();
    const scroller = () =>
      page.evaluate(() => {
        const ref = globalThis.__folioPlayground?.getEditorRef();
        ref?.getEditorRef()?.setSelection(3, 5);
        const root = ref?.getScrollRoot();
        if (root) root.scrollTop = 120;
        return root?.scrollTop;
      });
    const scrollTop = await scroller();
    const readScreen = () =>
      screen.evaluate((element) => {
        const ref = globalThis.__folioPlayground?.getEditorRef();
        const selection = ref?.getEditorRef()?.getState()?.selection;
        return {
          html: element.innerHTML,
          selection: [selection?.from, selection?.to],
          scrollTop: ref?.getScrollRoot()?.scrollTop,
          pending: ref?.hasPendingChanges(),
          pages: document.querySelectorAll(".paged-editor__pages").length,
        };
      });
    await expect(
      page.locator("[data-folio-selection-rect]").first(),
    ).toBeVisible();
    const before = await readScreen();
    expect(before.scrollTop).toBe(scrollTop);
    expect(before.pending).toBe(false);
    for (const [view, shown] of Object.entries(VIEWS)) {
      const prepared = await prepare(page, {
        view: view as Choice["view"],
        comments: true,
      });
      const sheet = paper(page).locator(".layout-page").first();
      for (const place of PLACES) {
        await expect(sheet, view).toContainText(`${place}KEPT`);
        const has = (word: string) =>
          sheet.evaluate(
            (element, wanted) => element.textContent?.includes(wanted),
            word,
          );
        expect(await has(`${place}STRUCK`), `${view}, ${place}`).toBe(
          shown.struck,
        );
        expect(await has(`${place}ADDED`), `${view}, ${place}`).toBe(
          shown.added,
        );
      }
      const lines = await sheet.locator(".layout-review-bar").count();
      expect(lines > 0, view).toBe(shown.lines);
      expect(await readScreen(), view).toEqual(before);
      await prepared.dispose();
      await expect(page.locator(PRINT_FRAME)).toHaveCount(0);
    }
    expect(await printCount(page)).toBe(0);
  });

  test(`comments stand out on paper only when chosen [${host.name}]`, async ({
    page,
  }) => {
    await open(page, host, REVIEWED);
    for (const comments of [true, false]) {
      const prepared = await prepare(page, { view: "all-markup", comments });
      const background = await paper(page)
        .locator(".layout-page span", { hasText: /^REMARKED$/u })
        .last()
        .evaluate((element) => getComputedStyle(element).backgroundColor);
      expect(background === "rgba(0, 0, 0, 0)", String(comments)).toBe(
        !comments,
      );
      await prepared.dispose();
    }
  });

  test(`a print opens once for a double press, and again after a refusal [${host.name}]`, async ({
    page,
  }) => {
    await open(page, host, REVIEWED);
    const prepared = await prepare(page, {
      view: "no-markup",
      comments: false,
    });
    await page.evaluate(() => {
      globalThis.__prints.refuse = true;
    });
    expect(await prepared.print()).toBe("not-seen-to-open");
    await expect(page.locator(PRINT_FRAME)).toHaveAttribute("inert");
    await page.evaluate(() => {
      globalThis.__prints.refuse = false;
    });
    expect(await prepared.printTwice()).toEqual(["opened", "opened"]);
    expect(await printCount(page)).toBe(1);
    const closeDialog = () =>
      page
        .locator(PRINT_FRAME)
        .evaluate((frame: HTMLIFrameElement) =>
          frame.contentWindow?.dispatchEvent(new Event("afterprint")),
        );
    await closeDialog();
    await expect(page.locator(PRINT_FRAME)).toHaveCount(0);

    // The pages are gone by now: another press makes them ready anew.
    expect(await prepared.print()).toBe("opened");
    expect(await printCount(page)).toBe(2);
    await closeDialog();
    await prepared.dispose();
    expect(await prepared.print()).toBe("not-seen-to-open");
    await expect(page.locator(PRINT_FRAME)).toHaveCount(0);
    expect(await printCount(page)).toBe(2);
  });

  test(`a print that cannot be made ready leaves nothing behind [${host.name}]`, async ({
    page,
  }) => {
    await page.route("**/missing.css", async (route) => route.abort());
    await open(page, host, REVIEWED);
    const prepared = await page.evaluate(async () => {
      const missing = document.createElement("link");
      missing.rel = "stylesheet";
      missing.href = "/missing.css";
      document.head.append(missing);
      const ref = globalThis.__folioPlayground?.getEditorRef();
      return ref?.preparePrint({ view: "no-markup", comments: false });
    });
    expect(prepared).toBeNull();
    await expect(page.locator(PRINT_FRAME)).toHaveCount(0);
    await expect(page.locator(".paged-editor__pages")).toHaveCount(1);
  });

  test(`a press prints at once, and the newer text when there is one [${host.name}]`, async ({
    page,
  }) => {
    await open(page, host, REVIEWED);
    const printed = await page.evaluate(async () => {
      const ref = globalThis.__folioPlayground?.getEditorRef();
      const prepared = await ref?.preparePrint({
        view: "no-markup",
        comments: false,
      });
      void prepared?.print();
      // Still in the same task: the browser counts it as the reader's press.
      return globalThis.__prints.count;
    });
    expect(printed).toBe(1);
    await page.locator(PRINT_FRAME).evaluate((frame) => frame.remove());

    const prepared = await prepare(page, {
      view: "no-markup",
      comments: false,
    });
    await page
      .locator(".layout-page .layout-paragraph", { hasText: "START" })
      .click();
    await page.keyboard.press("Home");
    await page.keyboard.type("NEWER ");
    const printing = prepared.print();
    await expect(paper(page).locator(".layout-page").first()).toContainText(
      "NEWER START",
    );
    expect(await printing).toBe("opened");
    expect(await printCount(page)).toBe(2);
    await expect(page.locator(PRINT_FRAME)).toHaveCount(1);
  });

  test(`a press right behind a header edit prints the edit [${host.name}]`, async ({
    page,
  }) => {
    await open(page, host, REVIEWED);
    await page.locator(".layout-page-header").first().dblclick();
    await expect(page.locator(".hf-inline-editor")).toBeVisible();
    await page.evaluate(async () => {
      const ref = globalThis.__folioPlayground?.getEditorRef();
      const prepared = await ref?.preparePrint({
        view: "no-markup",
        comments: false,
      });
      // Behind the editor's own handler, and before it lays the letter out.
      globalThis.addEventListener("beforeinput", () => void prepared?.print(), {
        once: true,
      });
    });
    await page.keyboard.press("Z");
    await expect.poll(() => printCount(page)).toBe(1);
    await expect(
      paper(page).locator(".layout-page-header").first(),
    ).toContainText("Z");
  });

  test(`the review state counts every story [${host.name}]`, async ({
    page,
  }) => {
    const plain = {
      header: text("header"),
      footer: text("footer"),
      footnotes: text("footnote"),
      endnotes: text("endnote"),
    };
    const body = [
      paragraph(
        `${text("START")}${reference("footnote")}${reference("endnote")}`,
      ),
      paragraph(text("plain")),
    ].join("");
    await open(page, host, { stories: true, contents: plain, body });
    expect(await reviewState(page)).toEqual({
      view: "all-markup",
      changes: false,
      comments: false,
    });
    for (const story of [
      "header",
      "footer",
      "footnotes",
      "endnotes",
    ] as const) {
      await open(page, host, {
        stories: true,
        contents: { ...plain, [story]: changed(story) },
        body,
      });
      expect((await reviewState(page))?.changes, story).toBe(true);
    }
    await open(page, host, {
      comment: changed("Remark"),
      body: [paragraph(text("START")), paragraph(commented("passage"))].join(
        "",
      ),
    });
    expect(await reviewState(page)).toEqual({
      view: "all-markup",
      changes: false,
      comments: true,
    });
  });
}

test("the print has the character shading of pages not seen yet and no selected cells", async ({
  page,
}) => {
  const shading = '<w:shd w:val="clear" w:color="auto" w:fill="FFE599"/>';
  await open(page, HOSTS[0], {
    body: [
      paragraph(text("START")),
      table([[paragraph(text("left")), paragraph(text("right"))]]),
      ...Array.from({ length: 12 }, (_, index) =>
        paragraph(
          text(`SHADED${String(index)}`, shading),
          '<w:pageBreakBefore/><w:spacing w:line="400" w:lineRule="exact"/>',
        ),
      ),
    ].join(""),
  });
  await page
    .locator(".layout-page .layout-table-cell")
    .first()
    .evaluate((cell) => cell.classList.add("layout-table-cell-selected"));
  const backings = "[data-character-fill-backings] > span";
  await page.evaluate(() =>
    globalThis.__folioPlayground?.getEditorRef()?.print(),
  );
  await expect.poll(() => printCount(page)).toBe(1);
  await expect(paper(page).locator(".layout-page")).toHaveCount(13);
  await expect(paper(page).locator(".layout-table-cell-selected")).toHaveCount(
    0,
  );
  const shaded = await paper(page)
    .locator(".layout-page")
    .evaluateAll(
      (sheets, selector) =>
        sheets
          .slice(1)
          .map((sheet) => sheet.querySelectorAll(selector).length > 0),
      backings,
    );
  expect(shaded).toEqual(Array.from({ length: 12 }, () => true));
});
