/**
 * Typing builds no whole document between keys, in either host or engine.
 *
 * Copying a document or converting one from the editor state costs time in
 * proportion to the document, so a host that derives toolbar, ruler or panel
 * state from a freshly built document pays it on every key. Once the edits
 * settle, the session copies the model once for the host's change
 * notification, which never hands out the model itself.
 *
 * The page is wide enough that the outline and the comments open beside the
 * page, so their per-edit updates are exercised too.
 *
 * A slow runner can pause between two keys for longer than the notification
 * delay, or take longer over all of them than a notification waits at most, and
 * then the notification's build lands between them. Such a build comes at least
 * that delay after the key before it, or that longest wait after the first key
 * since the last notification; a build an edit causes comes within the key's own
 * handling.
 */

import { expect, test } from "@playwright/test";
import type { Page } from "@playwright/test";

import {
  DOCUMENT_CHANGE_NOTIFY_DELAY_MS,
  DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS,
} from "../../packages/core/src/controller/documentChangeNotification";
import type {
  DocumentBuildKind,
  LayoutInstrumentation,
} from "../../packages/core/src/layout-engine/layoutInstrumentation";
import { type AdapterFixture, ensureLiveView } from "../parity/parity-fixture";
import { PLAYGROUND_HOSTS } from "../parity/playgroundHosts";
import { waitForPanels } from "../support/panelLayoutAssertions";
import { buildPanelLayoutDocument } from "../support/panelLayoutDocument";

type DocumentBuild = { kind: DocumentBuildKind; at: number };

declare global {
  var __folioLayoutInstrumentation: LayoutInstrumentation | undefined;
  var __folioDocumentBuilds: DocumentBuild[] | undefined;
  var __folioKeydowns: number[] | undefined;
}

const KEYS = 20;
const KEY_DELAY_MS = 30;
// Long enough for the change notification after the last edit.
const SETTLE_MS = 1_500;

const HOSTS: readonly AdapterFixture[] = [
  { name: "react", baseUrl: PLAYGROUND_HOSTS.react },
  { name: "vue", baseUrl: PLAYGROUND_HOSTS.vue },
];
const ENGINES = ["canonical"] as const;

test.use({ viewport: { width: 1500, height: 900 } });

const recordBuildsAndKeys = async (page: Page) => {
  await page.addInitScript(() => {
    const builds: DocumentBuild[] = [];
    const keydowns: number[] = [];
    globalThis.__folioDocumentBuilds = builds;
    globalThis.__folioKeydowns = keydowns;
    globalThis.__folioLayoutInstrumentation = {
      ...globalThis.__folioLayoutInstrumentation,
      onDocumentBuilt: ({ kind }) => {
        builds.push({ kind, at: performance.now() });
      },
    };
    window.addEventListener(
      "keydown",
      () => {
        keydowns.push(performance.now());
      },
      { capture: true },
    );
  });
};

const readBuildsAndKeys = (page: Page) =>
  page.evaluate(() => ({
    builds: [...(globalThis.__folioDocumentBuilds ?? [])],
    keydowns: [...(globalThis.__folioKeydowns ?? [])],
  }));

const clearBuildsAndKeys = (page: Page) =>
  page.evaluate(() => {
    globalThis.__folioDocumentBuilds?.splice(0);
    globalThis.__folioKeydowns?.splice(0);
  });

/** The builds between two keys that no notification due by then explains. */
const buildsBetweenKeys = (
  builds: readonly DocumentBuild[],
  keydowns: readonly number[],
): DocumentBuild[] => {
  const firstKey = keydowns.at(0) ?? Number.NaN;
  const lastKey = keydowns.at(-1) ?? Number.NaN;
  let waitingSince = firstKey;
  let notifiedAfterKey: number | null = null;
  const unexplained: DocumentBuild[] = [];
  for (const build of builds) {
    if (build.at < firstKey || build.at > lastKey) continue;
    const keyBefore = keydowns.findLast((at) => at <= build.at) ?? firstKey;
    // One notification may convert and copy, with no key in between.
    if (keyBefore === notifiedAfterKey) continue;
    if (
      build.at - keyBefore < DOCUMENT_CHANGE_NOTIFY_DELAY_MS &&
      build.at - waitingSince < DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS
    ) {
      unexplained.push(build);
      continue;
    }
    notifiedAfterKey = keyBefore;
    waitingSince = keydowns.find((at) => at > build.at) ?? lastKey;
  }
  return unexplained;
};

for (const host of HOSTS) {
  for (const engine of ENGINES) {
    test(`typing builds no document between keys [${host.name}, ${engine}]`, async ({
      page,
    }) => {
      const bytes = await buildPanelLayoutDocument("comment-and-changes");
      await page.route("**/fixtures/document-builds.docx", (route) =>
        route.fulfill({ body: Buffer.from(bytes) }),
      );
      await recordBuildsAndKeys(page);
      await page.goto(
        `${host.baseUrl}/?file=document-builds.docx&session=${engine}`,
      );
      await page.evaluate(() => document.fonts.ready);
      await ensureLiveView(page);
      await waitForPanels(page, "comment-and-changes");

      // Place the caret inside a clause, then let the click's own work settle.
      await page
        .locator(".layout-page")
        .first()
        .getByText("The Receiving Party shall hold", { exact: false })
        .first()
        .click();
      await expect
        .poll(() =>
          page.evaluate(() =>
            document.activeElement?.closest(".ProseMirror") ? "focused" : "",
          ),
        )
        .toBe("focused");
      await page.waitForTimeout(SETTLE_MS);
      const before = await page.evaluate(
        () => window.__folioParity?.getDocumentText() ?? "",
      );
      await clearBuildsAndKeys(page);

      await page.keyboard.type("x".repeat(KEYS), { delay: KEY_DELAY_MS });
      await page.waitForTimeout(SETTLE_MS);

      const { builds, keydowns } = await readBuildsAndKeys(page);
      const lastKey = keydowns.at(-1) ?? Number.NaN;
      const afterKeys = builds.filter((build) => build.at > lastKey);
      const after = await page.evaluate(
        () => window.__folioParity?.getDocumentText() ?? "",
      );

      // Every key reached the document, so the edits really happened.
      expect(keydowns).toHaveLength(KEYS);
      expect(after.length - before.length).toBe(KEYS);
      expect(buildsBetweenKeys(builds, keydowns)).toEqual([]);
      // The edits settle once: at most one conversion into the model, and one
      // copy of it for the change notification.
      expect(
        afterKeys.filter(({ kind }) => kind === "conversion").length,
      ).toBeLessThanOrEqual(1);
      expect(
        afterKeys.filter(({ kind }) => kind === "copy").length,
      ).toBeLessThanOrEqual(1);
    });
  }
}
