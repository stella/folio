import { type BrowserContext, expect, type Page, test } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";
import { HIDDEN_EDITOR_LAID_OUT_CLASS } from "@stll/folio-core/prosemirror/plugins/hiddenEditorLayoutWindow";

import type {} from "../parity/canonicalBridge";
import {
  reactPort,
  select,
  vuePort,
} from "../parity/canonicalInteractionAssertions";
import type {} from "../parity/canonicalRoomBridge";
import { type Box, type Drawn, drawnWhen, readDrawn } from "./drawnSelection";

/*
 * Everything drawn over the pages stays on its text at every zoom, and while
 * a zoom animates. The animation is held and moved by hand, so the test reads
 * the same moments on a slow machine as on a fast one.
 */

const PEER_OVERLAY =
  '[data-testid="selection-overlay"]:has(+ [data-peer]:not([class*="folio-remote"]))';

const PASSAGE = ".folio-passage-highlight";

const adapters = [
  {
    name: "React",
    port: reactPort,
    animates: false,
    caret: "[data-folio-caret-rect]",
    selection: '[data-testid="selection-overlay"] [data-folio-selection-rect]',
    peer: {
      caret: `${PEER_OVERLAY} [data-testid="caret"]`,
      selection: `${PEER_OVERLAY} [data-folio-selection-rect]`,
    },
    layers: { passage: PASSAGE },
  },
  {
    name: "Vue",
    port: vuePort,
    animates: true,
    caret: ".folio-body-selection-caret",
    selection: ".folio-body-selection-rect",
    peer: {
      caret: ".folio-remote-selection-caret",
      selection: ".folio-remote-selection-rect",
    },
    layers: {
      passage: PASSAGE,
      // The session's own mark on the blocks around the selection.
      decoration: `.paged-editor__decoration-overlay > .${HIDDEN_EDITOR_LAID_OUT_CLASS}`,
    },
  },
] as const;

type Local = "caret" | "selection";

/**
 * The peer holds the other kind: a range draws no caret in React, and one kind
 * each keeps the two apart.
 */
const PEER_HOLDS = {
  caret: "selection",
  selection: "caret",
} as const satisfies Record<Local, Local>;

const withPeer = (adapter: (typeof adapters)[number], local: Local) => {
  const held = PEER_HOLDS[local];
  return {
    ...adapter,
    layers: { ...adapter.layers, [`peer ${held}`]: adapter.peer[held] },
  };
};

type Adapter = ReturnType<typeof withPeer>;

const JOIN_TIMEOUT = 30_000;

/** The layers stand on one line, and on the other while they are away. */
const MARKED = "Marked";
const ELSEWHERE = "Elsewhere";
const LINES = [MARKED, "Between", ELSEWHERE];

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const seedDocument = async (): Promise<number[]> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  const paragraphs = LINES.map(
    (text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`,
  ).join("");
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}"><w:body>${paragraphs}</w:body></w:document>`,
  );
  return [...new Uint8Array(await zip.generate())];
};

const openTab = async (context: BrowserContext, url: string): Promise<Page> => {
  const page = await context.newPage();
  await page.goto(url);
  await page.waitForFunction(
    () => globalThis.__folioCanonicalRoom?.editable() === true,
    undefined,
    { timeout: JOIN_TIMEOUT },
  );
  await expect(page.locator(".layout-page").first()).toContainText(ELSEWHERE, {
    timeout: JOIN_TIMEOUT,
  });
  return page;
};

type Tabs = { own: Page; peer: Page };

const startOf = async (page: Page, text: string): Promise<number> => {
  const start = await page.evaluate(
    (index) => globalThis.__folioCanonicalRoom?.paragraphStart(index) ?? null,
    LINES.indexOf(text),
  );
  if (start === null) throw new TypeError(`No paragraph holds ${text}.`);
  return start;
};

/** Puts every layer on a line; `drawnOn` waits until they are drawn there. */
const placeOn = async (
  { own, peer }: Tabs,
  { local, text }: { local: Local; text: string },
): Promise<void> => {
  const peerStart = await startOf(peer, text);
  const peerLength = PEER_HOLDS[local] === "caret" ? 0 : text.length;
  await select(peer, peerStart, peerStart + peerLength);
  const from = await startOf(own, text);
  const to = from + text.length;
  await select(own, from, local === "caret" ? from : to);
  await own.evaluate(
    (range) => {
      const editor = globalThis.__folioPlayground
        ?.getEditorRef()
        ?.getEditorRef();
      if (!editor) throw new Error("The editor is unavailable.");
      editor.setPassageHighlight(range);
    },
    { from, to },
  );
};

const boxesByLayer = (
  { carets, highlights, layers }: Drawn,
  local: Local,
): Record<string, Box[]> => ({
  ...layers,
  local: local === "caret" ? carets : highlights,
});

const overlaps = (box: Box, line: Box): boolean =>
  box.top < line.bottom &&
  box.bottom > line.top &&
  box.left <= line.right + 2 &&
  box.right >= line.left - 2;

const drawnOn = (
  page: Page,
  adapter: Adapter,
  { local, text }: { local: Local; text: string },
): Promise<Drawn> =>
  drawnWhen(page, adapter, {
    line: { text },
    what: `every layer on ${text}`,
    holds: (drawn) =>
      Object.entries(boxesByLayer(drawn, local)).every(
        ([name, boxes]) =>
          // The decoration also marks the line's neighbours.
          (boxes.length === 1 || name === "decoration") &&
          boxes.some(
            (box) => box.bottom > box.top && overlaps(box, drawn.line),
          ),
      ),
  });

/** Each layer's sides measured from its line, in the line's own width. */
const placesOf = (drawn: Drawn, local: Local): Record<string, number[][]> => {
  const { line } = drawn;
  const width = line.right - line.left;
  return Object.fromEntries(
    Object.entries(boxesByLayer(drawn, local)).map(([name, boxes]) => [
      name,
      boxes.map((box) =>
        [
          box.left - line.left,
          box.top - line.top,
          box.right - line.left,
          box.bottom - line.top,
        ].map((distance) => distance / width),
      ),
    ]),
  );
};

/** The layers that stand elsewhere than at 100%, by more than a pixel. */
const strayed = (
  drawn: Drawn,
  { local, at100 }: { local: Local; at100: Record<string, number[][]> },
): Record<string, unknown> => {
  const width = drawn.line.right - drawn.line.left;
  const now = placesOf(drawn, local);
  return Object.fromEntries(
    Object.entries(at100)
      .map(([name, expected]) => [
        name,
        expected.map((sides, index) =>
          sides.map(
            (side, at) =>
              ((now[name]?.[index]?.[at] ?? Number.NaN) - side) * width,
          ),
        ),
      ])
      .filter(
        ([, offsets]) =>
          Array.isArray(offsets) &&
          !offsets.flat().every((offset) => Math.abs(offset) <= 1),
      ),
  );
};

const readOnce = async (page: Page, adapter: Adapter): Promise<Drawn> => {
  const drawn = await readDrawn(page, adapter, { text: MARKED });
  if (!drawn) throw new TypeError(`${MARKED} is not painted.`);
  return drawn;
};

/** Starts a zoom and holds its animation at the first frame that has it. */
const startZoom = (
  page: Page,
  { zoom, animates }: { zoom: number; animates: boolean },
): Promise<void> =>
  page.evaluate(
    async ({ next, held }) => {
      const ref = globalThis.__folioPlayground?.getEditorRef();
      if (!ref) throw new Error("The editor ref is unavailable.");
      const before = document.getAnimations();
      ref.setZoom(next);
      // The new style is set before this goes on, and reading the animations
      // starts the one it asks for, so the first look already has it.
      await Promise.resolve();
      while (held) {
        const started = document
          .getAnimations()
          .filter(
            (animation) =>
              animation instanceof CSSTransition &&
              animation.transitionProperty === "transform" &&
              !before.includes(animation),
          );
        for (const animation of started) animation.pause();
        if (started.length > 0) return;
        await new Promise((resolve) => requestAnimationFrame(resolve));
      }
    },
    { next: zoom, held: animates },
  );

/** Moves the held animation to a part of its way; 1 ends it. */
const moveZoomTo = (page: Page, part: number): Promise<void> =>
  page.evaluate((progress) => {
    for (const animation of document.getAnimations()) {
      if (
        !(animation instanceof CSSTransition) ||
        animation.transitionProperty !== "transform"
      )
        continue;
      const end = Number(animation.effect?.getComputedTiming().endTime);
      if (progress === 1) animation.finish();
      else animation.currentTime = end * progress;
    }
  }, part);

const lineWidth = ({ line }: Drawn): number => line.right - line.left;

const zooms = [
  { name: "50%", steps: [0.5], end: 0.5 },
  { name: "150%", steps: [1.5], end: 1.5 },
  { name: "150%, interrupting 50%", steps: [0.5, 1.5], end: 1.5 },
  { name: "50%, interrupting 150%", steps: [1.5, 0.5], end: 0.5 },
];

for (const editor of adapters) {
  for (const local of ["caret", "selection"] as const) {
    const adapter = withPeer(editor, local);
    test(`what is drawn over the pages follows a zoom, with a ${local} [${adapter.name}]`, async ({
      context,
    }, testInfo) => {
      test.setTimeout(120_000);
      await context.addInitScript(
        (seed) => {
          globalThis.__folioCanonicalRoomSeed = seed;
        },
        await seedDocument(),
      );
      const room = `zoom-${adapter.name.toLowerCase()}-${testInfo.testId}-${Date.now()}`;
      const url = `http://localhost:${adapter.port}/?collaboration=1#${room}`;
      const own = await openTab(context, url);
      const tabs = { own, peer: await openTab(context, url) };
      await own.bringToFront();

      const marked = { local, text: MARKED };
      await placeOn(tabs, marked);
      const unzoomed = await drawnOn(own, adapter, marked);
      const at100 = placesOf(unzoomed, local);

      const expectInPlace = async (moment: string): Promise<void> => {
        const drawn = await readOnce(own, adapter);
        expect(strayed(drawn, { local, at100 }), moment).toEqual({});
      };
      const drawAgain = async (): Promise<void> => {
        const away = { local, text: ELSEWHERE };
        await placeOn(tabs, away);
        await drawnOn(own, adapter, away);
        await placeOn(tabs, marked);
        await drawnOn(own, adapter, marked);
      };

      for (const { name, steps, end } of zooms) {
        await test.step(name, async () => {
          for (const zoom of steps) {
            await startZoom(own, { zoom, animates: adapter.animates });
            if (!adapter.animates) continue;
            await moveZoomTo(own, 0.3);
            await expectInPlace(`${name}: on the way to ${zoom}`);
          }
          if (adapter.animates) {
            const width = lineWidth(await readOnce(own, adapter));
            expect(width, "the animation is under way").not.toBeCloseTo(
              lineWidth(unzoomed) * end,
              0,
            );
            await drawAgain();
            await expectInPlace(`${name}: drawn during the animation`);
            await moveZoomTo(own, 0.8);
            await expectInPlace(`${name}: later in the animation`);
            await moveZoomTo(own, 1);
          }
          await expect
            .poll(async () => lineWidth(await readOnce(own, adapter)))
            .toBeCloseTo(lineWidth(unzoomed) * end, 0);
          await expectInPlace(`${name}: at the end`);
          await drawAgain();
          await expectInPlace(`${name}: drawn again at rest`);

          await startZoom(own, { zoom: 1, animates: adapter.animates });
          await moveZoomTo(own, 1);
          await expect
            .poll(async () => lineWidth(await readOnce(own, adapter)))
            .toBeCloseTo(lineWidth(unzoomed), 0);
          await expectInPlace(`${name}: back at 100%`);
        });
      }
    });
  }
}
