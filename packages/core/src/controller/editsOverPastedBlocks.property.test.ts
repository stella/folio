/**
 * Editing over everything after pastes: an edit that spans the document's
 * struck words and the author's own added paragraphs joins both. Accepted, it
 * leaves the blocks the direct edit leaves, list membership included, and
 * rejected, the source's.
 *
 * A case plays at most five actions twice on a small shape, about 300 ms.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { AllSelection } from "prosemirror-state";

import {
  createCanonicalEditorHarness,
  resolveReopenedCanonicalHarnessDocument,
  saveCanonicalHarnessDocument,
} from "../../../../test/canonicalEditorHarness";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { BROWSER_PASTE_PAYLOADS } from "../../../../tests/visual/browserInputTrace";
import { documentShape, shapeArrayBuffer } from "../__tests__/documentShapes";
import { parseShapeDocument } from "../__tests__/editorHarness";
import { FolioDocxReviewer } from "../ai-edits/headless";
import type { Document } from "../types/document";

const SHAPES = [
  "image",
  "plain-markdown",
  "single-bullet-list",
  "single-decimal-list",
  "rtl-cjk",
] as const;

const PASTES = [
  "pasteHtml",
  "pasteWebAppHtml",
  "pasteWordHtml",
  "pasteListHtml",
  "pasteMultiBlock",
] as const satisfies readonly (keyof typeof BROWSER_PASTE_PAYLOADS)[];

const FINAL_KEYS = ["Enter", "Delete", "Backspace"] as const;

type Action = (typeof PASTES)[number] | "selectAll";
type Trace = {
  shape: (typeof SHAPES)[number];
  actions: readonly Action[];
  key: (typeof FINAL_KEYS)[number];
};

const traces: fc.Arbitrary<Trace> = fc.record({
  shape: fc.constantFrom(...SHAPES),
  actions: fc.array(fc.constantFrom("selectAll" as const, ...PASTES), {
    minLength: 1,
    maxLength: 4,
  }),
  key: fc.constantFrom(...FINAL_KEYS),
});

const read = async (document: Document) => {
  const { bytes } = await saveCanonicalHarnessDocument(document);
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
  return reviewer.snapshot().blocks.map((block) => ({
    kind: block.kind,
    text: block.text,
    level: block.kind === "diagnostic" ? undefined : block.listReference?.level,
  }));
};

type PlayOptions = {
  source: Document;
  mode: "editing" | "suggesting";
  trace: Trace;
};
const play = ({ source, mode, trace: { actions, key } }: PlayOptions) => {
  const driver = createCanonicalEditorHarness(source, mode);
  try {
    for (const action of [...actions, "selectAll"] as const) {
      if (action === "selectAll") {
        driver.dispatch(
          driver.state.tr.setSelection(new AllSelection(driver.state.doc)),
        );
        continue;
      }
      const clipboardData = new DataTransfer();
      clipboardData.setData("text/plain", BROWSER_PASTE_PAYLOADS[action].plain);
      clipboardData.setData("text/html", BROWSER_PASTE_PAYLOADS[action].html);
      driver.view.dom.dispatchEvent(
        new ClipboardEvent("paste", {
          bubbles: true,
          cancelable: true,
          clipboardData,
        }),
      );
    }
    driver.pressKey(key);
    expect(driver.refusals).toEqual([]);
    return driver.snapshot();
  } finally {
    driver.dispose();
  }
};

test(
  "a suggested edit over pasted blocks resolves to the direct edit or the source",
  async () => {
    await assertProperty(
      fc.property(traces, async (trace) => {
        const source = await parseShapeDocument(
          new Uint8Array(await shapeArrayBuffer(documentShape(trace.shape))),
        );
        const direct = await read(play({ source, mode: "editing", trace }));
        const suggested = play({ source, mode: "suggesting", trace });
        const resolve = async (decision: "accept" | "reject") => {
          const { model, stranded } =
            await resolveReopenedCanonicalHarnessDocument(suggested, decision);
          expect(stranded).toEqual([]);
          return read(model);
        };
        expect(await resolve("accept")).toEqual(direct);
        expect(await resolve("reject")).toEqual(await read(source));
      }),
      {
        id: "a suggested edit over pasted blocks resolves to the direct edit or the source",
        numRuns: 40,
      },
    );
  },
  propertyTestTimeout(120_000),
);
