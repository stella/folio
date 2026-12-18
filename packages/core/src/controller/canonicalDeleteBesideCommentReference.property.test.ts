import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { TextSelection } from "prosemirror-state";

import type { ArbitraryValue } from "../../../../test/arbitraryValue";
import {
  createCanonicalEditorHarness,
  resolveReopenedCanonicalHarnessDocument,
  saveCanonicalHarnessDocument,
} from "../../../../test/canonicalEditorHarness";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { crossParagraphDragRange } from "../../../../tests/visual/browserDragTarget";
import { BROWSER_PASTE_PAYLOADS } from "../../../../tests/visual/browserInputTrace";
import { shapeArrayBuffer } from "../__tests__/documentShapes";
import { parseShapeDocument } from "../__tests__/editorHarness";
import { FolioDocxReviewer } from "../ai-edits/headless";
import type { Document } from "../types/document";

/** Shapes whose body holds a comment reference between words. */
const SHAPES = ["invisible-markers", "comments"] as const;
const KEYS = ["Delete", "Backspace"] as const;
const PASTES = ["pasteTable", "pasteWordHtml"] as const;

/**
 * A drag over two paragraphs, pastes over it, then Delete: the struck text a
 * suggested paste leaves after its caret keeps a comment reference.
 */
const pasteThenDelete = fc.record({
  kind: fc.constant("pasteThenDelete"),
  shape: fc.constantFrom(...SHAPES),
  pastes: fc.subarray([...PASTES], { minLength: 1 }),
});

/** A caret beside a comment reference, then a character deletion over it. */
const besideReference = fc.record({
  kind: fc.constant("besideReference"),
  shape: fc.constantFrom(...SHAPES),
  key: fc.constantFrom(...KEYS),
});

const cases = fc.oneof(pasteThenDelete, besideReference);
type Case = ArbitraryValue<typeof cases>;

const read = async (document: Document) => {
  const { bytes } = await saveCanonicalHarnessDocument(document);
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
  return reviewer.snapshot().blocks.map(({ kind, text }) => [kind, text]);
};

type Driver = ReturnType<typeof createCanonicalEditorHarness>;

const paste = (driver: Driver, kind: (typeof PASTES)[number]) => {
  const clipboardData = new DataTransfer();
  clipboardData.setData("text/plain", BROWSER_PASTE_PAYLOADS[kind].plain);
  clipboardData.setData("text/html", BROWSER_PASTE_PAYLOADS[kind].html);
  const event = new ClipboardEvent("paste", {
    bubbles: true,
    cancelable: true,
    clipboardData,
  });
  driver.view.dom.dispatchEvent(event);
  expect(event.defaultPrevented).toBe(true);
};

/** The position just before the body's first comment reference. */
const firstReference = (driver: Driver): number => {
  let found: number | undefined;
  driver.state.doc.descendants((node, position) => {
    if (found !== undefined) return false;
    if (node.type.name === "commentReference") found = position;
    return true;
  });
  if (found === undefined) throw new TypeError("The shape has no reference.");
  return found;
};

const edit = (
  source: Document,
  mode: "editing" | "suggesting",
  drawn: Case,
): Document => {
  const driver = createCanonicalEditorHarness(source, mode);
  try {
    if (drawn.kind === "pasteThenDelete") {
      const range = crossParagraphDragRange(driver.state.doc);
      if (range === null) throw new TypeError("The drag spans two paragraphs.");
      driver.dispatch(
        driver.state.tr.setSelection(
          TextSelection.create(driver.state.doc, range.from, range.to),
        ),
      );
      for (const kind of drawn.pastes) paste(driver, kind);
      driver.pressKey("Delete");
    } else {
      const reference = firstReference(driver);
      driver.dispatch(
        driver.state.tr.setSelection(
          TextSelection.create(
            driver.state.doc,
            drawn.key === "Delete" ? reference : reference + 1,
          ),
        ),
      );
      const before = driver.state.doc.textContent;
      driver.pressKey(drawn.key);
      // The key removes the visible character past the reference.
      expect(driver.state.doc.textContent.length).toBe(
        mode === "editing" ? before.length - 1 : before.length,
      );
    }
    expect(driver.refusals).toEqual([]);
    return driver.snapshot();
  } finally {
    driver.dispose();
  }
};

test(
  "a character deletion passes over a comment reference, and accepting it equals the direct edit",
  async () => {
    await assertProperty(
      fc.asyncProperty(cases, async (drawn) => {
        const source = await parseShapeDocument(
          new Uint8Array(await shapeArrayBuffer(drawn.shape)),
        );
        const direct = await read(edit(source, "editing", drawn));
        const suggested = edit(source, "suggesting", drawn);
        const accepted = await resolveReopenedCanonicalHarnessDocument(
          suggested,
          "accept",
        );
        expect(accepted.stranded).toEqual([]);
        expect(await read(accepted.model)).toEqual(direct);
        const rejected = await resolveReopenedCanonicalHarnessDocument(
          suggested,
          "reject",
        );
        expect(rejected.stranded).toEqual([]);
        expect(await read(rejected.model)).toEqual(await read(source));
      }),
      {
        id: "a character deletion passes over a comment reference, and accepting it equals the direct edit",
        numRuns: 12,
      },
    );
  },
  propertyTestTimeout(20_000),
);
