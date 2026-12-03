import { expect, test } from "bun:test";
import * as fc from "fast-check";
import { TextSelection } from "prosemirror-state";

import {
  applyDocumentOp,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
} from "@stll/docx-core/ops";

import {
  createCanonicalEditorHarness,
  resolveReopenedCanonicalHarnessDocument,
  saveCanonicalHarnessDocument,
} from "../../../../test/canonicalEditorHarness";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { storyRevisionIds } from "../../../../test/reviewProjection";
import { crossParagraphDragRange } from "../../../../tests/visual/browserDragTarget";
import { BROWSER_PASTE_PAYLOADS } from "../../../../tests/visual/browserInputTrace";
import { shapeArrayBuffer } from "../__tests__/documentShapes";
import { parseShapeDocument } from "../__tests__/editorHarness";
import { FolioDocxReviewer } from "../ai-edits/headless";
import type { Document } from "../types/document";

const closedListTrace = (lastItem: string) =>
  ({
    shape: "plain-markdown",
    actions: [
      { kind: "selectionDrag", target: "paragraphs" },
      { kind: "delete" },
      {
        kind: "pasteListHtml",
        plain: BROWSER_PASTE_PAYLOADS.pasteListHtml.plain.replace(
          "Omega",
          lastItem,
        ),
        html: BROWSER_PASTE_PAYLOADS.pasteListHtml.html.replace(
          "Omega",
          lastItem,
        ),
      },
    ],
  }) as const;

const traces = fc.oneof(
  fc.constant(closedListTrace("Omega")),
  fc
    .integer({ min: 1, max: 100 })
    .map((number) => closedListTrace(`Item ${number}`)),
);

const read = async (document: Document) => {
  const { bytes } = await saveCanonicalHarnessDocument(document);
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
  return reviewer.snapshot().blocks.map((block) => ({
    kind: block.kind,
    text: block.text,
    level: block.kind === "diagnostic" ? undefined : block.listReference?.level,
  }));
};

type EditOptions = {
  source: Document;
  mode: "editing" | "suggesting";
  paste: ReturnType<typeof closedListTrace>["actions"][2];
};
const edit = ({ source, mode, paste }: EditOptions) => {
  const driver = createCanonicalEditorHarness(source, mode);
  try {
    const range = crossParagraphDragRange(driver.state.doc);
    if (range === null) throw new TypeError("The drag spans two paragraphs.");
    driver.dispatch(
      driver.state.tr.setSelection(
        TextSelection.create(driver.state.doc, range.from, range.to),
      ),
    );
    driver.pressKey("Delete");
    const deletedBeforePaste = driver.snapshot();
    const clipboardData = new DataTransfer();
    clipboardData.setData("text/plain", paste.plain);
    clipboardData.setData("text/html", paste.html);
    const event = new ClipboardEvent("paste", {
      bubbles: true,
      cancelable: true,
      clipboardData,
    });
    driver.view.dom.dispatchEvent(event);
    expect(event.defaultPrevented).toBe(true);
    expect(driver.refusals).toEqual([]);
    return { deletedBeforePaste, model: driver.snapshot() };
  } finally {
    driver.dispose();
  }
};

test(
  "closed lists preserve both boundaries at a tracked deletion seam",
  async () => {
    await assertProperty(
      fc.asyncProperty(traces, async ({ shape, actions: [, , paste] }) => {
        const source = await parseShapeDocument(
          new Uint8Array(await shapeArrayBuffer(shape)),
        );
        const direct = await read(
          edit({ source, mode: "editing", paste }).model,
        );
        expect(direct.map(({ kind, text }) => [kind, text])).toEqual([
          ["paragraph", "I"],
          ["listItem", "Alpha"],
          ["listItem", "Nested"],
          ["listItem", paste.plain.slice(paste.plain.lastIndexOf("\n") + 1)],
          ["paragraph", "rst item"],
          ["paragraph", "Tail paragraph."],
        ]);
        const suggested = edit({ source, mode: "suggesting", paste }).model;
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
        id: "closed lists preserve both boundaries at a tracked deletion seam",
        numRuns: 8,
      },
    );
  },
  propertyTestTimeout(12_000),
);

test("the pasted breaks and the prior deletion can be reviewed independently", async () => {
  const {
    shape,
    actions: [, , paste],
  } = closedListTrace("Omega");
  const source = await parseShapeDocument(
    new Uint8Array(await shapeArrayBuffer(shape)),
  );
  const direct = edit({ source, mode: "editing", paste });
  const suggested = edit({ source, mode: "suggesting", paste });
  const deletionIds = new Set(storyRevisionIds(suggested.deletedBeforePaste));
  const pasteIds = storyRevisionIds(suggested.model).filter(
    (id) => !deletionIds.has(id),
  );
  expect(deletionIds.size).toBeGreaterThan(0);
  expect(pasteIds.length).toBeGreaterThan(0);
  const decide = (
    document: Document,
    review: { decision: "accept" | "reject"; revisionIds: number[] },
  ) =>
    applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      ...review,
    }).unwrap().document;
  const acceptDeletion = (document: Document) =>
    decide(document, { decision: "accept", revisionIds: [...deletionIds] });
  const rejectPaste = (document: Document) =>
    decide(document, { decision: "reject", revisionIds: pasteIds });
  const expected = await read(direct.deletedBeforePaste);
  expect(await read(acceptDeletion(rejectPaste(suggested.model)))).toEqual(
    expected,
  );
  expect(await read(rejectPaste(acceptDeletion(suggested.model)))).toEqual(
    expected,
  );
});
