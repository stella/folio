/**
 * Replacing text across a text-box anchor preserves the text box.
 *
 * Joining a host paragraph with the next block leaves the text-box anchor
 * between the two paragraphs' runs. A text replacement spanning that anchor
 * must split around it so the text box and its paragraphs survive, matching
 * a leading or trailing anchor in both direct and tracked-changes modes.
 */

import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperationMode,
} from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { paragraph } from "../docx/server/build";
import type { Shape } from "../types/content";
import { createEmptyDocument } from "../utils/createDocument";

const BOX_TEXT = "Boxed note on delivery terms.";

const textBoxShape = (id: string, text: string): Shape => ({
  type: "shape",
  shapeType: "textBox",
  id,
  name: `Box ${id}`,
  size: { width: 1_828_800, height: 914_400 },
  textBody: {
    content: [paragraph(text)],
  },
});

const buildDocx = async (boxes: number): Promise<ArrayBuffer> => {
  const document = createEmptyDocument();
  const hostRuns = [
    {
      type: "run" as const,
      content: [{ type: "text" as const, text: "First clause. " }],
    },
    {
      type: "run" as const,
      content: [
        { type: "shape" as const, shape: textBoxShape("41", BOX_TEXT) },
      ],
    },
    ...(boxes === 2
      ? [
          {
            type: "run" as const,
            content: [{ type: "text" as const, text: "Middle words. " }],
          },
          {
            type: "run" as const,
            content: [
              {
                type: "shape" as const,
                shape: textBoxShape("42", "Second box."),
              },
            ],
          },
        ]
      : []),
  ];
  document.package.document.content = [
    { type: "paragraph", content: hostRuns },
    paragraph("Second clause."),
    paragraph("Third clause."),
  ];
  const { docx } = await ensureParaIds(
    new Uint8Array(await createDocx(document)),
  );
  return docx.buffer.slice(
    docx.byteOffset,
    docx.byteOffset + docx.byteLength,
  ) as ArrayBuffer;
};

for (const mode of [
  "direct",
  "tracked-changes",
] as const satisfies readonly FolioDocumentOperationMode[]) {
  test(`${mode}: replaceBlock after mergeBlockWithNext preserves the host text box`, async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(await buildDocx(1), {
      author: "Reviewer",
      session: "canonical",
    });
    const first = reviewer
      .getContent()
      .find(({ text }) => text.startsWith("First clause."));
    expect(first).toBeDefined();

    const merged = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          { id: "merge", type: "mergeBlockWithNext", blockId: first?.id ?? "" },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(merged.skipped).toEqual([]);

    const joined = reviewer
      .getContent()
      .find(({ text }) => text.includes("Second clause."));
    expect(joined).toBeDefined();
    const beforeReplace = reviewer.getContent().map(({ text }) => text);

    const replaced = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [
          {
            id: "replace",
            type: "replaceBlock",
            blockId: joined?.id ?? "",
            text: "Warranty",
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(replaced.skipped).toEqual([]);
    expect(reviewer.getContent().map(({ text }) => text)).toEqual([
      "Warranty",
      BOX_TEXT,
      "Third clause.",
    ]);

    const reopened = await FolioDocxReviewer.fromBuffer(
      await reviewer.toBuffer(),
      {
        author: "Reviewer",
        session: "canonical",
      },
    );
    expect(reopened.getContent().map(({ text }) => text)).toEqual([
      "Warranty",
      BOX_TEXT,
      "Third clause.",
    ]);

    const handle = replaced.undoHandle;
    expect(handle).not.toBeNull();
    if (handle !== null) {
      expect(reviewer.undoDocumentOperations(handle).status).toBe("undone");
      expect(reviewer.getContent().map(({ text }) => text)).toEqual(
        beforeReplace,
      );
    }
  });

  test(`${mode}: replaceInBlock across multiple text boxes keeps every box intact`, async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(await buildDocx(2), {
      author: "Reviewer",
      session: "canonical",
    });
    const first = reviewer
      .getContent()
      .find(({ text }) => text.startsWith("First clause."));
    expect(first).toBeDefined();

    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          { id: "merge", type: "mergeBlockWithNext", blockId: first?.id ?? "" },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );

    const joined = reviewer
      .getContent()
      .find(({ text }) => text.includes("Second clause."));
    expect(joined).toBeDefined();

    const replaced = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [
          {
            id: "replace-in",
            type: "replaceInBlock",
            blockId: joined?.id ?? "",
            find: "clause. Middle words. Second",
            replace: "section. Updated",
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(replaced.skipped).toEqual([]);
    expect(reviewer.getContent().map(({ text }) => text)).toEqual([
      "First section. Updated clause.",
      BOX_TEXT,
      "Second box.",
      "Third clause.",
    ]);
  });
}
