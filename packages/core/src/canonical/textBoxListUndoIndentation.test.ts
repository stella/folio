/**
 * Undoing a deletion of a list paragraph inside a text box keeps its inherited
 * list indentation non-authored.
 *
 * `preservePropertySources` walks a story's paragraphs to restore each
 * paragraph's indentation projection on undo. Walking top-level blocks and
 * tables alone skipped text-box paragraphs, so undoing a deletion of a bullet
 * or numbered item inside a text box turned its inherited level indentation
 * into direct paragraph indentation.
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

const buildTextBoxDocx = async (): Promise<ArrayBuffer> => {
  const document = createEmptyDocument();
  const shape: Shape = {
    type: "shape",
    shapeType: "textBox",
    id: "41",
    name: "Box 41",
    size: { width: 1_828_800, height: 914_400 },
    textBody: {
      content: [paragraph("Boxed note on delivery terms.")],
    },
  };
  document.package.document.content = [
    {
      type: "paragraph",
      content: [
        { type: "run", content: [{ type: "text", text: "Host clause. " }] },
        { type: "run", content: [{ type: "shape", shape }] },
      ],
    },
    paragraph("Following clause."),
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
  for (const format of ["bullet", "numbered"] as const) {
    test(`${mode} (${format}): deleting and undoing a list item inside a text box keeps directIndentation undefined`, async () => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await buildTextBoxDocx(),
        {
          author: "Reviewer",
          session: "canonical",
        },
      );
      const boxed = reviewer
        .getContent()
        .find(({ text }) => text === "Boxed note on delivery terms.");
      expect(boxed).toBeDefined();

      const inserted = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "direct",
          operations: [
            {
              id: "insert-list",
              type: "insertAfterBlock",
              blockId: boxed?.id ?? "",
              text: "Supplier",
              numbering: { kind: "newList", format },
            },
          ],
        },
        { undefinedReferences: "refuse" },
      );
      expect(inserted.skipped).toEqual([]);

      const before = reviewer.getContent();
      const item = before.find(({ text }) => text === "Supplier");
      expect(item).toBeDefined();
      if (item === undefined || item.kind === "diagnostic") {
        throw new Error("Expected paragraph block for inserted list item");
      }
      expect(item.directIndentation).toBeUndefined();

      const deleted = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [
            { id: "delete-list", type: "deleteBlock", blockId: item.id },
          ],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      expect(deleted.skipped).toEqual([]);

      const handle = deleted.undoHandle;
      expect(handle).not.toBeNull();
      if (handle === null) return;
      expect(reviewer.undoDocumentOperations(handle).status).toBe("undone");
      expect(reviewer.getContent()).toEqual(before);
    });
  }
}
