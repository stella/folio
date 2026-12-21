import {
  applyFolioAIEditsToBuffer,
  type FolioDocxReviewer,
  type FolioEditableDocumentStoryHandle,
} from "../src/ai-edits/headless";
import type { FolioAIEditSnapshot } from "../src/ai-edits/types";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationBatchInput,
} from "../src/document-operations";

/** Without a snapshot, every block rewrite, delete and join names its read. */
export const proveGuardedApply = async (
  reviewer: FolioDocxReviewer,
  story: FolioEditableDocumentStoryHandle,
  snapshot: FolioAIEditSnapshot,
  buffer: ArrayBuffer,
) => {
  const refuse = { undefinedReferences: "refuse" } as const;
  const read = { ...refuse, snapshot } as const;
  const unguarded: FolioDocumentOperation[] = [
    { id: "1", type: "deleteBlock", blockId: "b1" },
  ];
  const guarded = [
    {
      id: "1",
      type: "deleteBlock",
      blockId: "b1",
      precondition: { blockContentHash: "h1" },
    },
  ] as const satisfies FolioDocumentOperation[];
  const inBlock = [
    { id: "1", type: "replaceInBlock", blockId: "b1", find: "a", replace: "b" },
  ] as const satisfies FolioDocumentOperation[];
  const version = FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION;
  const loose: FolioDocumentOperationBatchInput = {
    version,
    operations: unguarded,
  };
  const held = { version, operations: [...guarded] };
  const plain = { version, operations: [...inBlock] };

  // @ts-expect-error An unguarded delete needs the snapshot it was read from.
  reviewer.applyOperations(unguarded, refuse);
  reviewer.applyOperations(unguarded, read);
  reviewer.applyOperations([...guarded], refuse);
  reviewer.applyOperations([...inBlock], refuse);

  // @ts-expect-error An unguarded delete needs the snapshot it was read from.
  reviewer.applyDocumentOperations(loose, refuse);
  reviewer.applyDocumentOperations(loose, read);
  reviewer.applyDocumentOperations(held, refuse);
  reviewer.applyDocumentOperations(plain, refuse);

  // @ts-expect-error An unguarded delete needs the story snapshot it was read from.
  reviewer.applyDocumentOperationsToStory({ ...refuse, story, batch: loose });
  reviewer.applyDocumentOperationsToStory({ ...read, story, batch: loose });
  reviewer.applyDocumentOperationsToStory({ ...refuse, story, batch: held });

  // @ts-expect-error An unguarded delete needs the snapshot it was read from.
  await applyFolioAIEditsToBuffer(buffer, unguarded);
  await applyFolioAIEditsToBuffer(buffer, unguarded, { snapshot });
  await applyFolioAIEditsToBuffer(buffer, [...guarded]);
  await applyFolioAIEditsToBuffer(buffer, [...inBlock]);
};
