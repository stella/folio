import { Result } from "better-result";

import type { Document } from "../model/document";
import { commentRetirementCheck, retireThreads, TAKE_BACK } from "./comments";
import { combineEdits, type DocumentEdit } from "./edits";
import type { DocumentOpRefusal } from "./refusal";
import type { ApplyOps } from "./resolve";
import { storyLifecycleEdit } from "./storyLifecycle";
import type { DocumentOp } from "./types";

const NOTE_PART_KEYS = ["footnotes", "endnotes"] as const;
type ReplaceNotePartsOptions = {
  document: Document;
  parts: Pick<Document["package"], (typeof NOTE_PART_KEYS)[number]>;
  op: DocumentOp;
  applyOps: ApplyOps;
};

/** Note-body removal owns exhausted threads and their relationship inverses. */
export const replaceNoteParts = ({
  document,
  parts,
  op,
  applyOps,
}: ReplaceNotePartsOptions): Result<DocumentEdit, DocumentOpRefusal> => {
  const packageParts = { ...document.package };
  for (const key of NOTE_PART_KEYS) {
    if (Object.hasOwn(parts, key)) Reflect.set(packageParts, key, parts[key]);
    else if (key === "footnotes") delete packageParts.footnotes;
    else delete packageParts.endnotes;
  }
  const cleanup = storyLifecycleEdit(
    document,
    { ...document, package: packageParts },
    op,
    true,
  );
  if (cleanup.isErr()) return cleanup;
  const retires = commentRetirementCheck(
    document,
    cleanup.value.document,
    TAKE_BACK,
  );
  const retired = retireThreads({
    document: cleanup.value.document,
    ids: (document.package.document.comments ?? []).flatMap(
      ({ id, parentId }) => (parentId === undefined && retires(id) ? [id] : []),
    ),
    applyOps,
  });
  if (retired.isErr()) return Result.err(retired.error);
  const edits = [cleanup.value, ...retired.value.edits];
  return Result.ok(combineEdits(document, edits));
};
