/** The one semantic compiler for canonical sidebar, controlled and public comments. */
import {
  type Err,
  type Ok,
  Result,
  TaggedError,
  type TaggedErrorClass,
} from "better-result";

import {
  allocateCommentAnchorIds,
  applyDocumentOps,
  type CreateCommentOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type DocumentOpRefusal,
  formatParaId,
  freshLeasedIds,
  ID_KIND_LIMITS,
  ID_LEASE_KINDS,
  type IdLease,
  packageParagraphIds,
  type UpdateCommentContentOp,
} from "@stll/docx-core/ops";

import { withThreadParaId } from "../docx/commentThreadContent";
import { commentThreadParaId } from "../docx/commentThreadKey";
import { threadedCommentIds } from "../docx/serializer/commentSerializer";
import {
  CANONICAL_CONDITION,
  type CanonicalCondition,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import type { Comment } from "../types/content";
import type { Document } from "../types/document";
import { readModel, type ReadonlyDocument } from "../types/documentModel";
import { canonicalJson } from "../utils/canonicalJson";
import { groundForDocumentOpRefusal } from "./canonicalRefusalGrounds";

const CanonicalCommentErrorBase: TaggedErrorClass<"CanonicalCommentError"> =
  TaggedError("CanonicalCommentError");

/**
 * A comment command the document does not allow, such as a reply to a missing
 * thread, or one no id is left to mint for.
 */
export class CanonicalCommentError extends CanonicalCommentErrorBase<{
  message: string;
  ground: CanonicalRefusalGround;
}> {}

const refuse = (
  message: string,
  condition: CanonicalCondition = CANONICAL_CONDITION.invalidRequest,
) => Result.err(new CanonicalCommentError({ message, ground: { condition } }));
/** A refusal the document operations stated, under its reason's ground. */
const refuseOp = ({ reason, message }: DocumentOpRefusal) =>
  Result.err(
    new CanonicalCommentError({
      message,
      ground: groundForDocumentOpRefusal(reason),
    }),
  );

export type CanonicalCommentCommand =
  | {
      type: "create";
      comment: CreateCommentOp["comment"];
      anchor: CreateCommentOp["anchor"];
    }
  | { type: "update"; id: number; content: Comment["content"] }
  | { type: "resolve"; id: number; status: "open" | "resolved" }
  | { type: "delete"; id: number }
  | { type: "replace"; comments: readonly Comment[] };

type VerifiedCommentBatch = {
  readonly document: ReadonlyDocument;
};

type CompileCanonicalCommentsOptions<
  TVerified extends VerifiedCommentBatch = VerifiedCommentBatch,
> = {
  document: Document;
  command: CanonicalCommentCommand;
  /** The ids the author may mint, when it holds a lease. */
  idLease?: IdLease | undefined;
  /** Optional staged batch verifier; when provided, every op is verified once through it. */
  verifyBatch?: (
    before: Document,
    ops: readonly DocumentOp[],
  ) => Result<TVerified, DocumentOpRefusal>;
};

export const compileCanonicalComments = <
  TVerified extends VerifiedCommentBatch = VerifiedCommentBatch,
>({
  document,
  command,
  idLease,
  verifyBatch,
}: CompileCanonicalCommentsOptions<TVerified>):
  | Err<never, CanonicalCommentError>
  | Ok<
      {
        ops: DocumentOp[];
        document: Document;
        commentId: number | undefined;
        verifiedBatches: TVerified[];
      },
      never
    > => {
  const current = document.package.document.comments ?? [];
  const byId = new Map(current.map((comment) => [comment.id, comment]));
  const ops: DocumentOp[] = [];
  let commentId: number | undefined;
  switch (command.type) {
    case "create": {
      ops.push({
        type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
        comment: command.comment,
        anchor: command.anchor,
      });
      commentId = command.comment.id;
      break;
    }
    case "update":
      ops.push({
        type: DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT,
        id: command.id,
        content: command.content,
      });
      break;
    case "resolve": {
      // A thread already in the asked state stays as it is: resolving a
      // resolved thread, or reopening an open one, changes nothing.
      const comment = byId.get(command.id);
      if (
        comment !== undefined &&
        (comment.done === true) === (command.status === "resolved")
      )
        break;
      ops.push({
        type: DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION,
        id: command.id,
        status: command.status,
      });
      break;
    }
    case "delete": {
      const comment = byId.get(command.id);
      if (!comment) return refuse("The comment no longer exists.");
      ops.push({
        type: DOCUMENT_OP_TYPES.DELETE_COMMENT,
        id: command.id,
        scope:
          comment.parentId !== undefined && byId.has(comment.parentId)
            ? "reply"
            : "thread",
      });
      break;
    }
    case "replace": {
      const nextById = new Map(
        command.comments.map((comment) => [comment.id, comment]),
      );
      if (nextById.size !== command.comments.length)
        return refuse("Comment ids must be unique.");
      for (const comment of current) {
        if (
          nextById.has(comment.id) &&
          comment.parentId !== undefined &&
          byId.has(comment.parentId) &&
          !nextById.has(comment.parentId)
        )
          return refuse("A retained reply requires its parent thread.");

        if (nextById.has(comment.id)) continue;
        if (
          comment.parentId !== undefined &&
          !nextById.has(comment.parentId) &&
          byId.has(comment.parentId)
        )
          continue;
        ops.push({
          type: DOCUMENT_OP_TYPES.DELETE_COMMENT,
          id: comment.id,
          scope:
            comment.parentId !== undefined && byId.has(comment.parentId)
              ? "reply"
              : "thread",
        });
      }
      const pending = command.comments.filter(
        (comment) => !byId.has(comment.id),
      );
      const available = new Set(
        current
          .filter((comment) => nextById.has(comment.id))
          .map((comment) => comment.id),
      );
      while (pending.length > 0) {
        const index = pending.findIndex(
          (comment) =>
            comment.parentId !== undefined && available.has(comment.parentId),
        );
        if (index < 0)
          return refuse(
            "New controlled comments require an existing anchored parent without cycles.",
          );
        const next = pending.splice(index, 1).at(0);
        if (next === undefined || next.parentId === undefined)
          return refuse("The controlled reply is missing its parent.");
        const { parentId, ...comment } = next;
        ops.push({
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment,
          anchor: { kind: "reply", parentId },
        });
        available.add(next.id);
      }
      for (const next of command.comments) {
        const previous = byId.get(next.id);
        if (!previous) continue;
        const {
          content: priorContent,
          done: priorDone,
          author: priorAuthor,
          initials: priorInitials,
          date: priorDate,
          ...priorMetadata
        } = previous;
        const {
          content: nextContent,
          done: nextDone,
          author: nextAuthor,
          initials: nextInitials,
          date: nextDate,
          ...nextMetadata
        } = next;
        if (canonicalJson(priorMetadata) !== canonicalJson(nextMetadata))
          return refuse(
            "Controlled comment identity and opaque metadata cannot be replaced.",
          );
        const patch = {
          ...(priorAuthor === nextAuthor ? {} : { author: nextAuthor }),
          ...(priorInitials === nextInitials
            ? {}
            : {
                initials: Object.hasOwn(next, "initials") ? nextInitials : null,
              }),
          ...(priorDate === nextDate
            ? {}
            : { date: Object.hasOwn(next, "date") ? nextDate : null }),
        } satisfies NonNullable<UpdateCommentContentOp["patch"]>;
        if (
          canonicalJson(priorContent) !== canonicalJson(nextContent) ||
          Object.keys(patch).length > 0
        )
          ops.push({
            type: DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT,
            id: next.id,
            content: nextContent,
            patch,
          });
        if (priorDone !== nextDone) {
          if (nextDone === undefined)
            return refuse(
              "Resolution changes must name an open or resolved state.",
            );
          ops.push({
            type: DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION,
            id: next.id,
            status: nextDone ? "resolved" : "open",
          });
        }
      }
      break;
    }
    default: {
      const unreachable: never = command;
      return unreachable;
    }
  }
  const compiled: DocumentOp[] = [];
  const verifiedBatches: TVerified[] = [];
  let draft = document;
  for (const op of ops) {
    const materialized = (() => {
      if (op.type !== DOCUMENT_OP_TYPES.CREATE_COMMENT) return Result.ok(op);
      const allocation = allocateCommentAnchorIds(draft, op, idLease);
      if (allocation.isErr()) return Result.err(allocation.error);
      return Result.ok({ ...op, newIds: allocation.value });
    })();
    if (materialized.isErr()) return refuseOp(materialized.error);
    if (verifyBatch !== undefined) {
      const applied = verifyBatch(draft, [materialized.value]);
      if (applied.isErr()) return refuseOp(applied.error);
      verifiedBatches.push(applied.value);
      compiled.push(materialized.value);
      draft = readModel(applied.value.document);
    } else {
      const applied = applyDocumentOps(draft, [materialized.value]);
      if (applied.isErr()) return refuseOp(applied.error);
      compiled.push(materialized.value);
      draft = applied.value.document;
    }
  }
  // A reply, its thread root and a resolved comment are linked through the
  // paragraph id of their last paragraph; the save mints one where the model
  // has none. The command mints it instead, so the model is what saves.
  const threaded = threadedCommentIds(draft.package.document.comments ?? []);
  for (const comment of draft.package.document.comments ?? []) {
    const content = comment.content ?? [];
    const last = content.at(-1);
    if (
      !threaded.has(comment.id) ||
      last === undefined ||
      commentThreadParaId(content.map(({ paraId }) => paraId)) !== undefined
    )
      continue;
    const paraId = canonicalCommentBody(draft, "", idLease).at(0)?.paraId;
    if (paraId === undefined)
      return refuse("No paragraph id is free.", CANONICAL_CONDITION.idSpace);
    const op: DocumentOp = {
      type: DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT,
      id: comment.id,
      content: withThreadParaId(content, paraId),
    };
    if (verifyBatch !== undefined) {
      const applied = verifyBatch(draft, [op]);
      if (applied.isErr()) return refuse(applied.error.message);
      verifiedBatches.push(applied.value);
      compiled.push(op);
      draft = readModel(applied.value.document);
    } else {
      const applied = applyDocumentOps(draft, [op]);
      if (applied.isErr()) return refuse(applied.error.message);
      compiled.push(op);
      draft = applied.value.document;
    }
  }
  return Result.ok({
    ops: compiled,
    document: draft,
    commentId,
    verifiedBatches,
  });
};

export const canonicalCommentBody = (
  document: Document,
  text: string,
  lease?: IdLease,
): Comment["content"] => {
  const occupied = new Set(
    packageParagraphIds(document.package).map((id) => id.toUpperCase()),
  );
  // An exhausted lease gives an id no operation accepts: the edit is refused.
  const id =
    freshLeasedIds({
      lease,
      kind: ID_LEASE_KINDS.PARAGRAPH,
      count: 1,
      taken: (candidate) => occupied.has(formatParaId(candidate)),
    }).at(0) ?? ID_KIND_LIMITS.paragraph;
  return [
    {
      type: "paragraph",
      paraId: formatParaId(id),
      content: [{ type: "run", content: [{ type: "text", text }] }],
    },
  ];
};
