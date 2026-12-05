import { Result } from "better-result";
import * as v from "valibot";

import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  DOCUMENT_OP_TYPES,
  EXCLUSIVE_PARTS,
  ID_LEASE_KINDS,
  ID_LEASE_REFUSAL_REASONS,
  type IdBlock,
  type IdLease,
  IdLeaseRefusal,
} from "@stll/docx-core/ops";

import type { CanonicalRoomSubmission } from "./canonicalRoomTransport";

/*
 * What a room's messages look like between two contexts (tabs, a server and
 * its clients): plain JSON. A rejection and a lease refusal are tagged errors
 * in memory and lose their class on the way, so they travel as their fields
 * and are rebuilt on arrival.
 *
 * The frames a room's contexts exchange (`CanonicalRoomFrame`):
 * - `discover`: a client asks which authority serves the room.
 * - `leader`: an authority serves the room under `term`, at `headRev`.
 *   Requests and answers name the term they belong to; a frame of another
 *   term is ignored, so an authority that stepped down is never heard.
 * - `submit`, `answer`: a batch to sequence, and its outcome
 *   (`encodeRoomSubmission`) to the client named in `to`.
 * - `catchUp`, `sequenced`: subscribe after `afterRev`; sequenced batches,
 *   to one client (`to`, a catch-up) or to every client.
 * - `lease`, `leaseAnswer`: an id lease grant (no `kind`) or renewal, and
 *   its answer (`encodeLeaseGrant`, `encodeLeaseRenewal`).
 * - `presence`, `presenceQuery`: a peer's presence state (null when it
 *   leaves), and a request that every peer publish its own again.
 */

const LEASE_KINDS = v.picklist(Object.values(ID_LEASE_KINDS));
const REVISION = v.pipe(v.number(), v.integer(), v.minValue(0));
const ID = v.pipe(v.number(), v.safeInteger(), v.minValue(1));

const REJECTION = v.object({
  reason: v.picklist(Object.values(BATCH_REJECTION_REASONS)),
  message: v.string(),
  opId: v.exactOptional(v.string()),
  opType: v.exactOptional(v.picklist(Object.values(DOCUMENT_OP_TYPES))),
  overType: v.exactOptional(v.picklist(Object.values(DOCUMENT_OP_TYPES))),
  idKind: v.exactOptional(LEASE_KINDS),
  part: v.exactOptional(v.picklist(Object.values(EXCLUSIVE_PARTS))),
});

const SUBMISSION = v.variant("type", [
  v.object({ type: v.literal("ack"), opId: v.string(), rev: REVISION }),
  v.object({
    type: v.literal("reject"),
    opId: v.string(),
    reason: REJECTION,
    headRev: REVISION,
  }),
  v.object({ type: v.literal("disconnected"), opId: v.string() }),
]);

const BLOCK = v.object({ kind: LEASE_KINDS, start: ID, end: ID });

const REFUSAL = v.object({
  reason: v.picklist(Object.values(ID_LEASE_REFUSAL_REASONS)),
  message: v.string(),
  kind: v.exactOptional(LEASE_KINDS),
});

const GRANTED = v.variant("ok", [
  v.object({
    ok: v.literal(true),
    lease: v.object({ blocks: v.array(BLOCK) }),
  }),
  v.object({ ok: v.literal(false), refusal: REFUSAL }),
]);

const RENEWED = v.variant("ok", [
  v.object({ ok: v.literal(true), block: BLOCK }),
  v.object({ ok: v.literal(false), refusal: REFUSAL }),
]);

const TERM = v.pipe(v.number(), v.safeInteger(), v.minValue(1));
const FRAME_REVISION = v.pipe(v.number(), v.safeInteger(), v.minValue(0));
const NAME = v.pipe(v.string(), v.minLength(1));
const FRAME = v.variant("type", [
  v.object({ type: v.literal("discover"), from: NAME }),
  v.object({ type: v.literal("leader"), term: TERM, headRev: FRAME_REVISION }),
  v.object({
    type: v.literal("submit"),
    term: TERM,
    from: NAME,
    batch: v.unknown(),
  }),
  v.object({
    type: v.literal("answer"),
    term: TERM,
    to: NAME,
    outcome: v.unknown(),
  }),
  v.object({
    type: v.literal("catchUp"),
    term: TERM,
    from: NAME,
    afterRev: FRAME_REVISION,
  }),
  v.object({
    type: v.literal("sequenced"),
    term: TERM,
    to: v.exactOptional(NAME),
    batches: v.array(v.unknown()),
  }),
  v.object({
    type: v.literal("lease"),
    term: TERM,
    from: NAME,
    request: NAME,
    actor: NAME,
    kind: v.exactOptional(LEASE_KINDS),
  }),
  v.object({
    type: v.literal("leaseAnswer"),
    term: TERM,
    to: NAME,
    request: NAME,
    answer: v.unknown(),
  }),
  v.object({ type: v.literal("presence"), from: NAME, state: v.unknown() }),
  v.object({ type: v.literal("presenceQuery"), from: NAME }),
]);

/** One message between a room's contexts; the module header lists them. */
export type CanonicalRoomFrame = v.InferOutput<typeof FRAME>;

export const encodeRoomFrame = (frame: CanonicalRoomFrame): string =>
  JSON.stringify(frame);

/** A frame as another context sent it; undefined when it is malformed. */
export const decodeRoomFrame = (
  text: string,
): CanonicalRoomFrame | undefined => {
  const json = Result.try((): unknown => JSON.parse(text));
  if (json.isErr()) return undefined;
  const parsed = v.safeParse(FRAME, json.value);
  return parsed.success ? parsed.output : undefined;
};

export type CanonicalWireSubmission = v.InferOutput<typeof SUBMISSION>;

export const encodeRoomSubmission = (
  outcome: CanonicalRoomSubmission,
): CanonicalWireSubmission => {
  switch (outcome.type) {
    case "ack":
      return { type: "ack", opId: outcome.opId, rev: outcome.rev };
    case "disconnected":
      return { type: "disconnected", opId: outcome.opId };
    case "reject": {
      const { reason } = outcome;
      return {
        type: "reject",
        opId: outcome.opId,
        headRev: outcome.headRev,
        reason: {
          reason: reason.reason,
          message: reason.message,
          ...(reason.opId === undefined ? {} : { opId: reason.opId }),
          ...(reason.opType === undefined ? {} : { opType: reason.opType }),
          ...(reason.overType === undefined
            ? {}
            : { overType: reason.overType }),
          ...(reason.idKind === undefined ? {} : { idKind: reason.idKind }),
          ...(reason.part === undefined ? {} : { part: reason.part }),
        },
      };
    }
    default: {
      const exhaustive: never = outcome;
      return exhaustive;
    }
  }
};

/** A submission's answer as another context sent it; undefined when malformed. */
export const decodeRoomSubmission = (
  value: unknown,
): CanonicalRoomSubmission | undefined => {
  const parsed = v.safeParse(SUBMISSION, value);
  if (!parsed.success) return undefined;
  const outcome = parsed.output;
  switch (outcome.type) {
    case "ack":
    case "disconnected":
      return outcome;
    case "reject":
      return {
        type: "reject",
        opId: outcome.opId,
        headRev: outcome.headRev,
        reason: new BatchRejection(outcome.reason),
      };
    default: {
      const exhaustive: never = outcome;
      return exhaustive;
    }
  }
};

const refusalFields = (refusal: IdLeaseRefusal) => ({
  reason: refusal.reason,
  message: refusal.message,
  ...(refusal.kind === undefined ? {} : { kind: refusal.kind }),
});

export type CanonicalWireLeaseGrant = v.InferOutput<typeof GRANTED>;
export type CanonicalWireLeaseRenewal = v.InferOutput<typeof RENEWED>;

export const encodeLeaseGrant = (
  result: Result<IdLease, IdLeaseRefusal>,
): CanonicalWireLeaseGrant =>
  result.isOk()
    ? { ok: true, lease: { blocks: [...result.value.blocks] } }
    : { ok: false, refusal: refusalFields(result.error) };

export const decodeLeaseGrant = (
  value: unknown,
): Result<IdLease, IdLeaseRefusal> | undefined => {
  const parsed = v.safeParse(GRANTED, value);
  if (!parsed.success) return undefined;
  const answer = parsed.output;
  return answer.ok
    ? Result.ok(answer.lease)
    : Result.err(new IdLeaseRefusal(answer.refusal));
};

export const encodeLeaseRenewal = (
  result: Result<IdBlock, IdLeaseRefusal>,
): CanonicalWireLeaseRenewal =>
  result.isOk()
    ? { ok: true, block: result.value }
    : { ok: false, refusal: refusalFields(result.error) };

export const decodeLeaseRenewal = (
  value: unknown,
): Result<IdBlock, IdLeaseRefusal> | undefined => {
  const parsed = v.safeParse(RENEWED, value);
  if (!parsed.success) return undefined;
  const answer = parsed.output;
  return answer.ok
    ? Result.ok(answer.block)
    : Result.err(new IdLeaseRefusal(answer.refusal));
};

/**
 * The answer a transport gives a lease call it can no longer forward: the
 * room closed or stopped following its journal before the authority
 * answered. Both lease decoders read it as an `unavailable` refusal.
 */
export const UNAVAILABLE_LEASE_ANSWER: CanonicalWireLeaseGrant &
  CanonicalWireLeaseRenewal = {
  ok: false,
  refusal: {
    reason: ID_LEASE_REFUSAL_REASONS.UNAVAILABLE,
    message: "The room closed before its authority answered.",
  },
};

/**
 * A value as JSON carries it: what a structured clone or a Yjs document
 * would otherwise keep (undefined fields, class instances) is dropped here,
 * on the sending side, so every context reads the same thing.
 */
export const toWireJson = (value: unknown): unknown =>
  JSON.parse(JSON.stringify(value));
