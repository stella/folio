/** JSON shared by the corpus runner and its isolated edit worker. */
import { z } from "zod";

import type {
  Mode,
  Operation,
} from "./consumer-scenarios/support/operations.ts";

export const editModes = [
  "direct",
  "tracked-changes",
] as const satisfies readonly Mode[];

// Failure identities hash the serialized operations. Preserve their key order
// and operation-specific data, including intentionally malformed edit arguments.
const operation = z
  .record(z.string(), z.unknown())
  .transform((value, ctx): Operation => {
    const { type, id } = value;
    if (
      typeof type !== "string" ||
      (id !== undefined && typeof id !== "string")
    ) {
      ctx.addIssue({
        code: "custom",
        message:
          "Expected an edit operation with a string type and optional string id",
      });
      return z.NEVER;
    }
    return { ...value, type };
  });

const step = z.object({ mode: z.enum(editModes), operation });
export const editSteps = z.array(step);
export type EditStep = z.output<typeof step>;

export const editFailure = z.object({
  class: z.string(),
  signature: z.string(),
  expected: z.string(),
  observed: z.string(),
  /** What the check could not model, one sentence each. */
  gaps: z.array(z.string()),
  operations: editSteps,
});
export type EditFailure = z.output<typeof editFailure>;

const result = z.discriminatedUnion("status", [
  z.object({
    status: z.literal("parsed"),
    attempts: z.int().nonnegative(),
    failures: z.array(editFailure),
  }),
  z.object({
    status: z.literal("unparsed"),
    attempts: z.literal(0),
    failures: z.tuple([]),
  }),
]);
export type EditWorkerResult = z.output<typeof result>;

export const parseWorkerOutput = (text: string): EditWorkerResult =>
  result.parse(JSON.parse(text));
