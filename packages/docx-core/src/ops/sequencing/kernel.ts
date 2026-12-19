import { applyBatch } from "./applyBatch";
import { transformBatch } from "./transform";

/**
 * The batch operations a sequencer and its clients run. They take them as an
 * argument so a mutation test can break one for one sequencer or client: a
 * module mock would replace it for every later test in the process.
 */
export type SequencingKernel = {
  applyBatch: typeof applyBatch;
  transformBatch: typeof transformBatch;
};

export const SEQUENCING_KERNEL: SequencingKernel = {
  applyBatch,
  transformBatch,
};
