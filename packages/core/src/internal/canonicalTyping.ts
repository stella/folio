import type { TextPosition } from "@stll/docx-core/ops";

/** Input meaning belongs to the producer, not the compiled operation shape. */
export type CanonicalTyping = {
  at: TextPosition;
  after: TextPosition;
  text: string;
};

type PublishedTyping = { typing: CanonicalTyping; baseVersion: number };

const published = new WeakMap<object, PublishedTyping>();

export const recordCanonicalTyping = (
  batch: object,
  transaction: object,
  input: PublishedTyping,
): void => {
  published.set(batch, input);
  published.set(transaction, input);
};

export const canonicalTypingOf = (owner: object) => published.get(owner);
