import { panic } from "better-result";

import type { Comment } from "../types/document";
import { cloneParagraphWithPropertySource } from "./paragraphPropertySource";

/** A thread key belongs to a new paragraph. Readers can cache the old record's IDs. */
export const withThreadParaId = (
  content: Comment["content"],
  paraId: string,
) => {
  const last = content.at(-1) ?? panic("A thread needs a comment paragraph");
  return [
    ...content.slice(0, -1),
    cloneParagraphWithPropertySource(last, { paraId }),
  ];
};
