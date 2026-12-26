import * as fc from "fast-check";

import { commonActionArbitraries } from "./browserInputTrace";

export const canonicalBrowserTraceArbitrary = fc.array(
  fc.oneof(...commonActionArbitraries),
  {
    minLength: 1,
    maxLength: 12,
  },
);

export const CANONICAL_BROWSER_HISTORY_REPLAYS = [
  {
    seed: 197,
    path: "1",
    kinds: [
      "imeReplacement",
      "pastePlain",
      "pastePlain",
      "pastePlain",
      "pasteListHtml",
      "typing",
      "imeReplacement",
      "undo",
      "redo",
      "pasteListHtml",
      "historyBurst",
      "pasteHtml",
    ],
  },
  { seed: 131, path: "8:1:0:0", kinds: ["backspace", "pasteWordHtml"] },
  { seed: 347, path: "0:0", kinds: ["enter"] },
  { seed: 29, path: "3:0", kinds: ["enter"] },
  { seed: 431, path: "5:2:4:6:6:6", kinds: ["typing", "historyBurst", "cut"] },
  { seed: 83, path: "1:4:1:1:1", kinds: ["backspace", "historyBurst"] },
  { seed: 197, path: "1:1:2:2:2", kinds: ["typing", "pasteHtml"] },
  { seed: 557, path: "2:2:0:1", kinds: ["backspace", "pasteListHtml"] },
  { seed: 431, path: "8", kinds: ["imeReplacement"] },
  {
    seed: 47,
    path: "4",
    kinds: [
      "redo",
      "imeReplacement",
      "pasteTable",
      "pasteHtml",
      "undo",
      "historyBurst",
      "historyBurst",
      "pastePlain",
      "pastePlain",
      "pastePlain",
    ],
  },
  {
    seed: 131,
    path: "8",
    kinds: [
      "imeReplacement",
      "typing",
      "redo",
      "pasteMultiBlock",
      "pastePlain",
      "backspace",
      "pasteWordHtml",
    ],
  },
  {
    seed: 557,
    path: "18",
    kinds: [
      "imeReplacement",
      "historyBurst",
      "imeReplacement",
      "cut",
      "pasteWordHtml",
      "pasteHtml",
      "pasteMultiBlock",
      "typing",
      "undo",
      "cut",
      "delete",
    ],
  },
  { seed: 1791442067, path: "1", kinds: ["imeReplacement", "pasteListHtml"] },
] as const;

export const CANONICAL_EVALUATION_HISTORY_REPLAY = {
  seed: 263,
  path: "2:1:0:0:0",
  kinds: ["pasteListHtml", "cut"],
} as const;

export const CANONICAL_BROWSER_SAVE_REPLAYS = [
  {
    seed: 11,
    path: "17",
    kinds: ["pasteWordHtml", "pasteListHtml", "backspace"],
  },
  {
    seed: 29,
    path: "2",
    kinds: [
      "cut",
      "cut",
      "typing",
      "delete",
      "pasteListHtml",
      "backspace",
      "pasteHtml",
      "undo",
      "imeReplacement",
      "pasteMultiBlock",
      "undo",
    ],
  },
  {
    seed: 197,
    path: "6",
    kinds: [
      "pasteMultiBlock",
      "backspace",
      "pasteTable",
      "pasteListHtml",
      "backspace",
      "cut",
      "historyBurst",
      "pastePlain",
      "pastePlain",
      "cut",
    ],
  },
  {
    seed: 347,
    path: "17",
    kinds: [
      "pasteListHtml",
      "backspace",
      "delete",
      "pasteWordHtml",
      "enter",
      "typing",
      "pasteHtml",
      "enter",
      "redo",
      "pasteWordHtml",
    ],
  },
  { seed: 11, path: "2:1:1:0:1:1", kinds: ["pasteListHtml", "pastePlain"] },
  { seed: 83, path: "1:1:1:1:1:1:1", kinds: ["pasteListHtml", "historyBurst"] },
  { seed: 131, path: "3:1:2", kinds: ["pasteListHtml", "undo"] },
  CANONICAL_EVALUATION_HISTORY_REPLAY,
  { seed: 557, path: "1:1:0:0", kinds: ["pasteListHtml", "enter"] },
  { seed: 1791183757, path: "5:1:1", kinds: ["pasteListHtml", "pasteHtml"] },
] as const;

/**
 * The actions a seed and shrink path name. A sample walks on from its path
 * through the shrinks beside it, so only its first trace is the named one.
 */
export const canonicalBrowserTraceAt = async ({
  seed,
  path,
}: {
  seed: number;
  path: string;
}) => {
  const [actions] = await fc.sample(canonicalBrowserTraceArbitrary, {
    seed,
    path,
    numRuns: 1,
  });
  if (actions === undefined)
    throw new TypeError("Missing canonical regression trace");
  return actions;
};
