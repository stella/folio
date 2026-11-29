/**
 * Accepting or rejecting every tracked change keeps the document's structure.
 *
 * For a package whose main story carries tracked changes, `acceptAll()` and
 * `rejectAll()` are run the way `folio accept|reject --all --allow-repack`
 * runs them, and what is saved is read by the raw-XML structure reader
 * (`test/consumer-scenarios/support/structure-signature.ts`): tables and
 * their nesting, rows, the cell grid, which paragraph sits in which cell,
 * section breaks, fields, content controls, text boxes, notes and range
 * anchors. The expected side is the input read by the same reader in the
 * accept or reject view, by view rules written from the OOXML vocabulary;
 * nothing of folio's parser, model or resolver decides it. A text check
 * passes a table flattened into body paragraphs; this one does not.
 *
 * A package with no tracked change is not eligible and records nothing.
 */

import { FolioDocxReviewer } from "@stll/folio-core/server";

import {
  checkResolution,
  hasTrackedMarkup,
  readStories,
} from "../../../test/consumer-scenarios/support/structure-package.ts";
import { describeMismatches } from "../../../test/consumer-scenarios/support/structure-signature.ts";
import {
  type CorpusFailure,
  failureFromAssertion,
  failureFromError,
} from "../corpus-signature";
import {
  type CorpusEvaluatedOutcome,
  type CorpusInvariantInput,
  EXTENDED_CORPUS_INVARIANTS,
  timeStage,
} from "./contract";

const INVARIANT = EXTENDED_CORPUS_INVARIANTS.trackedStructure;

/**
 * The structural half of a mismatch, without the text it quotes: a
 * signature names the kind of loss, so one defect is one row however many
 * files show it.
 */
const shapeOf = (detail: string): string =>
  detail
    .split(" | ")
    .map((part) => {
      const [path = "", message = ""] = part.split(": ");
      const kind = message.split(" ")[0] ?? "";
      return `${path.replaceAll(/\d+/g, "#")} ${kind}`;
    })
    .filter((part, index, all) => all.indexOf(part) === index)
    .slice(0, 3)
    .join("; ");

export const runTrackedStructureInvariant = async (
  input: CorpusInvariantInput,
): Promise<CorpusEvaluatedOutcome> => {
  const timings: Record<string, number> = {};
  const failures: CorpusFailure[] = [];
  const stories = await timeStage(timings, "read", () =>
    readStories(input.bytes),
  );
  if (!hasTrackedMarkup(stories.document))
    return { status: "evaluated", failures, timings };
  for (const view of ["accept", "reject"] as const) {
    try {
      // oxlint-disable-next-line no-await-in-loop -- one resolution at a time, each on a fresh reviewer
      const output = await timeStage(timings, view, async () => {
        const reviewer = await FolioDocxReviewer.fromBuffer(
          input.buffer.slice(0),
        );
        if (view === "accept") reviewer.acceptAll();
        else reviewer.rejectAll();
        const saved = await reviewer.save({ repack: "allow" });
        if (saved.type === "repackRefused")
          throw new Error(`repack refused: ${saved.reason}`);
        return new Uint8Array(saved.buffer);
      });
      // oxlint-disable-next-line no-await-in-loop -- reads the output just written
      const check = await timeStage(timings, `${view}-check`, () =>
        checkResolution({ input: input.bytes, output, view }),
      );
      if (check.mismatches.length > 0)
        failures.push(
          failureFromAssertion(
            INVARIANT,
            `${view}-all changes the structure: ${shapeOf(describeMismatches(check.mismatches))}`,
          ),
        );
    } catch (error) {
      failures.push(failureFromError(INVARIANT, error));
    }
  }
  return { status: "evaluated", failures, timings };
};
