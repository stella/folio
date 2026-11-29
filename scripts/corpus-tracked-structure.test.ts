/**
 * The tracked-structure invariant, over packages built in memory: an
 * editor-shaped table with tracked row insertions and deletions resolves both
 * ways to the structure the raw XML has in that view, and a package with no
 * tracked change is not eligible.
 */

import { describe, expect, test } from "bun:test";

import { parseDocx } from "@stll/folio-core/docx/parser";

import {
  cell,
  deletedRun,
  insertedRun,
  paragraph,
  row,
  table,
  textParagraph,
  wordPackage,
} from "../test/consumer-scenarios/support/structure-fixtures.ts";
import {
  type CorpusInvariantInput,
  DEFAULT_INVARIANT_BUDGET_MS,
} from "./lib/corpus-invariants/contract";
import { runTrackedStructureInvariant } from "./lib/corpus-invariants/tracked-structure";

const inputOf = async (body: string): Promise<CorpusInvariantInput> => {
  const bytes = await wordPackage({ body });
  const buffer = bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  ) as ArrayBuffer;
  return {
    bytes,
    buffer,
    parsed: await parseDocx(buffer.slice(0), { preloadFonts: false }),
    documentPart: "word/document.xml",
    budgetMs: DEFAULT_INVARIANT_BUDGET_MS,
  };
};

const keptRow = (text: string) =>
  row({
    cells: [
      cell({ paragraphs: [textParagraph(`${text} term`)] }),
      cell({ paragraphs: [textParagraph(`${text} meaning`)] }),
    ],
  });

describe("runTrackedStructureInvariant", () => {
  test("tracked rows resolve both ways to the structure the XML has in that view", async () => {
    const body =
      textParagraph("Schedule") +
      table([
        keptRow("First"),
        row({
          tracked: "inserted",
          cells: [
            cell({
              paragraphs: [paragraph({ content: insertedRun("Added term") })],
            }),
            cell({
              paragraphs: [
                paragraph({ content: insertedRun("(a) one;") }),
                paragraph({ content: insertedRun("(b) two.") }),
              ],
            }),
          ],
        }),
        keptRow("Second"),
        row({
          tracked: "deleted",
          cells: [
            cell({
              paragraphs: [paragraph({ content: deletedRun("Gone term") })],
            }),
            cell({
              paragraphs: [paragraph({ content: deletedRun("Gone meaning") })],
            }),
          ],
        }),
        keptRow("Third"),
      ]) +
      textParagraph("After");
    const { failures, timings } = await runTrackedStructureInvariant(
      await inputOf(body),
    );
    expect(failures).toEqual([]);
    expect(Object.keys(timings).sort()).toEqual([
      "accept",
      "accept-check",
      "read",
      "reject",
      "reject-check",
    ]);
  }, 60_000);

  test("a package with no tracked change is not eligible", async () => {
    const { failures, timings } = await runTrackedStructureInvariant(
      await inputOf(
        textParagraph("Plain") +
          table([keptRow("Only")]) +
          textParagraph("End"),
      ),
    );
    expect(failures).toEqual([]);
    expect(Object.keys(timings)).toEqual(["read"]);
  });
});
