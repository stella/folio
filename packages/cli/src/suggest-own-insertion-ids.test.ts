import { expect, setDefaultTimeout, test } from "bun:test";

import { FolioDocxReviewer } from "@stll/folio-core/server";

import { DISK_SYNC_TEST_TIMEOUT_MS } from "../../../test/disk-sync-timeout";
import { makeTempDir } from "./__tests__/fixtures";
import { captureIo, envelopeOf } from "./__tests__/io";
import { writePackage } from "./__tests__/package-fixtures";
import { runFolioCli } from "./cli";

setDefaultTimeout(DISK_SYNC_TEST_TIMEOUT_MS);

/** The author `captureIo` gives every command. */
const AUTHOR = "Test Reviewer";
const PARAGRAPHS = 4;

const paraId = (index: number) => (0x10000001 + index).toString(16);

/**
 * Paragraph `index`: plain words around a pending insertion of `AUTHOR`'s,
 * under revision ids spaced the way a long review history leaves them.
 */
const paragraph = (index: number) =>
  `<w:p w14:paraId="${paraId(index)}">` +
  `<w:r><w:t xml:space="preserve">Plain${index} words </w:t></w:r>` +
  `<w:ins w:id="${10 * index + 3}" w:author="${AUTHOR}" w:date="2026-01-05T10:00:00Z">` +
  `<w:r><w:t xml:space="preserve">lead${index} added${index} text </w:t></w:r></w:ins>` +
  `<w:r><w:t xml:space="preserve">tail${index}</w:t></w:r></w:p>`;

type Target = "plain" | "ownInsertion";

/** Every assignment of a target to each paragraph. */
const targetSets = (): Target[][] =>
  Array.from({ length: 2 ** PARAGRAPHS }, (_slot, mask) =>
    Array.from({ length: PARAGRAPHS }, (_paragraph, index) =>
      (mask >> index) % 2 === 1 ? "ownInsertion" : "plain",
    ),
  );

const run = async (args: string[]) => {
  const captured = captureIo();
  const exit = await runFolioCli(args, captured.io);
  return { exit, stdout: captured.stdout() };
};

const suggest = (file: string, operations: unknown[]) =>
  run([
    "suggest",
    file,
    "--operations",
    JSON.stringify(operations),
    "--in-place",
    "--no-expect-version",
    "--allow-repack",
  ]);

const bodyText = async (file: string) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await Bun.file(file).arrayBuffer(),
  );
  return reviewer
    .snapshot()
    .blocks.map(({ text }) => text)
    .join("\n");
};

test.each(targetSets().map((targets) => [targets.join(",")]))(
  "one batch edits plain text and the author's own insertions alike: %s",
  async (label) => {
    const targets = label.split(",");
    const { dir, cleanup } = await makeTempDir();
    try {
      const file = await writePackage(dir, "draft.docx", {
        body: Array.from({ length: PARAGRAPHS }, (_, index) =>
          paragraph(index),
        ).join(""),
      });
      const word = (index: number) =>
        targets[index] === "ownInsertion" ? `added${index}` : `Plain${index}`;
      const operations = targets.map((_, index) => ({
        type: "replaceInBlock",
        blockId: paraId(index),
        find: word(index),
        replace: `${word(index)}X`,
      }));
      const first = await suggest(file, operations);
      expect(first.exit, first.stdout).toBe(0);
      const once = await bodyText(file);
      for (const index of targets.keys())
        expect(once).toContain(`${word(index)}X`);

      // The next call allocates past every id the first one wrote.
      const second = await suggest(
        file,
        targets.map((_, index) => ({
          type: "replaceInBlock",
          blockId: paraId(index),
          find: `tail${index}`,
          replace: `end${index}`,
        })),
      );
      expect(second.exit, second.stdout).toBe(0);
      expect(envelopeOf(second.stdout)["ok"]).toBe(true);
    } finally {
      await cleanup();
    }
  },
);

test("a replaceAll that runs into the author's own insertions applies whole", async () => {
  const { dir, cleanup } = await makeTempDir();
  try {
    const file = await writePackage(dir, "draft.docx", {
      body: Array.from({ length: PARAGRAPHS }, (_, index) =>
        paragraph(index),
      ).join(""),
    });
    const applied = await suggest(file, [
      { type: "replaceAll", find: "text", replace: "wording" },
      { type: "replaceAll", find: "words", replace: "terms" },
    ]);
    expect(applied.exit, applied.stdout).toBe(0);
    const text = await bodyText(file);
    expect(text).not.toContain("text");
    expect(text).not.toContain("words");
  } finally {
    await cleanup();
  }
});
