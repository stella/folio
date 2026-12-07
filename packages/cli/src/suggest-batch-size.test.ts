import { expect, setDefaultTimeout, test } from "bun:test";

import { FolioDocxReviewer } from "@stll/folio-core/server";

import { DISK_SYNC_TEST_TIMEOUT_MS } from "../../../test/disk-sync-timeout";
import { makeTempDir } from "./__tests__/fixtures";
import { captureIo, dataOf } from "./__tests__/io";
import { writePackage } from "./__tests__/package-fixtures";
import { runFolioCli } from "./cli";

setDefaultTimeout(DISK_SYNC_TEST_TIMEOUT_MS);

/** Past both the model-facing default and any fixed per-call limit. */
const OPERATIONS = 250;

const paraId = (index: number) => (0x10000001 + index).toString(16);

test.each(["contract", "replaceAll"] as const)(
  "one suggest call applies a %s batch of any size whole",
  async (shape) => {
    const { dir, cleanup } = await makeTempDir();
    try {
      const file = await writePackage(dir, "draft.docx", {
        body: Array.from(
          { length: OPERATIONS },
          (_, index) =>
            `<w:p w14:paraId="${paraId(index)}"><w:r><w:t>Clause ${index} binds the Seller.</w:t></w:r></w:p>`,
        ).join(""),
      });
      const operations =
        shape === "contract"
          ? Array.from({ length: OPERATIONS }, (_, index) => ({
              type: "replaceInBlock",
              blockId: paraId(index),
              find: "Seller",
              replace: "Supplier",
            }))
          : [{ type: "replaceAll", find: "Seller", replace: "Supplier" }];
      const captured = captureIo();
      const exit = await runFolioCli(
        [
          "suggest",
          file,
          "--operations",
          JSON.stringify(operations),
          "--in-place",
          "--no-expect-version",
        ],
        captured.io,
      );
      expect(exit, captured.stdout()).toBe(0);
      const result = dataOf(captured.stdout())["result"];
      expect(result).toMatchObject({ skipped: [] });
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await Bun.file(file).arrayBuffer(),
      );
      const texts = reviewer.snapshot().blocks.map(({ text }) => text);
      expect(texts.filter((text) => text.includes("Supplier"))).toHaveLength(
        OPERATIONS,
      );
    } finally {
      await cleanup();
    }
  },
);
