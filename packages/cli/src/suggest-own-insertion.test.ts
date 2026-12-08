import { expect, setDefaultTimeout, test } from "bun:test";

import { FolioDocxReviewer } from "@stll/folio-core/server";

import { DISK_SYNC_TEST_TIMEOUT_MS } from "../../../test/disk-sync-timeout";
import { makeTempDir } from "./__tests__/fixtures";
import { captureIo } from "./__tests__/io";
import { packageTexts, writePackage } from "./__tests__/package-fixtures";
import { runFolioCli } from "./cli";

setDefaultTimeout(DISK_SYNC_TEST_TIMEOUT_MS);

// The author `captureIo` gives the CLI.
const AUTHOR = "Test Reviewer";

test("suggesting over words of one's own pending insertion edits it in place", async () => {
  const { dir, cleanup } = await makeTempDir();
  try {
    const file = await writePackage(dir, "draft.docx", {
      body:
        '<w:p w14:paraId="10000001"><w:r><w:t xml:space="preserve">Clause: </w:t></w:r>' +
        `<w:ins w:id="5" w:author="${AUTHOR}" w:date="2026-01-05T10:00:00Z">` +
        '<w:r><w:t xml:space="preserve">the Buyer may terminate the agreement </w:t></w:r>' +
        "</w:ins><w:r><w:t>on notice.</w:t></w:r></w:p>",
    });
    const captured = captureIo();
    const exit = await runFolioCli(
      [
        "suggest",
        file,
        "--operations",
        JSON.stringify([
          {
            type: "replaceInBlock",
            blockId: "10000001",
            find: "terminate",
            replace: "rescind",
          },
        ]),
        "--in-place",
        "--no-expect-version",
      ],
      captured.io,
    );
    expect(exit, captured.stdout()).toBe(0);
    const bytes = await Bun.file(file).arrayBuffer();
    const xml =
      (await packageTexts(new Uint8Array(bytes))).get("word/document.xml") ??
      "";
    // One insertion, with its id, and no deletion record.
    expect(xml.match(/<w:ins\b[^>]*>/g)).toEqual([
      expect.stringMatching(/\bw:id="5"/),
    ]);
    expect(xml).not.toMatch(/<w:del\b/);
    const inserted = /<w:ins\b[^>]*>(.*?)<\/w:ins>/.exec(xml)?.[1] ?? "";
    expect(inserted.replaceAll(/<[^>]+>/g, "")).toBe(
      "the Buyer may rescind the agreement ",
    );

    const accepted = await FolioDocxReviewer.fromBuffer(bytes);
    accepted.acceptAll();
    expect(accepted.getContent().map(({ text }) => text)).toEqual([
      "Clause: the Buyer may rescind the agreement on notice.",
    ]);
    const rejected = await FolioDocxReviewer.fromBuffer(bytes);
    rejected.rejectAll();
    expect(rejected.getContent().map(({ text }) => text)).toEqual([
      "Clause: on notice.",
    ]);
  } finally {
    await cleanup();
  }
});
