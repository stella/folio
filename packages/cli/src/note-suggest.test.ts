import { expect, setDefaultTimeout, test } from "bun:test";
import { readFile } from "node:fs/promises";

import { FolioDocxReviewer } from "@stll/folio-core/server";

import { DISK_SYNC_TEST_TIMEOUT_MS } from "../../../test/disk-sync-timeout";
import { makeTempDir } from "./__tests__/fixtures";
import { captureIo, dataOf, envelopeOf } from "./__tests__/io";
import { packageTexts, writePackage } from "./__tests__/package-fixtures";
import { runFolioCli } from "./cli";

setDefaultTimeout(DISK_SYNC_TEST_TIMEOUT_MS);

const AUTHOR = "Note Reviewer";
const BLOCK_ID = "10000001";

const text = (value: string) =>
  `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const reference = (kind: "footnote" | "endnote", id: number) =>
  `<w:r><w:${kind}Reference w:id="${String(id)}"/></w:r>`;
const note = (
  kind: "footnote" | "endnote",
  id: number,
  paraId: string,
  words: string,
) =>
  `<w:${kind} w:id="${String(id)}"><w:p w14:paraId="${paraId}">` +
  `<w:r><w:${kind}Ref/></w:r>${text(` ${words}`)}</w:p></w:${kind}>`;
const separators = (kind: "footnote" | "endnote") =>
  `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}>` +
  `<w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;

/** "Seller[^1] and Buyer[^2] agree[^e1]." over two footnotes and one endnote. */
const FIXTURE = {
  body:
    `<w:p w14:paraId="${BLOCK_ID}">` +
    text("Seller") +
    reference("footnote", 1) +
    text(" and Buyer") +
    reference("footnote", 2) +
    text(" agree") +
    reference("endnote", 1) +
    text(".") +
    "</w:p>",
  footnotes:
    separators("footnote") +
    note("footnote", 1, "20000001", "First note.") +
    note("footnote", 2, "20000002", "Second note."),
  endnotes: separators("endnote") + note("endnote", 1, "30000001", "End note."),
};

/** Normal notes of a part by id, each with its live and deleted words. */
const notesOf = (xml: string, kind: "footnote" | "endnote") =>
  Object.fromEntries(
    [
      ...xml.matchAll(
        new RegExp(
          `<w:${kind}\\b(?![^>]*w:type=)[^>]*\\bw:id="(\\d+)"[^>]*>([\\s\\S]*?)</w:${kind}>`,
          "gu",
        ),
      ),
    ].map(([, id, content = ""]) => [
      id,
      {
        text: [...content.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)]
          .map(([, words]) => words)
          .join("")
          .trim(),
        deleted: [...content.matchAll(/<w:delText(?: [^>]*)?>([^<]*)</gu)]
          .map(([, words]) => words)
          .join("")
          .trim(),
      },
    ]),
  );

test("suggest deletes a footnote with its reference as one tracked change", async () => {
  const { dir, cleanup } = await makeTempDir();
  try {
    const file = await writePackage(dir, "notes.docx", FIXTURE);
    const run = async (...args: string[]) => {
      const captured = captureIo();
      const exit = await runFolioCli(args, captured.io);
      return { exit, stdout: captured.stdout() };
    };
    const read = await run("read", file);
    expect(read.exit, read.stdout).toBe(0);
    expect(read.stdout).toContain("Seller[^1] and Buyer[^2] agree[^e1].");
    const version = String(dataOf(read.stdout)["fileVersion"]);
    const suggest = (marker: string) =>
      run(
        "suggest",
        file,
        "--operations",
        JSON.stringify([{ type: "deleteNote", blockId: BLOCK_ID, marker }]),
        "--in-place",
        "--expect-version",
        version,
        "--author",
        AUTHOR,
        // The note part changes, which the paragraph splice cannot write.
        "--allow-repack",
      );

    const before = await readFile(file);
    const invalid = await suggest("Seller");
    expect(envelopeOf(invalid.stdout)["error"]).toMatchObject({
      code: "invalid_input",
    });
    expect(await readFile(file)).toEqual(before);

    const applied = await suggest("[^2]");
    expect(applied.exit, applied.stdout).toBe(0);
    const parts = await packageTexts(await readFile(file));
    const body = parts.get("word/document.xml") ?? "";
    expect(body).toMatch(
      new RegExp(
        `<w:del\\b[^>]*w:author="${AUTHOR}"[^>]*>(?:(?!</w:del>)[\\s\\S])*<w:footnoteReference w:id="2"/>`,
        "u",
      ),
    );
    expect(notesOf(parts.get("word/footnotes.xml") ?? "", "footnote")).toEqual({
      "1": { text: "First note.", deleted: "" },
      "2": { text: "", deleted: "Second note." },
    });
    expect(parts.get("word/footnotes.xml")).toMatch(
      new RegExp(`<w:del\\b[^>]*w:author="${AUTHOR}"`, "u"),
    );
    expect(notesOf(parts.get("word/endnotes.xml") ?? "", "endnote")).toEqual({
      "1": { text: "End note.", deleted: "" },
    });

    const saved = await Bun.file(file).arrayBuffer();
    const accepted = await FolioDocxReviewer.fromBuffer(saved.slice(0));
    accepted.acceptAll();
    expect(accepted.snapshot().blocks[0]?.text).toBe(
      "Seller[^1] and Buyer agree[^e1].",
    );
    const acceptedParts = await packageTexts(
      new Uint8Array(await accepted.toBuffer()),
    );
    expect(
      notesOf(acceptedParts.get("word/footnotes.xml") ?? "", "footnote"),
    ).toEqual({
      "1": { text: "First note.", deleted: "" },
    });

    const rejected = await FolioDocxReviewer.fromBuffer(saved.slice(0));
    rejected.rejectAll();
    expect(rejected.snapshot().blocks[0]?.text).toBe(
      "Seller[^1] and Buyer[^2] agree[^e1].",
    );
    const rejectedParts = await packageTexts(
      new Uint8Array(await rejected.toBuffer()),
    );
    expect(
      notesOf(rejectedParts.get("word/footnotes.xml") ?? "", "footnote"),
    ).toEqual({
      "1": { text: "First note.", deleted: "" },
      "2": { text: "Second note.", deleted: "" },
    });
  } finally {
    await cleanup();
  }
});
