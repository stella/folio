import { describe, expect, test } from "bun:test";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import {
  deletedRun,
  insertedRun,
  paragraph,
  run,
  wordPackage,
} from "../test/consumer-scenarios/support/structure-fixtures.ts";
import {
  classify,
  commandResolver,
  type FolioResolver,
  parseCommand,
  type ReferenceResolver,
  runDifferential,
  sha256Of,
  summarizeDifferential,
} from "./lib/review-differential";

const markup = () =>
  wordPackage({
    body: paragraph({
      content: run("Keep ") + insertedRun("added") + deletedRun(" removed"),
    }),
  });
const plain = (text: string) =>
  wordPackage({ body: paragraph({ content: run(text) }) });
const endpoint = { accept: "Keep added", reject: "Keep  removed" } as const;

/** A resolver that writes `text` (or the right endpoint) for every view. */
const folioWriting =
  (text?: string): FolioResolver =>
  async (_input, view) => ({
    ok: true,
    bytes: await plain(text ?? endpoint[view]),
  });
const referenceWriting =
  (text?: string): ReferenceResolver =>
  (inputs, view) =>
    Promise.all(
      inputs.map(async () => ({
        ok: true as const,
        bytes: await plain(text ?? endpoint[view]),
        remaining: false,
      })),
    );

describe("classify", () => {
  test.each([
    [true, true, true, "agree"],
    [false, true, false, "folio-differs"],
    [true, false, false, "reference-differs"],
    [false, false, true, "reader-differs"],
    [false, false, false, "all-differ"],
  ] as const)(
    "%p %p %p → %p",
    (folioReader, referenceReader, folioReference, verdict) => {
      expect(classify({ folioReader, referenceReader, folioReference })).toBe(
        verdict,
      );
    },
  );

  test("without a reference the reader decides; without folio nothing does", () => {
    expect(
      classify({
        folioReader: false,
        referenceReader: null,
        folioReference: null,
      }),
    ).toBe("folio-differs");
    expect(
      classify({
        folioReader: true,
        referenceReader: null,
        folioReference: null,
      }),
    ).toBe("agree");
    expect(
      classify({
        folioReader: null,
        referenceReader: true,
        folioReference: null,
      }),
    ).toBe("unverifiable");
  });
});

describe("reference command", () => {
  test("parses a JSON word list or a spaced command line", () => {
    expect(parseCommand('["bun", "a b.ts"]')).toEqual(["bun", "a b.ts"]);
    expect(parseCommand("  bun  run.ts --x ")).toEqual([
      "bun",
      "run.ts",
      "--x",
    ]);
    expect(() => parseCommand("[1]")).toThrow();
    expect(() => parseCommand(" ")).toThrow();
  });

  test("runs once per view over the manifest and maps status lines", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "reference-"));
    try {
      await writeFile(
        path.join(dir, "accept.docx"),
        await plain(endpoint.accept),
      );
      const stub = path.join(dir, "stub.mjs");
      // Writes the endpoint for the first package, refuses the second and
      // stops before the third.
      await writeFile(
        stub,
        [
          'import { copyFileSync, readFileSync, writeFileSync } from "node:fs";',
          "const [dir, manifestFile] = process.argv.slice(2);",
          'const manifest = JSON.parse(readFileSync(manifestFile, "utf8"));',
          "copyFileSync(`${dir}/${manifest.mode}.docx`, manifest.files[0].target);",
          "writeFileSync(manifest.status, [",
          "  JSON.stringify({ index: 0, ok: true, remaining: true }),",
          '  JSON.stringify({ index: 1, ok: false, error: "refused" }),',
          '].join("\\n") + "\\n");',
        ].join("\n"),
      );
      const resolve = commandResolver([process.execPath, stub, dir]);
      const bytes = await markup();
      const [written, refused, missing] = await resolve(
        [bytes, bytes, bytes],
        "accept",
      );
      expect(written?.ok).toBe(true);
      expect(written?.ok === true && written.remaining).toBe(true);
      expect(refused).toEqual({ ok: false, error: "refused" });
      expect(missing).toEqual({
        ok: false,
        error: "the reference exited (0) before this package",
      });
      const [row] = await runDifferential([{ label: "case", bytes }], {
        views: ["accept"],
        folio: folioWriting(),
        reference: resolve,
      });
      expect(row?.verdict).toBe("agree");
      expect(row?.pending).toEqual({ folio: false, reference: true });
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});

describe("runDifferential", () => {
  test("names the side that stands apart", async () => {
    const input = { label: "case", bytes: await markup() };
    const verdictOf = async (
      folio: FolioResolver,
      reference: ReferenceResolver,
    ) =>
      (
        await runDifferential([input], {
          views: ["accept"],
          folio,
          reference,
        })
      )[0]?.verdict;
    expect(await verdictOf(folioWriting(), referenceWriting())).toBe("agree");
    expect(await verdictOf(folioWriting("Keep"), referenceWriting())).toBe(
      "folio-differs",
    );
    expect(await verdictOf(folioWriting(), referenceWriting("Keep"))).toBe(
      "reference-differs",
    );
    expect(
      await verdictOf(folioWriting("Keep"), referenceWriting("Keep")),
    ).toBe("reader-differs");
    expect(
      await verdictOf(folioWriting("Keep"), referenceWriting("Other")),
    ).toBe("all-differ");
  });

  test("records refusals and failures as unverifiable or reader-only rows", async () => {
    const [refused, failed] = await runDifferential(
      [{ label: "case", bytes: await markup() }],
      {
        views: ["accept"],
        folio: () => Promise.resolve({ ok: false, error: "no" }),
        reference: null,
      },
    ).then(async (rows) => [
      rows[0],
      (
        await runDifferential([{ label: "case", bytes: await markup() }], {
          views: ["accept"],
          folio: folioWriting(),
          reference: (inputs) =>
            Promise.resolve(inputs.map(() => ({ ok: false, error: "crash" }))),
        })
      )[0],
    ]);
    expect(refused?.verdict).toBe("unverifiable");
    expect(refused?.folio).toBe("refused");
    expect(refused?.reference).toBe("skipped");
    expect(failed?.verdict).toBe("agree");
    expect(failed?.reference).toBe("failed");
    expect(failed?.notes).toEqual(["reference: crash"]);
  });

  test("folio's own accept and reject agree with the reader on a plain case", async () => {
    const rows = await runDifferential(
      [{ label: "case", bytes: await markup() }],
      { reference: referenceWriting() },
    );
    expect(rows.map(({ view, verdict }) => [view, verdict])).toEqual([
      ["accept", "agree"],
      ["reject", "agree"],
    ]);
  });

  test("checks folio against a curated outcome by the input's digest", async () => {
    const bytes = await markup();
    const dir = await mkdtemp(path.join(tmpdir(), "curated-"));
    try {
      const sha256 = sha256Of(bytes);
      await writeFile(
        path.join(dir, `${sha256}.accept.docx`),
        await plain(endpoint.accept),
      );
      await writeFile(
        path.join(dir, `${sha256}.reject.docx`),
        await plain("x"),
      );
      await writeFile(
        path.join(dir, `${sha256}.json`),
        JSON.stringify({ source: "hand-checked" }),
      );
      const rows = await runDifferential([{ label: "case", bytes }], {
        folio: folioWriting(),
        reference: null,
        curatedDir: dir,
      });
      expect(rows.map((row) => row.curated?.folio)).toEqual([
        "match",
        "mismatch",
      ]);
      expect(rows[0]?.curated?.source).toBe("hand-checked");
      expect(summarizeDifferential(rows).curated).toEqual({
        checked: 2,
        mismatches: 1,
      });
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
