import { describe, expect, spyOn, test } from "bun:test";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { join, resolve } from "node:path";

import { readZipRecords, systemZipCheck } from "./__tests__/support";
import { ZIP_ENTRY_ORIGINS, ZipArchive, ZipError } from "./archive";
import { streamZipCodec, webZipCodec } from "./codec";

const REPOSITORY_ROOT = resolve(import.meta.dir, "../../../..");
const SYSTEM_CHECK_TIMEOUT_MS = 30_000;

/**
 * Entry hashes JSZip produced for every office fixture in the repository,
 * recorded before the archive module replaced it.
 */
const JSZIP_ENTRIES: Record<string, Record<string, string>> = JSON.parse(
  readFileSync(
    join(import.meta.dir, "__fixtures__/jszip-entries.json"),
    "utf8",
  ),
);

const shortHash = (bytes: Uint8Array): string =>
  createHash("sha256").update(bytes).digest("hex").slice(0, 16);

const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(join(REPOSITORY_ROOT, name)));

const entryHashes = async (
  archive: ZipArchive,
): Promise<Record<string, string>> => {
  const hashes: Record<string, string> = {};
  for (const entry of archive.entries()) {
    hashes[entry.path] = shortHash(await entry.bytes());
  }
  return hashes;
};

describe("fixture archives read the entries JSZip read", () => {
  const fixtures = Object.keys(JSZIP_ENTRIES);

  test("the recorded set covers the repository's office fixtures", () => {
    expect(fixtures.length).toBeGreaterThan(70);
  });

  // "gzip" is the stream codec on runtimes without "deflate-raw" streams.
  const codecs = {
    platform: undefined,
    web: webZipCodec(),
    gzip: streamZipCodec("gzip"),
  } as const;
  for (const [label, codec] of Object.entries(codecs)) {
    test(`${label} codec`, async () => {
      for (const name of fixtures) {
        const archive = await ZipArchive.read(
          fixture(name),
          codec === undefined ? {} : { codec },
        );
        expect({ name, entries: await entryHashes(archive) }).toEqual({
          name,
          entries: JSZIP_ENTRIES[name] ?? {},
        });
        // Entry order is the central directory's, as JSZip reported it.
        expect(archive.paths()).toEqual(Object.keys(JSZIP_ENTRIES[name] ?? {}));
      }
    });
  }
});

describe("writing", () => {
  const SAMPLE = "parity/fixtures/layout-kitchen-sink.docx";

  test("unchanged entries keep their compressed bytes and metadata", async () => {
    const source = fixture(SAMPLE);
    const archive = await ZipArchive.read(source);
    archive.set("word/document.xml", "<w:document/>");
    const output = await archive.generate();

    const before = readZipRecords(source);
    const after = readZipRecords(output);
    expect(after.map(({ path }) => path)).toEqual(
      before.map(({ path }) => path),
    );
    for (const record of after) {
      // SAFETY: the path lists are equal, so every output record has a source.
      const original = before.find(({ path }) => path === record.path)!;
      if (record.path === "word/document.xml") {
        expect(record.data).not.toEqual(original.data);
        continue;
      }
      expect(record.data).toEqual(original.data);
      expect(record.method).toBe(original.method);
      expect(record.crc32).toBe(original.crc32);
      expect(record.dosDateTime).toEqual(original.dosDateTime);
    }
    const reread = await ZipArchive.read(output);
    expect(await reread.entry("word/document.xml")?.text()).toBe(
      "<w:document/>",
    );
  });

  test("a replaced entry keeps its position and no directory entries appear", async () => {
    const archive = new ZipArchive();
    archive.set("word/media/nested/image.png", Uint8Array.of(1, 2, 3));
    archive.set("[Content_Types].xml", "<Types/>");
    archive.set("word/media/nested/image.png", Uint8Array.of(4));
    const reread = await ZipArchive.read(await archive.generate());
    expect(reread.paths()).toEqual([
      "word/media/nested/image.png",
      "[Content_Types].xml",
    ]);
    expect(await reread.entry("word/media/nested/image.png")?.bytes()).toEqual(
      Uint8Array.of(4),
    );
  });

  test("output is reproducible: new entries carry a fixed timestamp", async () => {
    const build = async () => {
      const archive = new ZipArchive();
      archive.set("docProps/core.xml", "<cp:coreProperties/>");
      archive.set("word/document.xml", "<w:document/>", {
        compression: "store",
      });
      return await archive.generate();
    };
    const first = await build();
    expect(await build()).toEqual(first);
    for (const record of readZipRecords(first)) {
      // 2000-01-01 00:00:00 in DOS date and time fields.
      expect(record.dosDateTime).toEqual({
        date: (20 << 9) | (1 << 5) | 1,
        time: 0,
      });
    }
  });

  test("an explicit timestamp is written in UTC", async () => {
    const archive = new ZipArchive();
    archive.set("a.txt", "a", {
      modified: new Date(Date.UTC(2021, 3, 5, 6, 7, 8)),
    });
    const output = await archive.generate();
    const [record] = readZipRecords(output);
    expect(record?.dosDateTime).toEqual({
      date: (41 << 9) | (4 << 5) | 5,
      time: (6 << 11) | (7 << 5) | 4,
    });
    // Read back at DOS resolution: even seconds survive exactly.
    expect((await ZipArchive.read(output)).entry("a.txt")?.modified).toEqual(
      new Date(Date.UTC(2021, 3, 5, 6, 7, 8)),
    );
  });

  test("a generate timestamp replaces every entry's, read or set", async () => {
    const source = await ZipArchive.read(fixture(SAMPLE));
    source.set("word/document.xml", "<w:document/>", {
      modified: new Date(Date.UTC(2021, 0, 1)),
    });
    const output = await source.generate({
      modified: new Date(Date.UTC(2024, 1, 2)),
    });
    const stamp = { date: (44 << 9) | (2 << 5) | 2, time: 0 };
    for (const record of readZipRecords(output)) {
      expect(record.dosDateTime).toEqual(stamp);
    }
  });

  test("a clone edits independently and shares the read bytes", async () => {
    const original = await ZipArchive.read(fixture(SAMPLE));
    const copy = original.clone();
    copy.set("word/document.xml", "<w:document/>");
    copy.delete("[Content_Types].xml");
    expect(original.has("[Content_Types].xml")).toBe(true);
    expect(await original.entry("word/document.xml")?.text()).not.toBe(
      "<w:document/>",
    );
    const passedThrough = readZipRecords(await copy.generate()).find(
      ({ path }) => path === "word/styles.xml",
    );
    const sourceRecord = readZipRecords(fixture(SAMPLE)).find(
      ({ path }) => path === "word/styles.xml",
    );
    expect(passedThrough?.data).toEqual(sourceRecord?.data);
  });

  test("an entry's origin tells read bytes from bytes set since", async () => {
    const copy = (await ZipArchive.read(fixture(SAMPLE))).clone();
    copy.set("word/document.xml", "<w:document/>");
    copy.set("word/added.xml", "<added/>");
    expect(copy.entry("word/styles.xml")?.origin).toBe(ZIP_ENTRY_ORIGINS.READ);
    expect(copy.entry("word/document.xml")?.origin).toBe(
      ZIP_ENTRY_ORIGINS.WRITTEN,
    );
    expect(copy.entry("word/added.xml")?.origin).toBe(
      ZIP_ENTRY_ORIGINS.WRITTEN,
    );
    const reread = await ZipArchive.read(await copy.generate());
    expect(reread.entry("word/document.xml")?.origin).toBe(
      ZIP_ENTRY_ORIGINS.READ,
    );
  });

  test("an entry's deflate level overrides the archive's", async () => {
    const words = ["smlouva", "strana", "článek", "lhůta", "plnění", "cena"];
    let seed = 7;
    const text = Array.from({ length: 50_000 }, () => {
      seed = (seed * 1_103_515_245 + 12_345) % 2_147_483_648;
      return words[seed % words.length];
    }).join(" ");
    const archive = new ZipArchive();
    archive.set("fast.txt", text, { level: 1 });
    archive.set("default.txt", text);
    const [fast, normal] = readZipRecords(await archive.generate({ level: 9 }));
    expect(fast?.data.byteLength).toBeGreaterThan(normal?.data.byteLength ?? 0);
  });

  test("compression applies per entry, archive default first", async () => {
    const text = "repetitive ".repeat(1000);
    const archive = new ZipArchive();
    archive.set("deflated.txt", text);
    archive.set("stored.txt", text, { compression: "store" });
    const deflated = readZipRecords(await archive.generate());
    expect(deflated.map(({ method }) => method)).toEqual([8, 0]);
    const stored = readZipRecords(
      await archive.generate({ compression: "store" }),
    );
    expect(stored.map(({ method }) => method)).toEqual([0, 0]);
  });

  test("text is written as UTF-8 in one piece", async () => {
    const prefixBytes = 16 * 1024 - 1;
    const text = `${"a".repeat(prefixBytes)}\u{1F600}end`;
    const archive = new ZipArchive();
    archive.set("word/document.xml", text);
    const reread = await ZipArchive.read(await archive.generate());
    expect(await reread.entry("word/document.xml")?.text()).toBe(text);
  });

  test("written text reads bypass the public byte copy and keep the entry private", async () => {
    const archive = new ZipArchive();
    archive.set("text.xml", "<original/>");
    const entry = archive.entry("text.xml");
    if (!entry) throw new Error("Missing text");
    (await entry.bytes()).fill(0);
    const bytes = spyOn(entry, "bytes");
    try {
      expect(await entry.text()).toBe("<original/>");
      expect(bytes).not.toHaveBeenCalled();
    } finally {
      bytes.mockRestore();
    }
  });

  test("a byte-order mark survives a text read", async () => {
    const archive = new ZipArchive();
    archive.set("bom.xml", Uint8Array.of(0xef, 0xbb, 0xbf, 0x3c));
    expect(await archive.entry("bom.xml")?.text()).toBe("\uFEFF<");
  });

  test("entry bytes own an exact buffer even when read from a pooled Buffer", async () => {
    const archive = new ZipArchive();
    archive.set("stored.bin", Uint8Array.of(1, 2, 3), { compression: "store" });
    archive.set("deflated.xml", "<w:document/>".repeat(100));
    const generated = await archive.generate();
    // A small Buffer is a view into a shared pool, and Buffer#slice is a view
    // too; an entry's `.buffer` must hold its bytes and nothing else.
    const pooled = Buffer.from(generated);
    const reread = await ZipArchive.read(pooled);
    reread.set("set.bin", Buffer.from([4, 5]));
    for (const entry of reread.entries()) {
      // oxlint-disable-next-line no-await-in-loop -- entries are checked in turn
      const bytes = await entry.bytes();
      expect(bytes.buffer.byteLength).toBe(entry.size);
      // oxlint-disable-next-line no-await-in-loop -- entries are checked in turn
      expect((await entry.arrayBuffer()).byteLength).toBe(entry.size);
    }
  });

  test("written data is copied, so later mutation does not leak in", async () => {
    const data = Uint8Array.of(1, 2, 3);
    const archive = new ZipArchive();
    archive.set("a.bin", data);
    data[0] = 9;
    expect(await archive.entry("a.bin")?.bytes()).toEqual(
      Uint8Array.of(1, 2, 3),
    );
  });

  test("entry names must be relative file paths", () => {
    const archive = new ZipArchive();
    for (const name of [
      "",
      "/abs.xml",
      "../up.xml",
      "a/../../b",
      "a\\b",
      "C:/x",
      "nul\0.xml",
      "folder/",
    ]) {
      expect(() => archive.set(name, "x")).toThrow(ZipError);
    }
  });

  test("non-ASCII names are flagged UTF-8 and read back", async () => {
    const archive = new ZipArchive();
    archive.set("word/media/obrázek.png", Uint8Array.of(1));
    const output = await archive.generate();
    const [record] = readZipRecords(output);
    expect((record?.flags ?? 0) & 0x08_00).toBe(0x08_00);
    expect((await ZipArchive.read(output)).paths()).toEqual([
      "word/media/obrázek.png",
    ]);
  });

  test("the stream codecs write archives the platform reads", async () => {
    for (const codec of [webZipCodec(), streamZipCodec("gzip")]) {
      const archive = new ZipArchive({ codec });
      archive.set("word/document.xml", "<w:document>".repeat(500));
      // oxlint-disable-next-line no-await-in-loop -- each codec is checked in turn
      const reread = await ZipArchive.read(await archive.generate());
      // oxlint-disable-next-line no-await-in-loop -- each codec is checked in turn
      expect(await reread.entry("word/document.xml")?.text()).toBe(
        "<w:document>".repeat(500),
      );
    }
  });

  test.if(systemZipCheck.available)(
    "Info-ZIP and Python accept the output",
    async () => {
      const archive = await ZipArchive.read(fixture(SAMPLE));
      archive.set("word/document.xml", "<w:document/>");
      archive.set("word/media/obrázek.png", Uint8Array.of(1, 2, 3), {
        compression: "store",
      });
      expect(systemZipCheck.check(await archive.generate())).toEqual({
        ok: true,
      });
    },
    // Two external processes start here; a loaded runner can take seconds.
    SYSTEM_CHECK_TIMEOUT_MS,
  );
});
