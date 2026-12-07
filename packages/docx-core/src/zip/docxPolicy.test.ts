import { describe, expect, test } from "bun:test";

import {
  DOCX_MAX_ENTRIES,
  readDocxPackage,
  ZipArchive,
  ZipError,
} from "./archive";
import { repairTruncatedEndOfCentralDirectory } from "./docxPolicy";
import { createZipStream } from "./stream";

const END_RECORD_BYTES = 22;

const packageBytes = async (count = 2): Promise<Uint8Array> => {
  const zip = new ZipArchive();
  for (let index = 0; index < count; index += 1) {
    zip.set(`word/part${String(index)}.xml`, `<p${String(index)}/>`);
  }
  return await zip.generate({ compression: "store" });
};

const refusal = async (read: Promise<unknown>): Promise<string> =>
  await read.then(
    () => "accepted",
    (error: unknown) => {
      if (error instanceof ZipError) return error.reason;
      throw error;
    },
  );

describe("readDocxPackage", () => {
  test("rebuilds an end record cut off after its entry counts", async () => {
    const whole = await packageBytes();
    for (let removed = 1; removed <= END_RECORD_BYTES - 12; removed += 1) {
      const read = await readDocxPackage(
        whole.slice(0, whole.byteLength - removed),
      );
      expect(read.zip.paths()).toEqual(["word/part0.xml", "word/part1.xml"]);
      expect(read.bytes).toEqual(whole);
    }
  });

  test("refuses an end record cut off before its entry counts", async () => {
    const whole = await packageBytes();
    for (
      let removed = END_RECORD_BYTES - 11;
      removed <= END_RECORD_BYTES;
      removed += 1
    ) {
      expect(
        await refusal(
          readDocxPackage(whole.slice(0, whole.byteLength - removed)),
        ),
      ).toBe("malformed");
    }
  });

  test("reads a truncated end record as written when asked to refuse it", async () => {
    const whole = await packageBytes();
    expect(
      await refusal(
        readDocxPackage(whole.slice(0, whole.byteLength - 4), {
          truncatedEndRecord: "refuse",
        }),
      ),
    ).toBe("malformed");
  });

  test("counts files, not the folder records around them, against the entry bound", async () => {
    const bytes = new Uint8Array(
      await new Response(
        createZipStream([
          { path: "word/" },
          { path: "word/media/" },
          { path: "word/media/nested/" },
          { path: "word/document.xml", data: "<d/>" },
        ]),
      ).arrayBuffer(),
    );
    const read = await readDocxPackage(bytes, { limits: { maxEntries: 1 } });
    expect(read.zip.paths()).toEqual(["word/document.xml"]);
  });

  test("holds a package to its entry bound", async () => {
    expect(
      await refusal(readDocxPackage(await packageBytes(DOCX_MAX_ENTRIES))),
    ).toBe("accepted");
    expect(
      await refusal(readDocxPackage(await packageBytes(DOCX_MAX_ENTRIES + 1))),
    ).toBe("too-many-entries");
  });
});

describe("repairTruncatedEndOfCentralDirectory", () => {
  const CENTRAL_HEADER_BYTES = 46;

  /** `headers` empty central headers in a row, then an end record cut after its counts. */
  const headerRun = (headers: number, entryCount: number): Uint8Array => {
    const bytes = new Uint8Array(headers * CENTRAL_HEADER_BYTES + 12);
    const view = new DataView(bytes.buffer);
    for (let index = 0; index < headers; index += 1) {
      view.setUint32(index * CENTRAL_HEADER_BYTES, 0x02_01_4b_50, true);
    }
    const end = headers * CENTRAL_HEADER_BYTES;
    view.setUint32(end, 0x06_05_4b_50, true);
    view.setUint16(end + 8, entryCount, true);
    view.setUint16(end + 10, entryCount, true);
    return bytes;
  };

  test("does work in proportion to the input, however many headers run to the end", () => {
    // Walking every candidate start to the end would visit about 800 million
    // headers here; one pass visits each offset once.
    const headers = 200_000;
    const entryCount = DOCX_MAX_ENTRIES;
    const repaired = repairTruncatedEndOfCentralDirectory(
      headerRun(headers, entryCount),
      DOCX_MAX_ENTRIES,
    );
    expect(repaired).toBeDefined();
    if (repaired === undefined) return;
    const view = new DataView(repaired.buffer);
    const end = headers * CENTRAL_HEADER_BYTES;
    expect(view.getUint32(end + 12, true)).toBe(
      entryCount * CENTRAL_HEADER_BYTES,
    );
    expect(view.getUint32(end + 16, true)).toBe(
      end - entryCount * CENTRAL_HEADER_BYTES,
    );
  });

  test("finds no directory when fewer headers reach the end than the counts name", () => {
    expect(
      repairTruncatedEndOfCentralDirectory(headerRun(100, 101), 4096),
    ).toBeUndefined();
  });
});
