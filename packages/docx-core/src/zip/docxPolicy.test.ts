import { describe, expect, test } from "bun:test";

import {
  DOCX_MAX_ENTRIES,
  readDocxPackage,
  ZipArchive,
  ZipError,
} from "./archive";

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

  test("holds a package to its entry bound", async () => {
    expect(
      await refusal(readDocxPackage(await packageBytes(DOCX_MAX_ENTRIES))),
    ).toBe("accepted");
    expect(
      await refusal(readDocxPackage(await packageBytes(DOCX_MAX_ENTRIES + 1))),
    ).toBe("too-many-entries");
  });
});
