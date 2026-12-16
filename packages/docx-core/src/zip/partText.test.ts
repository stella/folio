import { describe, expect, test } from "bun:test";

import {
  decodeText,
  encodeUtf8,
  encodeUtf16BE,
  encodeUtf16LE,
} from "@stll/utf8-boundaries";

import { decodePartText, readDocxZip, ZipArchive } from "./archive";

const DECLARED = `<?xml version="1.0" encoding='utf-16' standalone="yes"?><a b="encoding=&quot;x&quot;">法</a>`;
const IN_UTF8 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a b="encoding=&quot;x&quot;">法</a>`;

describe("decodePartText", () => {
  for (const [order, encode] of [
    ["little", encodeUtf16LE],
    ["big", encodeUtf16BE],
  ] as const)
    for (const mark of ["", "\uFEFF"])
      test.each([
        { text: DECLARED, read: IN_UTF8 },
        { text: "<a>é</a>", read: "<a>é</a>" },
        {
          text: '<?xml version="1.0"?><a/>',
          read: '<?xml version="1.0"?><a/>',
        },
        { text: IN_UTF8, read: IN_UTF8 },
      ])(
        `UTF-16 ${order} endian ${mark === "" ? "without" : "with"} a mark: $text`,
        ({ text, read }) => {
          expect(decodePartText(encode(mark + text))).toBe(read);
        },
      );

  test("a UTF-8 byte-order mark stays unless the caller drops it", () => {
    const bytes = encodeUtf8("\uFEFF<a>é</a>");
    expect(decodePartText(bytes)).toBe("\uFEFF<a>é</a>");
    expect(decodePartText(bytes, { byteOrderMark: "drop" })).toBe("<a>é</a>");
  });

  test.each([
    { bytes: [0xff, 0xfe, 0, 0, 0x3c, 0, 0, 0] },
    { bytes: [0, 0, 0xfe, 0xff, 0, 0, 0, 0x3c] },
    { bytes: [0xfe, 0xff, 0, 0] },
    { bytes: [0x3c, 0, 0, 0, 0x61, 0, 0, 0] },
    { bytes: [0, 0x3c, 0, 0] },
  ])("UTF-32 is not read as UTF-16: $bytes", ({ bytes }) => {
    const read = Uint8Array.from(bytes);
    expect(decodePartText(read)).toBe(decodeText(read, { ignoreBOM: true }));
  });

  test("what is no character reads as a replacement", () => {
    expect(decodePartText(Uint8Array.of(0x3c, 0, 0, 0xd8, 0x61, 0))).toBe(
      "<\uFFFDa",
    );
    expect(decodePartText(Uint8Array.of(0xff, 0xfe, 0x3c, 0, 0x61))).toBe(
      "<\uFFFD",
    );
  });

  test.each([
    { bytes: [] },
    { bytes: [0x3c] },
    { bytes: [0xff] },
    { bytes: [0xff, 0xfe] },
    { bytes: [0x3c, 0x61] },
  ])("reads a part of few bytes: $bytes", ({ bytes }) => {
    expect(() => decodePartText(Uint8Array.from(bytes))).not.toThrow();
  });
});

test("an entry in UTF-16 reads as text in UTF-8 and is written as it was read", async () => {
  const path = "word/document.xml";
  const bytes = encodeUtf16LE(`\uFEFF${DECLARED}`);
  const zip = new ZipArchive();
  zip.set(path, bytes);
  const read = await readDocxZip(await zip.generate());
  expect(await read.entry(path)?.text()).toBe(IN_UTF8);
  expect(await read.entry(path)?.bytes()).toStrictEqual(bytes);
  const written = await ZipArchive.read(await read.generate());
  expect(await written.entry(path)?.bytes()).toStrictEqual(bytes);
});
