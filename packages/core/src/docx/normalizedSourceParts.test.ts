import { expect, spyOn, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  keepNormalizedSourceParts,
  withNormalizedSourceParts,
} from "./normalizedSourceParts";
import { createDocx } from "./rezip";
import { createSimpleDocument } from "./serializer/documentSerializer";

test("size changes skip hashing before and after the read digest is cached", async () => {
  const path = "word/document.xml";
  const document = createSimpleDocument([{ text: "initial" }]);
  const source = await createDocx(document);
  const zip = await ZipArchive.read(source);
  const original = await zip.entry(path)?.bytes();
  if (!original) throw new Error("Missing document");
  const part = async (text: string) => {
    zip.set(path, text);
    return (await zip.generate()).buffer;
  };
  const read = await part("<normalized/>");
  document.originalBuffer = read;
  await keepNormalizedSourceParts({
    source,
    document,
    originalParts: new Map([[path, original]]),
  });
  const longer = await part("<normalized>edit</normalized>");
  const sameSize = await part("<NORMALIZED/>");
  const digest = spyOn(crypto.subtle, "digest");
  try {
    expect(await withNormalizedSourceParts(longer, document)).toBe(longer);
    expect(digest).not.toHaveBeenCalled();
    expect(await withNormalizedSourceParts(sameSize, document)).toBe(sameSize);
    expect(digest).toHaveBeenCalledTimes(2);
    digest.mockClear();
    expect(await withNormalizedSourceParts(longer, document)).toBe(longer);
    expect(digest).not.toHaveBeenCalled();
    const restored = await ZipArchive.read(
      await withNormalizedSourceParts(read, document),
    );
    expect(await restored.entry(path)?.bytes()).toEqual(original);
  } finally {
    digest.mockRestore();
  }
});
