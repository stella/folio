/**
 * A package may hold any of its XML parts in UTF-16, and reads as the same
 * package in UTF-8: it opens, takes an edit, and saves and reopens alike,
 * whichever parts are in which encoding. A part no edit reaches stays as it was.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { createEmptyDocument } from "../utils/createDocument";
import {
  decodeText,
  encodeUtf16BE,
  encodeUtf16LE,
} from "../utils/textEncoding";
import { createDocx } from "./rezip";

const TEXT = "Žluťoučký kůň 法律 😀";

/** The first paragraph's id, left out so that opening the package mints one. */
const MINTED_ON_OPEN = ' w14:paraId="00000001"';

const PART_ENCODINGS = {
  utf8: undefined,
  littleEndianMarked: { encode: encodeUtf16LE, mark: "﻿" },
  bigEndianMarked: { encode: encodeUtf16BE, mark: "﻿" },
  littleEndianBare: { encode: encodeUtf16LE, mark: "" },
  bigEndianBare: { encode: encodeUtf16BE, mark: "" },
} as const;
type PartEncoding = keyof typeof PART_ENCODINGS;
const PART_ENCODING_NAMES = [
  "utf8",
  "littleEndianMarked",
  "bigEndianMarked",
  "littleEndianBare",
  "bigEndianBare",
] as const satisfies readonly PartEncoding[];

const sourcePackage = (): Promise<ArrayBuffer> => {
  const template = createEmptyDocument();
  return createDocx({
    ...template,
    package: {
      ...template.package,
      document: {
        ...template.package.document,
        content: [TEXT, "Second paragraph."].map((text, index) => ({
          type: "paragraph" as const,
          paraId: `0000000${index + 1}`,
          content: [
            { type: "run" as const, content: [{ type: "text", text }] },
          ],
        })),
      },
    },
  });
};

const withPartEncodings = async (
  source: ArrayBuffer,
  encodingOf: (index: number) => PartEncoding,
): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(source);
  for (const [index, entry] of zip.entries().entries()) {
    const encoding = PART_ENCODINGS[encodingOf(index)];
    if (encoding === undefined || !/\.(?:xml|rels)$/u.test(entry.path))
      continue;
    // oxlint-disable-next-line no-await-in-loop -- the archive is edited in place
    const xml = decodeText(await entry.bytes()).replace(MINTED_ON_OPEN, "");
    const declared = xml.startsWith("<?xml")
      ? xml.replace(/encoding="[^"]*"/u, 'encoding="UTF-16"')
      : `<?xml version="1.0" encoding="UTF-16"?>${xml}`;
    zip.set(entry.path, encoding.encode(encoding.mark + declared));
  }
  return (await zip.generate()).buffer;
};

/** Every part but the core properties, where a save writes its time. */
const partBytes = async (source: ArrayBuffer) => {
  const zip = await ZipArchive.read(source);
  return await Promise.all(
    zip
      .entries()
      .filter(({ path }) => path !== "docProps/core.xml")
      .map(async (entry) => [entry.path, await entry.bytes()]),
  );
};

const editedAndReopened = async (source: ArrayBuffer) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(source, {
    author: "Reviewer",
  });
  const { skipped } = reviewer.applyDocumentOperations(
    {
      version: 1,
      mode: "tracked-changes",
      operations: [
        {
          id: "1",
          type: "replaceInBlock",
          blockId: "00000002",
          find: "Second",
          replace: "Druhý",
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  expect(skipped).toStrictEqual([]);
  const saved = await reviewer.toBuffer();
  const reopened = await FolioDocxReviewer.fromBuffer(saved);
  const changed = reopened
    .getChanges()
    .map(({ type, text }) => ({ type, text }));
  reopened.acceptAll();
  return { changed, content: reopened.getContent().map(({ text }) => text) };
};

test(
  "a package opens, takes an edit and saves alike whichever of its parts are in UTF-16",
  async () => {
    const source = await sourcePackage();
    const expected = await editedAndReopened(source);
    expect(expected.content).toStrictEqual([TEXT, "Druhý paragraph."]);
    await assertProperty(
      fc.asyncProperty(
        fc.array(fc.constantFrom(...PART_ENCODING_NAMES), {
          minLength: 1,
          maxLength: 16,
        }),
        async (encodings) => {
          const encoded = await withPartEncodings(
            source,
            (index) => encodings[index % encodings.length] ?? "utf8",
          );
          expect(await editedAndReopened(encoded)).toStrictEqual(expected);
          const unedited = await FolioDocxReviewer.fromBuffer(encoded);
          expect(await partBytes(await unedited.toBuffer())).toStrictEqual(
            await partBytes(encoded),
          );
        },
      ),
      { id: "packages in UTF-16 open, edit and save as in UTF-8", numRuns: 40 },
    );
  },
  propertyTestTimeout(60_000),
);
