import { afterEach, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";

import { ZipArchive } from "@stll/docx-core/zip";

import { bytesToDataUrl } from "../utils/base64";
import { parseDocx } from "./parser";

const FIXTURE = resolve(import.meta.dir, "__fixtures__/header-vml-emf.docx");
const RELATIONSHIPS = "word/_rels/document.xml.rels";

const realDocument: unknown = Reflect.get(globalThis, "document");

afterEach(() => {
  Reflect.set(globalThis, "document", realDocument);
});

// Saving, pasting and comparing know a picture by its source, so a source two
// pictures share would let one stand in for the other.
/** Files that look like their format and that no converter reads. */
const UNREADABLE = {
  emf: (id: number) => {
    const bytes = new Uint8Array(48);
    bytes.set([1, 0, 0, 0, id]);
    bytes.set([0x20, 0x45, 0x4d, 0x46], 40);
    return bytes;
  },
  wmf: (id: number) => Uint8Array.from([0xd7, 0xcd, 0xc6, 0x9a, id, 0, 0, 0]),
  // A TIFF header whose first directory lies past the end of the file.
  tiff: (id: number) =>
    Uint8Array.from([0x49, 0x49, 0x2a, 0, 0xff, 0xff, 0, id]),
} as const;

test.each(["emf", "wmf", "tiff"] as const)(
  "two unreadable %s pictures keep their own sources where pictures are painted",
  async (extension) => {
    const zip = await ZipArchive.read(readFileSync(FIXTURE));
    const relationships = (await zip.entry(RELATIONSHIPS)?.text()) ?? "";
    const pictures = [1, 2].map((id) => ({
      id,
      path: `word/media/unreadable${String(id)}.${extension}`,
      bytes: UNREADABLE[extension](id),
    }));
    for (const { path, bytes } of pictures) {
      zip.set(path, bytes);
    }
    zip.set(
      RELATIONSHIPS,
      relationships.replace(
        "</Relationships>",
        `${pictures.map(({ id }) => `<Relationship Id="rUnreadable${String(id)}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/unreadable${String(id)}.${extension}"/>`).join("")}</Relationships>`,
      ),
    );
    const input = (await zip.generate()).buffer;
    Reflect.set(globalThis, "document", { createElement: () => ({}) });

    const { media } = (await parseDocx(input, { preloadFonts: false })).package;

    for (const { path, bytes } of pictures) {
      const file = media?.get(path);
      expect(file?.dataUrl).toBe(bytesToDataUrl(bytes, file?.mimeType ?? ""));
    }
  },
);
