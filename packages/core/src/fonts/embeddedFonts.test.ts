import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { parseFontTable } from "../docx/fontTableParser";
import { parseDocx } from "../docx/parser";
import { repackDocx } from "../docx/rezip";
import {
  buildEmbeddedFontFamilyMap,
  extractEmbeddedFonts,
  getEmbeddedFontFaces,
  scopeEmbeddedFontFamily,
} from "./embeddedFonts";
import { deobfuscateFont, isValidFontKey } from "./fontDeobfuscation";

const XML_DECLARATION = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`;
const GUID = "{001B70DC-AA60-4AD5-90EC-18A0948E1EAE}";

/**
 * A 64-byte stand-in font: a TrueType sfnt signature (`00 01 00 00`) followed
 * by deterministic filler. We obfuscate it so the extract path must
 * de-obfuscate to recover the recognizable header.
 */
function makeFont(): Uint8Array {
  const font = new Uint8Array(64);
  font.set([0x00, 0x01, 0x00, 0x00], 0);
  for (let i = 4; i < font.length; i++) {
    font[i] = (i * 17 + 5) & 0xff;
  }
  return font;
}

/** Whether the first four bytes are a known SFNT/OpenType signature. */
function hasSfntSignature(bytes: Uint8Array): boolean {
  const tag =
    ((bytes[0] ?? 0) << 24) |
    ((bytes[1] ?? 0) << 16) |
    ((bytes[2] ?? 0) << 8) |
    (bytes[3] ?? 0);
  const SIGNATURES = [
    0x00010000, // TrueType
    0x4f54544f, // 'OTTO' (CFF/OpenType)
    0x74727565, // 'true'
    0x74746366, // 'ttcf' (TrueType collection)
  ];
  return SIGNATURES.includes(tag >>> 0);
}

const CONTENT_TYPES = `${XML_DECLARATION}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
</Types>`;

const PACKAGE_RELS = `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

const DOCUMENT_XML = `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:rPr><w:rFonts w:ascii="My Brand Sans" w:hAnsi="My Brand Sans"/></w:rPr><w:t>Hello</w:t></w:r></w:p>
    <w:sectPr/>
  </w:body>
</w:document>`;

const FONT_TABLE_XML = `${XML_DECLARATION}
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
         xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:font w:name="My Brand Sans">
    <w:family w:val="swiss"/>
    <w:pitch w:val="variable"/>
    <w:embedRegular r:id="rId1" w:fontKey="${GUID}" w:subsetted="true"/>
    <w:embedBold r:id="rId2" w:fontKey="${GUID}"/>
  </w:font>
</w:fonts>`;

const FONT_TABLE_RELS = `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.odttf"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font2.odttf"/>
</Relationships>`;

async function buildDocx(options?: {
  regular?: Uint8Array;
  bold?: Uint8Array;
  fontTableRels?: string;
}): Promise<ArrayBuffer> {
  const zip = new ZipArchive();
  zip.set("[Content_Types].xml", CONTENT_TYPES);
  zip.set("_rels/.rels", PACKAGE_RELS);
  zip.set("word/document.xml", DOCUMENT_XML);
  zip.set("word/fontTable.xml", FONT_TABLE_XML);
  zip.set(
    "word/_rels/fontTable.xml.rels",
    options?.fontTableRels ?? FONT_TABLE_RELS,
  );
  if (options?.regular) {
    zip.set("word/fonts/font1.odttf", options.regular);
  }
  if (options?.bold) {
    zip.set("word/fonts/font2.odttf", options.bold);
  }
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
}

describe("deobfuscateFont", () => {
  test("XOR is symmetric: obfuscate then de-obfuscate returns the original", () => {
    const font = makeFont();
    const obfuscated = deobfuscateFont(font, GUID);
    // The header bytes change; the tail past byte 32 is untouched.
    expect(Array.from(obfuscated.slice(0, 4))).not.toEqual([
      0x00, 0x01, 0x00, 0x00,
    ]);
    expect(Array.from(obfuscated.slice(32))).toEqual(
      Array.from(font.slice(32)),
    );

    const restored = deobfuscateFont(obfuscated, GUID);
    expect(Array.from(restored)).toEqual(Array.from(font));
  });

  test("does not mutate its input", () => {
    const font = makeFont();
    const copy = new Uint8Array(font);
    deobfuscateFont(font, GUID);
    expect(Array.from(font)).toEqual(Array.from(copy));
  });

  test("throws on an invalid key", () => {
    expect(() => deobfuscateFont(makeFont(), "not-a-guid")).toThrow();
  });

  test("isValidFontKey accepts a GUID with or without braces/hyphens, rejects junk", () => {
    expect(isValidFontKey(GUID)).toBe(true);
    expect(isValidFontKey("001B70DCAA604AD590EC18A0948E1EAE")).toBe(true);
    expect(isValidFontKey(undefined)).toBe(false);
    expect(isValidFontKey("{too-short}")).toBe(false);
  });
});

// One reader owns `word/fontTable.xml`. The embed refs used to be re-parsed
// here because the model kept only the relationship id and dropped the
// `w:fontKey` the binary cannot be decoded without; the model holds both now,
// so there is one walk and no mirror to drift.
describe("the font-table reader", () => {
  test("reads the font name and each embed's rel id / key / subsetted flag", () => {
    const entries = parseFontTable(FONT_TABLE_XML)?.fonts ?? [];
    expect(entries).toHaveLength(1);
    const brand = entries[0];
    expect(brand?.name).toBe("My Brand Sans");
    expect(brand?.embedRegular).toEqual({
      id: "rId1",
      fontKey: GUID,
      subsetted: true,
    });
    expect(brand?.embedBold).toEqual({ id: "rId2", fontKey: GUID });
    expect(brand?.embedItalic).toBeUndefined();
  });

  test("reads nothing from missing/blank input", () => {
    expect(parseFontTable(null)).toBeUndefined();
    expect(parseFontTable("   ")).toBeUndefined();
  });
});

describe("getEmbeddedFontFaces", () => {
  const font = makeFont();
  const obfuscated = deobfuscateFont(font, GUID);

  test("de-obfuscates each declared face with the right family/style/weight", () => {
    const fonts = new Map<string, ArrayBuffer>([
      ["word/fonts/font1.odttf", obfuscated.buffer],
      ["word/fonts/font2.odttf", obfuscated.buffer],
    ]);
    const faces = getEmbeddedFontFaces(
      {
        fontTableXml: FONT_TABLE_XML,
        fontTableRelsXml: FONT_TABLE_RELS,
        fonts,
      },
      "nonce",
    );

    expect(faces).toHaveLength(2);
    const regular = faces.find((f) => f.weight === 400 && f.style === "normal");
    const bold = faces.find((f) => f.weight === 700 && f.style === "normal");
    // `family` is the per-document SCOPED name — never the raw DOCX name, so
    // an embedded face cannot shadow a same-named host/system font (e.g. an
    // embedded "Arial") via the global `document.fonts`.
    expect(regular?.family).toBe(
      scopeEmbeddedFontFamily("nonce", "My Brand Sans"),
    );
    expect(regular?.originalFamily).toBe("My Brand Sans");
    expect(regular?.subsetted).toBe(true);
    expect(bold?.subsetted).toBe(false);
    // The de-obfuscated bytes are a valid SFNT font, byte-identical to the input.
    expect(hasSfntSignature(regular?.bytes ?? new Uint8Array())).toBe(true);
    expect(Array.from(regular?.bytes ?? new Uint8Array())).toEqual(
      Array.from(font),
    );
  });

  test("two different docNonces never collide on the same original family", () => {
    const fonts = new Map<string, ArrayBuffer>([
      ["word/fonts/font1.odttf", obfuscated.buffer],
    ]);
    const facesA = getEmbeddedFontFaces(
      {
        fontTableXml: FONT_TABLE_XML,
        fontTableRelsXml: FONT_TABLE_RELS,
        fonts,
      },
      "doc-a",
    );
    const facesB = getEmbeddedFontFaces(
      {
        fontTableXml: FONT_TABLE_XML,
        fontTableRelsXml: FONT_TABLE_RELS,
        fonts,
      },
      "doc-b",
    );
    expect(facesA[0]?.family).not.toBe(facesB[0]?.family);
    expect(facesA[0]?.originalFamily).toBe(facesB[0]?.originalFamily);
  });

  test("skips a face whose binary is missing, keeps the resolvable one", () => {
    const fonts = new Map<string, ArrayBuffer>([
      ["word/fonts/font1.odttf", obfuscated.buffer],
    ]);
    const faces = getEmbeddedFontFaces({
      fontTableXml: FONT_TABLE_XML,
      fontTableRelsXml: FONT_TABLE_RELS,
      fonts,
    });
    expect(faces.map((f) => f.weight)).toEqual([400]);
  });

  test("no rels or no font binaries → no faces", () => {
    const fonts = new Map<string, ArrayBuffer>([
      ["word/fonts/font1.odttf", obfuscated.buffer],
    ]);
    expect(
      getEmbeddedFontFaces({
        fontTableXml: FONT_TABLE_XML,
        fontTableRelsXml: null,
        fonts,
      }),
    ).toEqual([]);
    expect(
      getEmbeddedFontFaces({
        fontTableXml: FONT_TABLE_XML,
        fontTableRelsXml: FONT_TABLE_RELS,
        fonts: new Map(),
      }),
    ).toEqual([]);
  });

  test("resolves a rel target relative to word/ against a leading-slash ZIP key", () => {
    // `Target="fonts/font1.odttf"` is relative to the fontTable part base
    // (`word/`) and must resolve to `word/fonts/font1.odttf`, matched even when
    // the ZIP entry carries a leading slash.
    const fonts = new Map<string, ArrayBuffer>([
      ["/word/fonts/font1.odttf", obfuscated.buffer],
    ]);
    const faces = getEmbeddedFontFaces(
      {
        fontTableXml: FONT_TABLE_XML,
        fontTableRelsXml: FONT_TABLE_RELS,
        fonts,
      },
      "nonce",
    );
    expect(faces.map((f) => f.weight)).toEqual([400]);
    expect(faces[0]?.family).toBe(
      scopeEmbeddedFontFamily("nonce", "My Brand Sans"),
    );
    expect(faces[0]?.originalFamily).toBe("My Brand Sans");
  });

  test("resolves a leading-slash absolute rel target", () => {
    const absoluteRels = `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="/word/fonts/font1.odttf"/>
</Relationships>`;
    const fonts = new Map<string, ArrayBuffer>([
      ["word/fonts/font1.odttf", obfuscated.buffer],
    ]);
    const faces = getEmbeddedFontFaces({
      fontTableXml: FONT_TABLE_XML,
      fontTableRelsXml: absoluteRels,
      fonts,
    });
    expect(faces.map((f) => f.weight)).toEqual([400]);
  });

  test("resolves a rel target that walks up out of word/ (../fonts/...)", () => {
    const traversalRels = `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="../fonts/font1.odttf"/>
</Relationships>`;
    // `word/` + `../fonts/font1.odttf` collapses to `fonts/font1.odttf`.
    const fonts = new Map<string, ArrayBuffer>([
      ["fonts/font1.odttf", obfuscated.buffer],
    ]);
    const faces = getEmbeddedFontFaces({
      fontTableXml: FONT_TABLE_XML,
      fontTableRelsXml: traversalRels,
      fonts,
    });
    expect(faces.map((f) => f.weight)).toEqual([400]);
  });
});

/**
 * A minimal sfnt with only `head` and `OS/2`, enough to state a face's weight:
 * `usWeightClass`, the `fsSelection` bold bit and the `macStyle` bold bit.
 */
function makeStyledFont(style: {
  weightClass: number;
  fsSelectionBold?: boolean;
  macStyleBold?: boolean;
}): Uint8Array {
  const headLength = 54;
  const os2Length = 78;
  const directoryEnd = 12 + 2 * 16;
  const headOffset = directoryEnd;
  const os2Offset = headOffset + 56;
  const font = new Uint8Array(os2Offset + os2Length + 2);
  const view = new DataView(font.buffer);
  view.setUint32(0, 0x00010000);
  view.setUint16(4, 2);
  const tables = [
    ["OS/2", os2Offset, os2Length],
    ["head", headOffset, headLength],
  ] as const;
  tables.forEach(([tag, offset, length], index) => {
    const entry = 12 + index * 16;
    for (let char = 0; char < 4; char++) {
      view.setUint8(entry + char, tag.charCodeAt(char));
    }
    view.setUint32(entry + 8, offset);
    view.setUint32(entry + 12, length);
  });
  view.setUint16(headOffset + 44, style.macStyleBold ? 1 : 0);
  view.setUint16(os2Offset + 4, style.weightClass);
  view.setUint16(os2Offset + 62, style.fsSelectionBold ? 1 << 5 : 1 << 6);
  return font;
}

describe("a bold slot whose face is regular", () => {
  const fontTable = (embeds: string) => `${XML_DECLARATION}
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
         xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:font w:name="My Brand Sans">${embeds}</w:font>
</w:fonts>`;
  const REGULAR_SLOT = `<w:embedRegular r:id="rId1" w:fontKey="${GUID}"/>`;
  const BOLD_SLOT = `<w:embedBold r:id="rId2" w:fontKey="${GUID}"/>`;
  const regularFace = makeStyledFont({ weightClass: 400 });

  const facesOf = (embeds: string, boldSlotFace: Uint8Array) =>
    getEmbeddedFontFaces(
      {
        fontTableXml: fontTable(embeds),
        fontTableRelsXml: FONT_TABLE_RELS,
        fonts: new Map<string, ArrayBuffer>([
          ["word/fonts/font1.odttf", deobfuscateFont(regularFace, GUID).buffer],
          [
            "word/fonts/font2.odttf",
            deobfuscateFont(boldSlotFace, GUID).buffer,
          ],
        ]),
      },
      "nonce",
    ).map(({ weight, style }) => ({ weight, style }));

  test("registers as regular when it is the family's only face, so bold is synthesized", () => {
    expect(facesOf(BOLD_SLOT, regularFace)).toEqual([
      { weight: 400, style: "normal" },
    ]);
  });

  test("gives way to the face in the regular slot", () => {
    expect(facesOf(REGULAR_SLOT + BOLD_SLOT, regularFace)).toEqual([
      { weight: 400, style: "normal" },
    ]);
  });

  test.each([
    ["a bold weight class", { weightClass: 700 }],
    ["the fsSelection bold bit", { weightClass: 400, fsSelectionBold: true }],
    ["the macStyle bold bit", { weightClass: 400, macStyleBold: true }],
  ] as const)("a face marked bold by %s keeps the bold slot", (_, style) => {
    const faces = facesOf(REGULAR_SLOT + BOLD_SLOT, makeStyledFont(style));

    expect(faces.map(({ weight }) => weight)).toEqual([400, 700]);
  });

  test("a face whose tables cannot be read keeps the bold slot", () => {
    const faces = facesOf(REGULAR_SLOT + BOLD_SLOT, makeFont());

    expect(faces.map(({ weight }) => weight)).toEqual([400, 700]);
  });
});

describe("extractEmbeddedFonts (buffer)", () => {
  test("end-to-end: unzips, resolves rels, de-obfuscates to a valid font, scopes the family", async () => {
    const font = makeFont();
    const obfuscated = deobfuscateFont(font, GUID);
    const buffer = await buildDocx({ regular: obfuscated, bold: obfuscated });

    const faces = await extractEmbeddedFonts(buffer, "nonce");
    expect(faces).toHaveLength(2);
    const regular = faces.find((f) => f.weight === 400 && f.style === "normal");
    expect(regular?.family).toBe(
      scopeEmbeddedFontFamily("nonce", "My Brand Sans"),
    );
    expect(regular?.originalFamily).toBe("My Brand Sans");
    expect(hasSfntSignature(regular?.bytes ?? new Uint8Array())).toBe(true);
    expect(Array.from(regular?.bytes ?? new Uint8Array())).toEqual(
      Array.from(font),
    );
  });

  test("a document with no embedded fonts yields an empty list", async () => {
    const zip = new ZipArchive();
    zip.set("[Content_Types].xml", CONTENT_TYPES);
    zip.set("_rels/.rels", PACKAGE_RELS);
    zip.set("word/document.xml", DOCUMENT_XML);
    const buffer = (await zip.generate({ compression: "store" })).buffer;
    expect(await extractEmbeddedFonts(buffer)).toEqual([]);
  });

  test("two loads of the same buffer with no explicit docNonce never collide", async () => {
    // Each call mints its own random nonce (see `getEmbeddedFontFaces`), so
    // even reloading the identical document twice yields distinct scoped
    // families — no stale registration can carry over.
    const font = makeFont();
    const obfuscated = deobfuscateFont(font, GUID);
    const buffer = await buildDocx({ regular: obfuscated });

    const [first, second] = await Promise.all([
      extractEmbeddedFonts(buffer),
      extractEmbeddedFonts(buffer),
    ]);
    expect(first[0]?.family).not.toBe(second[0]?.family);
    expect(first[0]?.originalFamily).toBe(second[0]?.originalFamily);
  });
});

describe("scopeEmbeddedFontFamily / buildEmbeddedFontFamilyMap", () => {
  test("scoped family embeds both the nonce and the original name", () => {
    expect(scopeEmbeddedFontFamily("abc123", "Arial")).toBe(
      "folio-embedded-abc123-Arial",
    );
  });

  test("buildEmbeddedFontFamilyMap maps every face's original name to its scoped family", () => {
    const fonts = new Map<string, ArrayBuffer>([
      ["word/fonts/font1.odttf", deobfuscateFont(makeFont(), GUID).buffer],
      ["word/fonts/font2.odttf", deobfuscateFont(makeFont(), GUID).buffer],
    ]);
    const faces = getEmbeddedFontFaces(
      {
        fontTableXml: FONT_TABLE_XML,
        fontTableRelsXml: FONT_TABLE_RELS,
        fonts,
      },
      "nonce",
    );
    const map = buildEmbeddedFontFamilyMap(faces);
    expect(map.get("My Brand Sans")).toBe(
      scopeEmbeddedFontFamily("nonce", "My Brand Sans"),
    );
    // Never the raw name.
    expect([...map.values()]).not.toContain("My Brand Sans");
  });
});

describe("round-trip preservation", () => {
  test("save keeps fontTable.xml and word/fonts/* byte-identical", async () => {
    const font = makeFont();
    const obfuscated = deobfuscateFont(font, GUID);
    const buffer = await buildDocx({ regular: obfuscated, bold: obfuscated });

    const originalZip = await ZipArchive.read(buffer);
    const originalFontTable = await originalZip
      .entry("word/fontTable.xml")!
      .text();
    const originalFontBytes = new Uint8Array(
      await originalZip.entry("word/fonts/font1.odttf")!.arrayBuffer(),
    );

    const doc = await parseDocx(buffer, { preloadFonts: false });
    const repacked = await repackDocx(doc, { updateModifiedDate: false });

    const outZip = await ZipArchive.read(repacked);
    const outFontTable = await outZip.entry("word/fontTable.xml")!.text();
    const outFontBytes = new Uint8Array(
      await outZip.entry("word/fonts/font1.odttf")!.arrayBuffer(),
    );

    expect(outFontTable).toBe(originalFontTable);
    // Still obfuscated, byte-identical to what we packed.
    expect(Array.from(outFontBytes)).toEqual(Array.from(originalFontBytes));
  });
});
