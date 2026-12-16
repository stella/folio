import { describe, expect, test } from "bun:test";

import {
  FOLIO_XML_RESOURCE_LIMITS,
  XmlResourceLimitError,
} from "@stll/docx-core/xml/limits";
import { ZipArchive } from "@stll/docx-core/zip";
import { encodeUtf16BE, encodeUtf16LE } from "@stll/utf8-boundaries";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createEmptyDocument } from "../utils/createDocument";
import { removeReviewHistory } from "./reviewHistoryRemoval";
import { createDocx } from "./rezip";

const DOCUMENT_PART = "word/document.xml";
const MC =
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';

const sourcePackage = (): Promise<ArrayBuffer> => {
  const template = createEmptyDocument();
  return createDocx({
    ...template,
    package: {
      ...template.package,
      document: {
        ...template.package.document,
        content: ["The fee is due in thirty days.", "Second paragraph."].map(
          (text, index) => ({
            type: "paragraph" as const,
            paraId: `0000000${index + 1}`,
            content: [
              { type: "run" as const, content: [{ type: "text", text }] },
            ],
          }),
        ),
      },
    },
  });
};

const reviewed = async (): Promise<FolioDocxReviewer> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await sourcePackage(), {
    author: "Reviewer",
  });
  const result = reviewer.applyDocumentOperations(
    {
      version: 1,
      mode: "tracked-changes",
      operations: [
        {
          id: "1",
          type: "replaceInBlock",
          blockId: "00000001",
          find: "thirty",
          replace: "sixty",
        },
        {
          id: "2",
          type: "insertAfterBlock",
          blockId: "00000001",
          text: "An added paragraph.",
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  expect(result.skipped).toStrictEqual([]);
  return reviewer;
};

const partTexts = async (
  buffer: ArrayBuffer,
): Promise<ReadonlyMap<string, string>> => {
  const zip = await ZipArchive.read(buffer);
  const texts = new Map<string, string>();
  for (const entry of zip.entries())
    texts.set(entry.path, new TextDecoder().decode(await entry.bytes()));
  return texts;
};

const withDocumentPart = async (
  rewrite: (xml: string) => string | Uint8Array,
): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await sourcePackage());
  const part = zip.entry(DOCUMENT_PART);
  if (!part) throw new TypeError("The package holds no document part.");
  zip.set(DOCUMENT_PART, rewrite(new TextDecoder().decode(await part.bytes())));
  return (await zip.generate()).buffer;
};

const FOLIO_MARKUP = /urn:stella:folio|\sfolio:|Ignorable="[^"]*\bfolio\b/u;

describe("removeReviewHistory", () => {
  test("a save that omits it holds the same tracked changes and none of folio's markup", async () => {
    const reviewer = await reviewed();
    const kept = await reviewer.save();
    const omitted = await reviewer.save({ reviewHistory: "omit" });
    if (kept.type === "repackRefused" || omitted.type === "repackRefused")
      throw new TypeError("The save was refused.");

    expect([...(await partTexts(kept.buffer)).values()].join("")).toMatch(
      FOLIO_MARKUP,
    );
    for (const text of (await partTexts(omitted.buffer)).values())
      expect(text).not.toMatch(FOLIO_MARKUP);

    const [before, after] = await Promise.all(
      [kept, omitted].map(({ buffer }) => FolioDocxReviewer.fromBuffer(buffer)),
    );
    expect(after?.getChanges()).toStrictEqual(before?.getChanges());
    for (const decision of ["accept", "reject"] as const) {
      const texts = [before, after].map((reader) => {
        const fork = reader?.fork();
        if (decision === "accept") fork?.acceptAll();
        else fork?.rejectAll();
        return fork?.getContent().map(({ text }) => text);
      });
      expect(texts[1]).toStrictEqual(texts[0]);
    }
  });

  test("the reviewer keeps its history after a save that omits it", async () => {
    const reviewer = await reviewed();
    const documentPart = async () =>
      (await partTexts(await reviewer.toBuffer())).get(DOCUMENT_PART);
    const before = await documentPart();
    expect(before).toMatch(FOLIO_MARKUP);
    await reviewer.save({ reviewHistory: "omit" });
    expect(await documentPart()).toBe(before);
  });

  test("only the document part changes, and a second removal changes nothing", async () => {
    const source = await (await reviewed()).toBuffer();
    const once = await removeReviewHistory(source);
    const [before, after] = [await partTexts(source), await partTexts(once)];
    expect([...after.keys()]).toStrictEqual([...before.keys()]);
    expect(
      [...before].filter(([path, text]) => after.get(path) !== text),
    ).toHaveLength(1);
    expect(await removeReviewHistory(once)).toBe(once);
  });

  test("a package without folio's markup comes back as it is", async () => {
    const source = await sourcePackage();
    expect(await removeReviewHistory(source)).toBe(source);
  });

  test.each([
    {
      name: "a namespace under another prefix",
      tag: `xmlns:x="urn:stella:folio:review-history:1" x:a="1"`,
      rest: "",
    },
    {
      name: "a namespace spelt with a character reference",
      tag: `xmlns:x="urn:stella:&#102;olio:review-history:1" x:a='1'`,
      rest: "",
    },
    {
      name: "a folio attribute whose value holds a tag end",
      tag: `xmlns:folio="urn:stella:folio:review-history:1" folio:a="b>c"`,
      rest: "",
    },
    {
      name: "a prefix named folio that another namespace binds",
      tag: `xmlns:folio="urn:example:other" folio:a="1"`,
      rest: ` xmlns:folio="urn:example:other" folio:a="1"`,
    },
    {
      name: "the namespace as the default one",
      tag: `xmlns="urn:stella:folio:review-history:1"`,
      rest: "",
    },
    ...["Ignorable", "MustUnderstand"].map((list) => ({
      name: `its prefix in mc:${list}, spelt with a character reference`,
      tag: `xmlns:x="urn:stella:folio:review-history:1" ${MC} mc:${list}="&#x78; w"`,
      rest: ` ${MC} mc:${list}="w"`,
    })),
    ...["PreserveElements", "PreserveAttributes", "ProcessContent"].map(
      (list) => ({
        name: `names under its prefix in mc:${list}`,
        tag: `xmlns:x="urn:stella:folio:review-history:1" ${MC} mc:${list}="x:a x:*"`,
        rest: ` ${MC}`,
      }),
    ),
  ])("resolves $name", async ({ tag, rest }) => {
    const marked = await withDocumentPart((xml) =>
      xml.replace("<w:body>", `<w:body ${tag}>`),
    );
    const part = (await partTexts(await removeReviewHistory(marked))).get(
      DOCUMENT_PART,
    );
    expect(part).toBe(
      (await partTexts(await sourcePackage()))
        .get(DOCUMENT_PART)
        ?.replace("<w:body>", `<w:body${rest}>`),
    );
  });

  test("a part that is folio's as a whole stays", async () => {
    const zip = await ZipArchive.read(await sourcePackage());
    zip.set("customXml/item9.xml", `<a xmlns="urn:stella:folio:x"/>`);
    const source = (await zip.generate()).buffer;
    expect(await removeReviewHistory(source)).toBe(source);
  });

  test("a tag that is mostly white space is read once", async () => {
    const space = " ".repeat(200_000);
    const marked = await withDocumentPart((xml) =>
      xml.replace(
        "<w:body>",
        `<w:body xmlns:x="urn:stella:folio:x"${space}>&#32;`,
      ),
    );
    const part = (await partTexts(await removeReviewHistory(marked))).get(
      DOCUMENT_PART,
    );
    expect(part).toContain(`<w:body${space}>&#32;`);
  });

  test("a part that is no XML stays", async () => {
    const zip = await ZipArchive.read(await sourcePackage());
    zip.set("customXml/item9.xml", "<a urn:stella:folio:");
    const source = (await zip.generate()).buffer;
    expect(await removeReviewHistory(source)).toBe(source);
  });

  for (const [order, encode] of [
    ["little", encodeUtf16LE],
    ["big", encodeUtf16BE],
  ] as const)
    test(`resolves a part in UTF-16 ${order} endian`, async () => {
      const marked = await withDocumentPart((xml) =>
        encode(
          `\uFEFF${xml
            .replace('encoding="UTF-8"', 'encoding="UTF-16"')
            .replace(
              "<w:body>",
              `<w:body xmlns:x="urn:stella:folio:x" x:a="1">`,
            )}`,
        ),
      );
      const part = (await partTexts(await removeReviewHistory(marked))).get(
        DOCUMENT_PART,
      );
      expect(part).toBe(
        (await partTexts(await sourcePackage())).get(DOCUMENT_PART),
      );
    });

  describe("a part nested deeper than folio reads", () => {
    const depth = FOLIO_XML_RESOURCE_LIMITS.maxDepth;
    const nested = `${"<w:sdt>".repeat(depth)}${"</w:sdt>".repeat(depth)}`;

    test.each([
      { name: "its namespace", tag: `xmlns:x="urn:stella:folio:x" x:a="1"` },
      {
        name: "its namespace spelt with a character reference",
        tag: `xmlns:x="urn:stella:&#x66;olio:x" x:a="1"`,
      },
    ])("refuses one that holds $name", async ({ tag }) => {
      const marked = await withDocumentPart((xml) =>
        xml.replace("<w:body>", `<w:body ${tag}>${nested}`),
      );
      const refused = await removeReviewHistory(marked).then(
        () => undefined,
        (error: unknown) => error,
      );
      expect(refused).toBeInstanceOf(XmlResourceLimitError);
      expect(refused).toMatchObject({
        limit: "depth",
        partPath: DOCUMENT_PART,
        allowed: depth,
      });
    });

    test("returns one without its namespace as it is", async () => {
      const source = await withDocumentPart((xml) =>
        xml.replace("<w:body>", `<w:body>&#102;olio ${nested}`),
      );
      expect(await removeReviewHistory(source)).toBe(source);
    });
  });

  test("text that names the namespace stays", async () => {
    const source = await withDocumentPart((xml) =>
      xml.replace("Second paragraph.", `urn:stella:folio:x folio:a="1"`),
    );
    expect(await removeReviewHistory(source)).toBe(source);
  });
});
