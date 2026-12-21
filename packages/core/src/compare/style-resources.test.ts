import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createDocx } from "../docx/rezip";
import type {
  StyleDefinitions,
  TextFormatting,
  Theme,
} from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { resolveShadingFill } from "../utils/formatToStyle";
import { compareDocx } from "./compare";
import { importReferencedStyleDefinitions } from "./style-resources";

const destinationStyles: StyleDefinitions = {
  docDefaults: { rPr: { fontSize: 22 } },
  styles: [{ styleId: "Normal", type: "paragraph", default: true }],
};

const theme: Theme = { colorScheme: { accent1: "4472C4" } };

const documentWith = async ({
  styles,
  text,
  formatting,
}: {
  styles: StyleDefinitions;
  text: string;
  formatting?: TextFormatting;
}): Promise<ArrayBuffer> => {
  const document = createEmptyDocument();
  document.package.styles = styles;
  document.package.document.content = [
    {
      type: "paragraph",
      paraId: "10000001",
      content: [
        {
          type: "run",
          ...(formatting !== undefined && { formatting }),
          content: [{ type: "text", text }],
        },
      ],
    },
  ];
  return createDocx(document);
};

const stylesXml = async (buffer: ArrayBuffer): Promise<string> => {
  const zip = await ZipArchive.read(buffer);
  const file = zip.entry("word/styles.xml");
  if (!file) throw new Error("Expected styles.xml");
  return file.text();
};

const documentXml = async (buffer: ArrayBuffer): Promise<string> => {
  const zip = await ZipArchive.read(buffer);
  const file = zip.entry("word/document.xml");
  if (!file) throw new Error("Expected document.xml");
  return file.text();
};

describe("referenced comparison style resources", () => {
  test("imports the transitive style closure without changing existing definitions", () => {
    const sourceStyles: StyleDefinitions = {
      ...destinationStyles,
      styles: [
        ...destinationStyles.styles,
        {
          styleId: "BaseCharacter",
          type: "character",
          rPr: { underline: { style: "single" } },
        },
        {
          styleId: "LinkedParagraph",
          type: "paragraph",
          basedOn: "Normal",
          link: "LinkedCharacter",
        },
        {
          styleId: "LinkedCharacter",
          type: "character",
          basedOn: "BaseCharacter",
          link: "LinkedParagraph",
        },
      ],
    };

    const result = importReferencedStyleDefinitions({
      sourceStyles,
      destinationStyles,
      sourceTheme: theme,
      destinationTheme: theme,
      referencedStyleIds: ["LinkedCharacter"],
    });

    expect(result.status).toBe("imported");
    if (result.status !== "imported") return;
    expect(result.importedStyleIds).toEqual([
      "BaseCharacter",
      "LinkedParagraph",
      "LinkedCharacter",
    ]);
    expect(result.styles?.styles).toEqual(sourceStyles.styles);
    expect(result.styleIdMap.get("LinkedCharacter")).toBe("LinkedCharacter");
    expect(destinationStyles.styles).toEqual([
      { styleId: "Normal", type: "paragraph", default: true },
    ]);
  });

  test("materializes an imported paragraph style's effective formatting when document defaults differ", () => {
    const sourceStyles: StyleDefinitions = {
      docDefaults: { rPr: { fontSize: 24 } },
      styles: [
        { styleId: "Normal", type: "paragraph", default: true },
        { styleId: "TargetParagraph", type: "paragraph" },
        { styleId: "TargetCharacter", type: "character", rPr: { bold: true } },
      ],
    };

    const result = importReferencedStyleDefinitions({
      sourceStyles,
      destinationStyles,
      sourceTheme: theme,
      destinationTheme: theme,
      referencedStyleIds: ["TargetParagraph", "TargetCharacter"],
    });

    expect(result.status).toBe("imported");
    if (result.status !== "imported") return;
    const imported = new Map(
      result.styles?.styles.map((style) => [style.styleId, style]),
    );
    // A paragraph style sits on the document defaults, so it carries the
    // target's; a character style sits on the paragraph's formatting, which
    // restating the defaults would override.
    expect(imported.get("TargetParagraph")?.rPr).toEqual({ fontSize: 24 });
    expect(imported.get("TargetCharacter")).toEqual({
      styleId: "TargetCharacter",
      type: "character",
      rPr: { bold: true },
    });
  });

  test("materializes theme font references before importing across themes", () => {
    const sourceTheme: Theme = {
      fontScheme: { minorFont: { latin: "Source Font" } },
    };
    const result = importReferencedStyleDefinitions({
      sourceStyles: {
        ...destinationStyles,
        styles: [
          ...destinationStyles.styles,
          {
            styleId: "TargetCharacter",
            type: "character",
            rPr: {
              fontFamily: { ascii: "Source Font", asciiTheme: "minorAscii" },
            },
          },
        ],
      },
      destinationStyles,
      sourceTheme,
      destinationTheme: {
        fontScheme: { minorFont: { latin: "Destination Font" } },
      },
      referencedStyleIds: ["TargetCharacter"],
    });

    expect(result.status).toBe("imported");
    if (result.status !== "imported") return;
    expect(result.styles?.styles.at(-1)?.rPr?.fontFamily).toEqual({
      ascii: "Source Font",
    });
  });

  test("materializes a locale-specific complex-script theme font", () => {
    const result = importReferencedStyleDefinitions({
      sourceStyles: {
        ...destinationStyles,
        styles: [
          ...destinationStyles.styles,
          {
            styleId: "TargetCharacter",
            type: "character",
            rPr: {
              fontFamily: { csTheme: "minorBidi" },
              language: { bidi: "ar-SA" },
            },
          },
        ],
      },
      destinationStyles,
      sourceTheme: {
        fontScheme: {
          minorFont: {
            latin: "Fallback Font",
            cs: "",
            fonts: { Arab: "Arabic Font" },
          },
        },
      },
      destinationTheme: {
        fontScheme: { minorFont: { latin: "Destination Font" } },
      },
      referencedStyleIds: ["TargetCharacter"],
    });

    expect(result.status).toBe("imported");
    if (result.status !== "imported") return;
    expect(result.styles?.styles.at(-1)?.rPr?.fontFamily).toEqual({
      cs: "Arabic Font",
    });
  });

  test("isolates a target style that reuses a conflicting base identifier", () => {
    const result = importReferencedStyleDefinitions({
      sourceStyles: {
        ...destinationStyles,
        styles: [
          {
            styleId: "Normal",
            type: "paragraph",
            default: true,
            rPr: { bold: true },
          },
        ],
      },
      destinationStyles,
      sourceTheme: theme,
      destinationTheme: theme,
      referencedStyleIds: ["Normal"],
    });

    expect(result.status).toBe("imported");
    if (result.status !== "imported") return;
    expect(result.styleIdMap.get("Normal")).toBe("FolioImportedStyle1");
    expect(result.styles?.styles.at(-1)).toEqual({
      styleId: "FolioImportedStyle1",
      type: "paragraph",
      rPr: { bold: true },
    });
  });

  test("materializes omitted default spacing over conflicting base defaults", () => {
    const result = importReferencedStyleDefinitions({
      sourceStyles: {
        docDefaults: { rPr: { fontSize: 22 } },
        styles: [{ styleId: "Normal", type: "paragraph", default: true }],
      },
      destinationStyles: {
        docDefaults: {
          pPr: {
            spaceBefore: 80,
            spaceAfter: 200,
            lineSpacing: 276,
            lineSpacingRule: "auto",
          },
          rPr: { fontSize: 22 },
        },
        styles: [{ styleId: "Normal", type: "paragraph", default: true }],
      },
      sourceTheme: theme,
      destinationTheme: theme,
      referencedStyleIds: [],
      materializeDefaultParagraphStyle: true,
    });

    expect(result.status).toBe("imported");
    if (result.status !== "imported") return;
    const alias = result.defaultParagraphStyleId;
    expect(alias).toBeDefined();
    expect(result.styles?.styles.at(-1)).toEqual({
      styleId: alias,
      type: "paragraph",
      pPr: {
        spaceBefore: 0,
        spaceAfter: 0,
        spacingExplicit: { before: true, after: true },
        lineSpacing: 240,
        lineSpacingRule: "auto",
      },
      rPr: { fontSize: 22 },
    });
  });

  test("a target character style remains defined after accepting a comparison insertion", async () => {
    const targetStyles: StyleDefinitions = {
      ...destinationStyles,
      styles: [
        ...destinationStyles.styles,
        {
          styleId: "TargetCharacter",
          type: "character",
          rPr: { underline: { style: "double" } },
        },
      ],
    };
    const compared = await compareDocx(
      await documentWith({ styles: destinationStyles, text: "Before" }),
      await documentWith({
        styles: targetStyles,
        text: "After",
        formatting: { styleId: "TargetCharacter" },
      }),
      { author: "compare", timestamp: "2026-09-13T00:00:00.000Z" },
    );
    if (compared.isErr()) throw compared.error;

    expect(await stylesXml(compared.value.buffer)).toContain(
      'w:styleId="TargetCharacter"',
    );
    const pendingZip = await ZipArchive.read(compared.value.buffer);
    const pendingDocument = pendingZip.entry("word/document.xml");
    if (!pendingDocument) throw new Error("Expected document.xml");
    const pendingDocumentXml = await pendingDocument.text();
    expect(pendingDocumentXml).not.toContain("<w:u ");

    const reviewer = await FolioDocxReviewer.fromBuffer(compared.value.buffer);
    reviewer.acceptAll();
    expect(await stylesXml(await reviewer.toBuffer())).toContain(
      'w:styleId="TargetCharacter"',
    );
  });

  test("a tracked restyled replacement rejects to the old authored run formatting", async () => {
    const styles: StyleDefinitions = {
      docDefaults: {
        rPr: { fontFamily: { ascii: "Base Font", hAnsi: "Base Font" } },
      },
      styles: [
        { styleId: "Normal", type: "paragraph", default: true },
        {
          styleId: "Target",
          type: "paragraph",
          rPr: {
            fontFamily: {
              ascii: "Target Font",
              hAnsi: "Target Font",
              eastAsia: "Target Font",
              cs: "Target Font",
            },
            language: { val: "en-US", eastAsia: "en-US", bidi: "ar-SA" },
          },
        },
      ],
    };
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await documentWith({
        styles,
        text: "Styled",
        formatting: { bold: true, boldCs: true },
      }),
    );
    const block = reviewer.snapshot().blocks.at(0);
    if (!block) throw new Error("Expected a source block");
    const result = reviewer.applyOperations(
      [
        {
          id: "style-context",
          type: "replaceBlock",
          blockId: block.id,
          text: "Replacement",
          styleId: "Target",
        },
      ],
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.skipped).toEqual([]);
    const pending = await reviewer.toBuffer();
    const rejected = await FolioDocxReviewer.fromBuffer(pending);
    rejected.rejectAll();
    const rejectedXml = await documentXml(await rejected.toBuffer());
    expect(rejectedXml).not.toContain("<w:rFonts ");
    expect(rejectedXml).not.toContain("<w:lang ");
    expect(rejected.snapshot().blocks.at(0)?.text).toBe("Styled");
    expect(rejected.snapshot().blocks.at(0)?.previewRuns).toEqual(
      (
        await FolioDocxReviewer.fromBuffer(
          await documentWith({
            styles,
            text: "Styled",
            formatting: { bold: true, boldCs: true },
          }),
        )
      )
        .snapshot()
        .blocks.at(0)?.previewRuns,
    );
  });
});

describe("theme references in a style carried across themes", () => {
  const themeWith = ({ latin, ea }: { latin: string; ea: string }): Theme => ({
    colorScheme: { accent1: latin === "Aptos" ? "156082" : "4472C4" },
    fontScheme: {
      majorFont: { latin, ea, cs: "" },
      minorFont: { latin, ea, cs: "" },
    },
  });
  const heading = {
    styleId: "Heading",
    type: "paragraph",
    pPr: {
      borders: {
        bottom: {
          style: "single",
          size: 4,
          color: { rgb: "000000", themeColor: "accent1" },
        },
      },
      shading: {
        pattern: "clear",
        fill: { rgb: "FFFFFF", themeColor: "accent1" },
      },
    },
    rPr: {
      shading: { pattern: "clear", fill: { themeColor: "accent1" } },
      fontFamily: {
        asciiTheme: "majorHAnsi",
        hAnsiTheme: "majorHAnsi",
        eastAsiaTheme: "majorEastAsia",
      },
    },
  } as const satisfies StyleDefinitions["styles"][number];
  const importHeading = (destinationEastAsia: string) =>
    importReferencedStyleDefinitions({
      sourceStyles: {
        ...destinationStyles,
        styles: [...destinationStyles.styles, heading],
      },
      destinationStyles,
      sourceTheme: themeWith({ latin: "Aptos", ea: "" }),
      destinationTheme: themeWith({
        latin: "Calibri",
        ea: destinationEastAsia,
      }),
      referencedStyleIds: ["Heading"],
    });

  test("keeps a font reference both themes resolve alike and states the rest", () => {
    const result = importHeading("");
    expect(result.status).toBe("imported");
    if (result.status !== "imported") return;
    const imported = result.styles?.styles.at(-1);
    expect(imported?.rPr?.fontFamily).toEqual({
      ascii: "Aptos",
      hAnsi: "Aptos",
      eastAsiaTheme: "majorEastAsia",
    });
    expect(imported?.pPr?.borders?.bottom?.color).toEqual({ rgb: "156082" });
    for (const shading of [imported?.pPr?.shading, imported?.rPr?.shading])
      expect(shading).toEqual({ pattern: "clear", fill: { rgb: "156082" } });
    const sourceTheme = themeWith({ latin: "Aptos", ea: "" });
    const destinationTheme = themeWith({ latin: "Calibri", ea: "" });
    expect(resolveShadingFill(heading.pPr.shading, sourceTheme)).toBe(
      "#156082",
    );
    expect(resolveShadingFill(imported?.pPr?.shading, destinationTheme)).toBe(
      "#156082",
    );
  });

  test("refuses a font only the source theme leaves to the application", () => {
    expect(importHeading("SimSun")).toEqual({
      status: "unalignable",
      detail:
        "referenced style Heading has formatting that cannot be materialized: the theme defines no eastAsia font for majorEastAsia",
    });
  });

  test("checks the East Asian layout face as well as the script font", () => {
    const sourceHeading = {
      ...heading,
      rPr: { ...heading.rPr, language: { eastAsia: "ja-JP" } },
    };
    const importJapaneseHeading = (scriptFont: string) =>
      importReferencedStyleDefinitions({
        sourceStyles: {
          ...destinationStyles,
          styles: [...destinationStyles.styles, sourceHeading],
        },
        destinationStyles,
        sourceTheme: {
          fontScheme: {
            majorFont: { ea: "MS Mincho", fonts: { Jpan: scriptFont } },
          },
        },
        destinationTheme: {
          fontScheme: {
            majorFont: { ea: "SimSun", fonts: { Jpan: scriptFont } },
          },
        },
        referencedStyleIds: ["Heading"],
      });

    const result = importJapaneseHeading("MS Mincho");
    expect(result.status).toBe("imported");
    if (result.status === "imported") {
      expect(result.styles?.styles.at(-1)?.rPr?.fontFamily).toMatchObject({
        eastAsia: "MS Mincho",
      });
    }
    expect(importJapaneseHeading("Yu Mincho")).toMatchObject({
      status: "unalignable",
      detail: expect.stringContaining("script and layout fonts differ"),
    });
  });
});
