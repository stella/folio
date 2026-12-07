/**
 * A revised paragraph may name a style only the revised document defines.
 * Where the two documents resolve styles in different formatting contexts
 * (their document defaults differ), the comparison still imports that style,
 * stated over the base's defaults: a reference the result never defines
 * renders as the default paragraph style, losing a heading's outline level or
 * a list style's numbering.
 */
import { describe, expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createDocx } from "../docx/rezip";
import type {
  BlockContent,
  Document,
  Style,
  StyleDefinitions,
} from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { compareDocx } from "./compare";

const OPTIONS = {
  author: "Style reviewer",
  timestamp: "2026-12-07T12:00:00.000Z",
} as const;

const NORMAL = {
  styleId: "Normal",
  type: "paragraph",
  name: "Normal",
  default: true,
} as const satisfies Style;

const LOCAL_HEADING: Style = {
  styleId: "LocalHeading",
  type: "paragraph",
  name: "Local heading",
  basedOn: "Normal",
  pPr: { keepNext: true, outlineLevel: { kind: "heading", level: 1 } },
  rPr: { bold: true },
};

const paragraph = (text: string, styleId?: string): BlockContent => ({
  type: "paragraph",
  ...(styleId === undefined ? {} : { formatting: { styleId } }),
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

type ContextDocumentOptions = {
  /** The document default space after a paragraph, in twips: the formatting context. */
  spaceAfter: number;
  styles: readonly Style[];
  content: readonly BlockContent[];
};

const contextDocument = ({
  spaceAfter,
  styles,
  content,
}: ContextDocumentOptions): Promise<ArrayBuffer> => {
  const document: Document = createEmptyDocument();
  document.package.styles = {
    docDefaults: { pPr: { spaceAfter }, rPr: { fontSize: 22 } },
    styles: [NORMAL, ...styles],
  };
  document.package.document.content = [...content];
  return createDocx(document);
};

const LOCAL_EMPHASIS: Style = {
  styleId: "LocalEmphasis",
  type: "paragraph",
  name: "Local emphasis",
  basedOn: "Normal",
  pPr: { alignment: "center" },
  rPr: { bold: true },
};

const compared = async (style: Style) => {
  const result = await compareDocx(
    await contextDocument({
      spaceAfter: 160,
      styles: [],
      content: [paragraph("Body text.")],
    }),
    await contextDocument({
      spaceAfter: 0,
      styles: [style],
      content: [paragraph("Scope", style.styleId), paragraph("Body text.")],
    }),
    OPTIONS,
  );
  if (result.isErr()) throw result.error;
  return result.value;
};

describe("a style only the revised document defines", () => {
  test.each([LOCAL_HEADING, LOCAL_EMPHASIS])(
    "is imported across formatting contexts: $styleId",
    async (style) => {
      const { verification, buffer } = await compared(style);
      expect(verification).toEqual({ status: "verified" });
      const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
      const imported = reviewer
        .toDocument()
        .package.styles?.styles.find(
          ({ styleId }) => styleId === style.styleId,
        );
      expect(imported).toMatchObject({ pPr: style.pPr, rPr: style.rPr });
    },
  );
});

/**
 * A table style sits beneath the paragraph's own style and a character style
 * on the paragraph's formatting, so neither restates the document defaults:
 * the base's defaults can state values (kerning, a proofing language) that
 * the target's lack and that no style can state as absent.
 */
const BASE_DEFAULTS = {
  rPr: {
    fontSize: 22,
    kerning: 2,
    language: { val: "en-US", eastAsia: "en-US", bidi: "ar-SA" },
  },
} as const satisfies StyleDefinitions["docDefaults"];

const TARGET_DEFAULTS = {
  rPr: { fontSize: 22 },
} as const satisfies StyleDefinitions["docDefaults"];

const cell = (text: string) => ({
  type: "tableCell" as const,
  content: [paragraph(text)],
});

type DefaultsDocumentOptions = {
  docDefaults: NonNullable<StyleDefinitions["docDefaults"]>;
  styles: readonly Style[];
  content: readonly BlockContent[];
};

const defaultsDocument = ({
  docDefaults,
  styles,
  content,
}: DefaultsDocumentOptions): Promise<ArrayBuffer> => {
  const document: Document = createEmptyDocument();
  document.package.styles = { docDefaults, styles: [NORMAL, ...styles] };
  document.package.document.content = [...content];
  return createDocx(document);
};

describe("a style the documents resolve over different document defaults", () => {
  test("an inserted table keeps its style's conditional cell shading", async () => {
    const result = await compareDocx(
      await defaultsDocument({
        docDefaults: BASE_DEFAULTS,
        styles: [{ styleId: "Grid", type: "table", name: "Grid" }],
        content: [paragraph("Body text.")],
      }),
      await defaultsDocument({
        docDefaults: TARGET_DEFAULTS,
        styles: [
          {
            styleId: "Grid",
            type: "table",
            name: "Grid",
            tblStylePr: [
              {
                type: "firstRow",
                rPr: { bold: true },
                tcPr: { shading: { fill: { rgb: "4472C4" } } },
              },
            ],
          },
        ],
        content: [
          paragraph("Body text."),
          {
            type: "table",
            formatting: { styleId: "Grid", look: { firstRow: true } },
            rows: [
              { type: "tableRow", cells: [cell("Term"), cell("Value")] },
              { type: "tableRow", cells: [cell("Notice"), cell("30 days")] },
            ],
          },
        ],
      }),
      OPTIONS,
    );
    if (result.isErr()) throw result.error;
    expect(result.value.verification).toEqual({ status: "verified" });
    const [table] = (
      await FolioDocxReviewer.fromBuffer(result.value.buffer)
    ).storyTables({ view: "final" });
    expect(table?.node.firstChild?.firstChild?.attrs["backgroundColor"]).toBe(
      "4472C4",
    );
  });

  test("an imported character style carries its own formatting, not the target's defaults", async () => {
    const strong: Style = {
      styleId: "LocalStrong",
      type: "character",
      name: "Local strong",
      rPr: { bold: true },
    };
    const result = await compareDocx(
      await defaultsDocument({
        docDefaults: BASE_DEFAULTS,
        styles: [],
        content: [paragraph("Body text.")],
      }),
      await defaultsDocument({
        docDefaults: TARGET_DEFAULTS,
        styles: [strong],
        content: [
          paragraph("Body text."),
          {
            type: "paragraph",
            content: [
              {
                type: "run",
                formatting: { styleId: strong.styleId },
                content: [{ type: "text", text: "Stressed." }],
              },
            ],
          },
        ],
      }),
      OPTIONS,
    );
    if (result.isErr()) throw result.error;
    expect(result.value.verification).toEqual({ status: "verified" });
    const imported = (await FolioDocxReviewer.fromBuffer(result.value.buffer))
      .toDocument()
      .package.styles?.styles.find(({ styleId }) => styleId === strong.styleId);
    expect(imported?.rPr).toEqual({ bold: true });
  });
});
