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
import type { BlockContent, Document, Style } from "../types/document";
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
