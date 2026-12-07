import { describe, expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createDocx } from "../docx/rezip";
import type { Document, NumberingDefinitions } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { compareDocx } from "./compare";

const OPTIONS = {
  author: "Numbering reviewer",
  timestamp: "2026-09-09T12:00:00.000Z",
} as const;

const NORMAL = {
  type: "paragraph",
  styleId: "Normal",
  name: "Normal",
  default: true,
} as const;

const LINKED_STYLE = "ListBulletLinked";
const NUMBERING_STYLE = "ListNumberingStyle";

/**
 * A list whose definition names styles the base does not define: a level's
 * paragraph style, an override level's paragraph style, and the numbering
 * style the abstract defines.
 */
const LINKED_NUMBERING = {
  abstractNums: [
    {
      abstractNumId: 7,
      styleLink: NUMBERING_STYLE,
      levels: [
        { ilvl: 0, numFmt: "bullet", lvlText: "•", pStyle: LINKED_STYLE },
        { ilvl: 1, numFmt: "decimal", lvlText: "%2." },
      ],
    },
  ],
  nums: [
    {
      numId: 7,
      abstractNumId: 7,
      levelOverrides: [
        {
          ilvl: 1,
          lvl: {
            ilvl: 1,
            numFmt: "decimal",
            lvlText: "%2)",
            pStyle: LINKED_STYLE,
          },
        },
      ],
    },
  ],
} as const satisfies NumberingDefinitions;

type DocumentOptions = {
  listed: boolean;
  /** Whether the paragraph names the linked style itself. */
  styled: boolean;
  fontSize: number;
};

const documentWith = ({
  listed,
  styled,
  fontSize,
}: DocumentOptions): Promise<ArrayBuffer> => {
  const document: Document = createEmptyDocument();
  document.package.styles = {
    docDefaults: { rPr: { fontSize } },
    styles: listed
      ? [
          NORMAL,
          { type: "paragraph", styleId: LINKED_STYLE, name: "List Linked" },
          {
            type: "numbering",
            styleId: NUMBERING_STYLE,
            name: "List Numbering",
          },
        ]
      : [NORMAL],
  };
  document.package.document.content = [
    {
      type: "paragraph",
      paraId: "11111111",
      textId: "11111111",
      content: [{ type: "run", content: [{ type: "text", text: "Anchor." }] }],
    },
    ...(listed
      ? [
          {
            type: "paragraph" as const,
            paraId: "22222222",
            textId: "22222222",
            formatting: {
              ...(styled && { styleId: LINKED_STYLE }),
              numPr: { kind: "reference" as const, numId: 7, ilvl: 0 },
            },
            content: [
              {
                type: "run" as const,
                content: [{ type: "text" as const, text: "Listed item." }],
              },
            ],
          },
        ]
      : []),
  ];
  if (listed) document.package.numbering = structuredClone(LINKED_NUMBERING);
  return createDocx(document);
};

/** Every style a numbering definition names, wherever it names one. */
const numberingStyleReferences = (
  numbering: NumberingDefinitions | undefined,
): string[] => {
  const references: string[] = [];
  for (const abstract of numbering?.abstractNums ?? []) {
    if (abstract.styleLink !== undefined) references.push(abstract.styleLink);
    if (abstract.numStyleLink !== undefined)
      references.push(abstract.numStyleLink);
    for (const { pStyle } of abstract.levels)
      if (pStyle !== undefined) references.push(pStyle);
  }
  for (const { levelOverrides } of numbering?.nums ?? []) {
    for (const { lvl } of levelOverrides ?? [])
      if (lvl?.pStyle !== undefined) references.push(lvl.pStyle);
  }
  return references;
};

const resolved = async (buffer: ArrayBuffer, mode: "accept" | "reject") => {
  const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
  if (mode === "accept") reviewer.acceptAll();
  else reviewer.rejectAll();
  return reviewer.toDocument().package;
};

describe("a list whose definition names styles the base lacks", () => {
  test.each([
    { styled: true, sameDefaults: true },
    { styled: false, sameDefaults: true },
    { styled: true, sameDefaults: false },
    { styled: false, sameDefaults: false },
  ])(
    "imports without a dangling style link (styled: $styled, same defaults: $sameDefaults)",
    async ({ styled, sameDefaults }) => {
      const base = await documentWith({
        listed: false,
        styled,
        fontSize: 22,
      });
      const target = await documentWith({
        listed: true,
        styled,
        fontSize: sameDefaults ? 22 : 24,
      });
      const result = await compareDocx(base, target, {
        ...OPTIONS,
        onUnverified: "emit",
      });
      if (result.isErr()) throw result.error;
      for (const mode of ["accept", "reject"] as const) {
        const { styles, numbering } = await resolved(result.value.buffer, mode);
        const defined = new Set(styles?.styles.map(({ styleId }) => styleId));
        for (const styleId of numberingStyleReferences(numbering))
          expect(defined).toContain(styleId);
      }
      if (!sameDefaults) return;
      // In one formatting context the definition arrives whole, its links
      // with it.
      expect(result.value.verification).toEqual({ status: "verified" });
      const { numbering } = await resolved(result.value.buffer, "accept");
      expect(numberingStyleReferences(numbering).toSorted()).toEqual(
        numberingStyleReferences(LINKED_NUMBERING).toSorted(),
      );
    },
  );
});
