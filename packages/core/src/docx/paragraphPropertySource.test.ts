import { describe, expect, test } from "bun:test";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";

import type {
  BlockContent,
  Paragraph,
  TableCell,
  TableCellFormatting,
} from "../types/document";
import {
  cloneDocumentWithParagraphPropertySources,
  cloneParagraphWithoutPropertySource,
  copyDocumentParagraphPropertySources,
  copyParagraphPropertySource,
  decodeTableCellParagraphSourcePayload,
  getDocumentParagraphPropertySourceContract,
  getParagraphPropertySource,
  getParagraphPropertySourceToken,
  inspectParagraphSourceIdentity,
  paragraphPropertySourceBelongsToDocument,
  ParagraphPropertySourceValidationError,
  restoreTableCellsWithParagraphPropertySources,
  TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR,
  transportTableCellsWithParagraphPropertySources,
  visitDocumentStoryParagraphs,
  visitTableCellParagraphPropertySourceBindings,
} from "./paragraphPropertySource";
import { parseDocx } from "./parser";

const LAYOUT_FIXTURE = new URL(
  "../../../../parity/fixtures/layout-kitchen-sink.docx",
  import.meta.url,
);
const BLOCK_SDT_FIXTURE = new URL(
  "./__tests__/__fixtures__/corpus/nested-block-sdt.docx",
  import.meta.url,
);
// A source token names the SHA-256 of the package bytes it was parsed from.
const sha256Of = async (fixture: URL) =>
  createHash("sha256")
    .update(await readFile(fixture))
    .digest("hex");
const LAYOUT_DIGEST = await sha256Of(LAYOUT_FIXTURE);
const BLOCK_SDT_DIGEST = await sha256Of(BLOCK_SDT_FIXTURE);

const token = (digest: string, ordinal: number) =>
  `p1d:${digest.slice(0, 32)}:${ordinal.toString(36)}`;

const tokensIn = (content: BlockContent[]): string[] => {
  const tokens: string[] = [];
  visitDocumentStoryParagraphs(content, (paragraph) => {
    const sourceToken = getParagraphPropertySourceToken(paragraph);
    if (sourceToken) {
      tokens.push(sourceToken);
    }
  });
  return tokens;
};

const firstParagraphIn = (content: BlockContent[]): Paragraph | undefined => {
  for (const block of content) {
    if (block.type === "paragraph") {
      return block;
    }
    if (block.type === "blockSdt") {
      const paragraph = firstParagraphIn(block.content);
      if (paragraph) {
        return paragraph;
      }
      continue;
    }
    for (const row of block.rows) {
      for (const cell of row.cells) {
        const paragraph = firstParagraphIn(cell.content);
        if (paragraph) {
          return paragraph;
        }
      }
    }
  }
  return undefined;
};

describe("paragraph-property source identity", () => {
  test("immutable captures retain their owner without copying durable identity", async () => {
    const document = await parseDocx(await readFile(LAYOUT_FIXTURE), {
      preloadFonts: false,
    });
    const paragraph = [
      ...(copyDocumentParagraphPropertySources(document)?.values() ?? []),
    ].find((candidate) => getParagraphPropertySource(candidate) !== undefined);
    if (!paragraph) throw new TypeError("Expected a parsed paragraph");
    const derived = { ...paragraph, content: [...paragraph.content] };
    expect(getParagraphPropertySource(derived)).toBe(
      getParagraphPropertySource(paragraph),
    );
    expect(paragraphPropertySourceBelongsToDocument(derived, document)).toBe(
      true,
    );
    expect(getParagraphPropertySourceToken(derived)).toBeUndefined();
    expect(inspectParagraphSourceIdentity(paragraph, document)).toEqual({
      type: "durable",
      token: getParagraphPropertySourceToken(paragraph),
    });
    expect(inspectParagraphSourceIdentity(derived, document)).toEqual({
      type: "capture-only",
    });
    expect(
      getParagraphPropertySource(structuredClone(derived)),
    ).toBeUndefined();
    const unbound = cloneParagraphWithoutPropertySource(derived, {});
    expect(getParagraphPropertySource(unbound)).toBeUndefined();
    expect(inspectParagraphSourceIdentity(unbound, document)).toEqual({
      type: "authored",
    });
    const capturedWire = JSON.stringify(derived);
    const unboundWire = JSON.stringify(unbound);
    expect(capturedWire).toBe(unboundWire);
    expect(new TextEncoder().encode(capturedWire)).toEqual(
      new TextEncoder().encode(unboundWire),
    );
    expect(structuredClone(derived)).toStrictEqual(structuredClone(unbound));
    expect(JSON.stringify(derived)).not.toContain("paragraphPropertyCapture");

    const forged = { ...derived };
    const captureKey = Object.getOwnPropertySymbols(forged).find(
      (key) => key.description === "paragraphPropertyCapture",
    );
    if (!captureKey) throw new TypeError("Expected the private capture handle");
    Object.defineProperty(forged, captureKey, { value: {} });
    expect(getParagraphPropertySource(forged)).toBeUndefined();
    expect(inspectParagraphSourceIdentity(forged, document)).toEqual({
      type: "invalid",
    });
    expect(paragraphPropertySourceBelongsToDocument(forged, document)).toBe(
      false,
    );
  });

  test("the private contract follows immutable derivations without entering JSON", async () => {
    const document = await parseDocx(await readFile(LAYOUT_FIXTURE), {
      preloadFonts: false,
    });
    const contract = getDocumentParagraphPropertySourceContract(document);
    const derived = { ...document, package: { ...document.package } };

    expect(getDocumentParagraphPropertySourceContract(derived)).toBe(contract);
    expect(copyDocumentParagraphPropertySources(derived)?.size).toBe(41);
    expect(JSON.stringify(derived)).not.toContain(
      "paragraphPropertySourceBinding",
    );
    expect(JSON.stringify(derived)).not.toContain("folio-ppr-v1");
  });

  test("callers receive an isolated copy of the private source registry", async () => {
    const document = await parseDocx(await readFile(LAYOUT_FIXTURE), {
      preloadFonts: false,
    });
    const sources = copyDocumentParagraphPropertySources(document);
    const sourceCount = sources?.size;

    sources?.clear();

    expect(sourceCount).toBe(41);
    expect(copyDocumentParagraphPropertySources(document)?.size).toBe(
      sourceCount,
    );
  });

  test("the sanctioned structured clone explicitly transfers private source identity", async () => {
    const document = await parseDocx(await readFile(LAYOUT_FIXTURE), {
      preloadFonts: false,
    });
    const rawClone = structuredClone(document);
    const ownedClone = cloneDocumentWithParagraphPropertySources(document);
    const sourceParagraph = firstParagraphIn(document.package.document.content);
    const clonedParagraph = firstParagraphIn(
      ownedClone.package.document.content,
    );

    expect(
      getDocumentParagraphPropertySourceContract(rawClone),
    ).toBeUndefined();
    expect(copyDocumentParagraphPropertySources(rawClone)).toBeUndefined();
    expect(getDocumentParagraphPropertySourceContract(ownedClone)).toBe(
      getDocumentParagraphPropertySourceContract(document),
    );
    expect(copyDocumentParagraphPropertySources(ownedClone)?.size).toBe(41);
    expect(
      sourceParagraph && getParagraphPropertySource(sourceParagraph),
    ).toEqual(clonedParagraph && getParagraphPropertySource(clonedParagraph));
  });

  test("v1 traversal fixes body, text-box, and table ordinals across parse options", async () => {
    const source = await readFile(LAYOUT_FIXTURE);
    const browser = await parseDocx(source, { preloadFonts: true });
    const materializer = await parseDocx(source, { preloadFonts: false });
    const browserTokens = tokensIn(browser.package.document.content);
    const materializerTokens = tokensIn(materializer.package.document.content);

    expect(getDocumentParagraphPropertySourceContract(browser)).toBe(
      `folio-ppr-v1:${LAYOUT_DIGEST}`,
    );
    expect(browserTokens).toEqual(
      Array.from({ length: 41 }, (_, ordinal) => token(LAYOUT_DIGEST, ordinal)),
    );
    expect(materializerTokens).toEqual(browserTokens);

    const bodyParagraph = browser.package.document.content.at(0);
    if (bodyParagraph?.type !== "paragraph") {
      throw new Error("Layout fixture must start with a paragraph");
    }
    const textBoxParagraph = bodyParagraph.content
      .filter((content) => content.type === "run")
      .flatMap((run) => run.content)
      .find((content) => content.type === "shape" && content.shape.textBody)
      ?.shape.textBody?.content.at(0);
    const table = browser.package.document.content.find(
      (block) => block.type === "table",
    );
    const tableParagraph = table?.rows.at(0)?.cells.at(0)?.content.at(0);

    expect(getParagraphPropertySourceToken(bodyParagraph)).toBe(
      token(LAYOUT_DIGEST, 0),
    );
    expect(textBoxParagraph?.type).toBe("paragraph");
    expect(
      textBoxParagraph?.type === "paragraph"
        ? getParagraphPropertySourceToken(textBoxParagraph)
        : undefined,
    ).toBe(token(LAYOUT_DIGEST, 1));
    expect(tableParagraph?.type).toBe("paragraph");
    expect(
      tableParagraph?.type === "paragraph"
        ? getParagraphPropertySourceToken(tableParagraph)
        : undefined,
    ).toBe(token(LAYOUT_DIGEST, 7));
  });

  test("v1 traversal includes nested block content controls", async () => {
    const source = await readFile(BLOCK_SDT_FIXTURE);
    const document = await parseDocx(source, { preloadFonts: false });
    const paragraph = firstParagraphIn(document.package.document.content);

    expect(tokensIn(document.package.document.content)).toEqual([
      token(BLOCK_SDT_DIGEST, 0),
    ]);
    expect(paragraph && getParagraphPropertySourceToken(paragraph)).toBe(
      token(BLOCK_SDT_DIGEST, 0),
    );
  });

  test("hidden table paragraphs retain one source identity across transport clones", async () => {
    const document = await parseDocx(await readFile(LAYOUT_FIXTURE), {
      preloadFonts: false,
    });
    const paragraph = firstParagraphIn(document.package.document.content);
    if (!paragraph) {
      throw new Error("Layout fixture must contain a paragraph");
    }
    const sourceToken = getParagraphPropertySourceToken(paragraph);
    const firstTransport = transportTableCellsWithParagraphPropertySources([
      { type: "tableCell", content: [paragraph] },
    ]);
    const secondTransport =
      transportTableCellsWithParagraphPropertySources(firstTransport);
    const restored = restoreTableCellsWithParagraphPropertySources(
      decodeTableCellParagraphSourcePayload(secondTransport),
    );
    const restoredParagraph = restored.at(0)?.content.at(0);
    if (
      typeof sourceToken !== "string" ||
      restoredParagraph?.type !== "paragraph"
    ) {
      throw new Error("Transport fixture lost its paragraph source");
    }

    expect(getParagraphPropertySourceToken(restoredParagraph)).toBe(
      sourceToken,
    );
    expect(
      Object.hasOwn(
        restoredParagraph,
        TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR,
      ),
    ).toBe(false);
  });

  test("transport explicitly marks a newly authored hidden paragraph", () => {
    const paragraph: Paragraph = { type: "paragraph", content: [] };
    const transported = transportTableCellsWithParagraphPropertySources([
      { type: "tableCell", content: [paragraph] },
    ]);
    const transportedParagraph = transported.at(0)?.content.at(0);
    if (transportedParagraph?.type !== "paragraph") {
      throw new Error("Transport fixture lost its authored paragraph");
    }

    expect(
      Reflect.get(
        transportedParagraph,
        TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR,
      ),
    ).toEqual({
      type: "authored",
    });
    const restored = restoreTableCellsWithParagraphPropertySources(
      decodeTableCellParagraphSourcePayload(transported),
    );
    const restoredParagraph = restored.at(0)?.content.at(0);
    expect(restoredParagraph?.type).toBe("paragraph");
    expect(
      restoredParagraph?.type === "paragraph"
        ? Object.hasOwn(
            restoredParagraph,
            TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR,
          )
        : true,
    ).toBe(false);
  });

  test("transport gives each place its own copy of a record the model shares", () => {
    const info = { id: 7, author: "Editor", date: "2026-01-01T00:00:00Z" };
    const formatting = {
      gridSpan: 2,
      width: { value: 900, type: "dxa" },
    } satisfies TableCellFormatting;
    const cell: TableCell = {
      type: "tableCell",
      formatting,
      propertyChanges: [
        {
          type: "tableCellPropertyChange",
          info,
          previousFormatting: formatting,
        },
      ],
      structuralChange: { type: "tableCellInsertion", info },
      content: [{ type: "paragraph", content: [] }],
    };
    const cells = [cell, cell];

    const restored = restoreTableCellsWithParagraphPropertySources(
      decodeTableCellParagraphSourcePayload(
        transportTableCellsWithParagraphPropertySources(cells),
      ),
    );
    expect(restored).toEqual(cells);
  });

  test.each([
    { type: "source" },
    { token: "p1d:00000000000000000000000000000000:0", type: "source" },
    { type: "authored" },
  ] as const)(
    "rejects conflicting hidden transport binding %#",
    async (binding) => {
      const document = await parseDocx(await readFile(LAYOUT_FIXTURE), {
        preloadFonts: false,
      });
      const paragraph = firstParagraphIn(document.package.document.content);
      if (!paragraph) {
        throw new Error("Layout fixture must contain a paragraph");
      }
      const tampered = { ...paragraph };
      copyParagraphPropertySource(tampered, paragraph);
      if (
        !Reflect.set(
          tampered,
          TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR,
          binding,
        )
      ) {
        throw new Error(
          "Transport fixture could not attach its invalid binding",
        );
      }

      expect(() =>
        transportTableCellsWithParagraphPropertySources([
          { type: "tableCell", content: [tampered] },
        ]),
      ).toThrow();
    },
  );

  test("decodes nested hidden table-cell paragraph bindings before typed traversal", () => {
    const payload = decodeTableCellParagraphSourcePayload([
      {
        type: "tableCell",
        content: [
          {
            type: "table",
            rows: [
              {
                type: "tableRow",
                cells: [
                  {
                    type: "tableCell",
                    content: [
                      {
                        [TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR]: {
                          type: "authored",
                        },
                        type: "paragraph",
                        content: [],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    ]);
    const bindings: string[] = [];
    visitTableCellParagraphPropertySourceBindings(payload, (binding, path) => {
      bindings.push(`${binding.type}:${path}`);
    });

    expect(bindings).toEqual([
      "authored:continuationCells[0].content[0].rows[0].cells[0].content[0]",
    ]);
  });

  test("decoded hidden payloads are immutable fixed points", () => {
    const transported = transportTableCellsWithParagraphPropertySources([
      { type: "tableCell", content: [{ type: "paragraph", content: [] }] },
    ]);
    const first = decodeTableCellParagraphSourcePayload(transported);
    const second = decodeTableCellParagraphSourcePayload(first.cells);
    const firstCell = first.cells.at(0);
    if (!firstCell) {
      throw new Error("Decoded payload lost its table cell");
    }

    expect(second).toBe(first);
    expect(Reflect.set(firstCell, "content", [])).toBe(false);
    expect(
      restoreTableCellsWithParagraphPropertySources(first).at(0)?.content.at(0)
        ?.type,
    ).toBe("paragraph");
  });

  test("payload validation errors never retain document values", () => {
    const documentValue = "privileged-document-content";
    try {
      decodeTableCellParagraphSourcePayload([
        {
          type: "tableCell",
          content: [
            {
              [TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR]: {
                token: documentValue,
                type: "source",
              },
              type: "paragraph",
              content: [],
            },
          ],
        },
      ]);
      throw new Error("Expected hidden payload decoding to fail");
    } catch (error) {
      if (!(error instanceof ParagraphPropertySourceValidationError)) {
        throw error;
      }
      expect(JSON.stringify(error)).not.toContain(documentValue);
      expect(Object.hasOwn(error, "token")).toBe(false);
    }

    const unreadableCell = new Proxy(
      { type: "tableCell", content: [] },
      {
        ownKeys: () => {
          throw new Error(documentValue);
        },
      },
    );
    try {
      decodeTableCellParagraphSourcePayload([unreadableCell]);
      throw new Error("Expected unreadable hidden payload decoding to fail");
    } catch (error) {
      if (!(error instanceof ParagraphPropertySourceValidationError)) {
        throw error;
      }
      expect(error.classification).toBe("invalid_graph_value");
      expect(JSON.stringify(error)).not.toContain(documentValue);
    }
  });

  test.each([
    {
      classification: "cyclic_or_aliased_graph",
      createPayload: () => {
        const cell: Record<string, unknown> = {
          type: "tableCell",
          content: [],
        };
        cell["content"] = [cell];
        return [cell];
      },
      type: "cyclic",
    },
    {
      classification: "cyclic_or_aliased_graph",
      createPayload: () => {
        const paragraph = {
          [TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR]: { type: "authored" },
          type: "paragraph",
          content: [],
        };
        return [{ type: "tableCell", content: [paragraph, paragraph] }];
      },
      type: "aliased",
    },
    {
      classification: "cyclic_or_aliased_graph",
      createPayload: () => {
        const formatting: Record<string, unknown> = {};
        formatting["nested"] = formatting;
        return [{ type: "tableCell", formatting, content: [] }];
      },
      type: "nested cyclic",
    },
    {
      classification: "depth_limit",
      createPayload: () => {
        let block: unknown = {
          [TABLE_CELL_PARAGRAPH_SOURCE_BINDING_ATTR]: { type: "authored" },
          type: "paragraph",
          content: [],
        };
        for (let depth = 0; depth < 130; depth += 1) {
          block = { type: "blockSdt", properties: {}, content: [block] };
        }
        return [{ type: "tableCell", content: [block] }];
      },
      type: "deeply nested",
    },
    {
      classification: "complexity_limit",
      createPayload: () =>
        Array.from({ length: 50_001 }, () => ({
          type: "tableCell",
          content: [],
        })),
      type: "over-complex",
    },
    {
      classification: "expected_block",
      createPayload: () => [
        {
          type: "tableCell",
          content: [{ type: "moveToRangeStart", id: 1, name: "move1" }],
        },
      ],
      type: "authorless move range start",
    },
    {
      classification: "expected_block",
      createPayload: () => [
        { type: "tableCell", content: [{ type: "bookmarkStart", id: 1 }] },
      ],
      type: "nameless bookmark start",
    },
  ] as const)(
    "rejects $type hidden payload deterministically",
    ({ classification, createPayload }) => {
      try {
        decodeTableCellParagraphSourcePayload(createPayload());
        throw new Error("Expected hidden payload decoding to fail");
      } catch (error) {
        if (!(error instanceof ParagraphPropertySourceValidationError)) {
          throw error;
        }
        expect(error.code).toBe("invalid_token");
        expect(error.classification).toBe(classification);
        expect(error.path?.startsWith("continuationCells")).toBe(true);
        expect(Object.hasOwn(error, "token")).toBe(false);
      }
    },
  );
});
