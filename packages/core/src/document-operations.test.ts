import { describe, expect, test } from "bun:test";

import {
  assertSupportedFolioDocumentOperationVersion,
  FOLIO_DOCUMENT_OPERATION_BATCH_MODES,
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  FOLIO_DOCUMENT_OPERATION_MODES_BY_TYPE,
  FOLIO_DOCUMENT_OPERATION_PRECONDITIONS,
  FOLIO_LINE_SPACING_RULE_VALUES,
  FOLIO_PAGE_BREAK_CLEAR_VALUES,
  FOLIO_PARAGRAPH_ALIGNMENT_VALUES,
  type FolioDocumentOperation,
  getFolioDocumentOperationCapabilities,
  getFolioDocumentOperationReceipts,
  InvalidFolioDocumentOperationBatchError,
  isFolioDocumentOperationModeSupported,
  isSupportedFolioDocumentOperationVersion,
  parseFolioDocumentOperationBatch,
  UnsupportedFolioDocumentOperationVersionError,
} from "./document-operations";

describe("document operation contract", () => {
  test("reports the supported version, operations, modes, and stories", () => {
    expect(getFolioDocumentOperationCapabilities()).toEqual({
      version: 1,
      operationTypes: [
        "replaceInBlock",
        "replaceRange",
        "commentOnRange",
        "formatRange",
        "insertAfterBlock",
        "insertBeforeBlock",
        "replaceBlock",
        "deleteBlock",
        "splitBlock",
        "mergeBlockWithNext",
        "setBlockParagraphProperties",
        "insertTable",
        "deleteTable",
        "commentOnBlock",
        "insertSignatureTable",
        "insertTableRow",
        "deleteTableRow",
        "insertTableColumn",
        "deleteTableColumn",
        "mergeTableCells",
        "splitTableCell",
        "deleteNote",
      ],
      modes: ["direct", "tracked-changes", "suggested"],
      batchModes: ["best-effort", "atomic"],
      dryRun: true,
      modesByOperationType: {
        replaceInBlock: ["direct", "tracked-changes", "suggested"],
        replaceRange: ["direct", "tracked-changes", "suggested"],
        commentOnRange: ["direct", "tracked-changes"],
        formatRange: ["direct", "tracked-changes", "suggested"],
        insertAfterBlock: ["direct", "tracked-changes", "suggested"],
        insertBeforeBlock: ["direct", "tracked-changes", "suggested"],
        replaceBlock: ["direct", "tracked-changes", "suggested"],
        deleteBlock: ["direct", "tracked-changes", "suggested"],
        splitBlock: ["direct", "tracked-changes"],
        mergeBlockWithNext: ["direct", "tracked-changes"],
        setBlockParagraphProperties: ["direct", "tracked-changes"],
        insertTable: ["direct", "tracked-changes"],
        deleteTable: ["direct", "tracked-changes"],
        commentOnBlock: ["direct", "tracked-changes"],
        insertSignatureTable: ["direct", "suggested"],
        insertTableRow: ["direct", "tracked-changes", "suggested"],
        deleteTableRow: ["direct", "tracked-changes", "suggested"],
        insertTableColumn: ["direct", "tracked-changes", "suggested"],
        deleteTableColumn: ["direct", "tracked-changes", "suggested"],
        mergeTableCells: ["direct", "tracked-changes"],
        splitTableCell: ["direct", "tracked-changes"],
        deleteNote: ["direct", "tracked-changes"],
      },
      preconditions: ["blockContentHash"],
      batchPreconditions: ["documentVersion"],
      stories: ["main", "header", "footer", "footnote", "endnote"],
    });
  });

  test("a note deletion names its reference by the marker the text shows", () => {
    for (const marker of ["[^1]", "[^e12]"])
      expect(
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [{ id: "1", type: "deleteNote", blockId: "a", marker }],
        }).operations,
      ).toEqual([{ id: "1", type: "deleteNote", blockId: "a", marker }]);
    for (const marker of ["[^0]", "[^e]", "1", "[^1] ", "[^1][^2]"])
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [{ id: "1", type: "deleteNote", blockId: "a", marker }],
        }),
      ).toThrow(
        expect.objectContaining({
          _tag: "InvalidFolioDocumentOperationBatchError",
          path: "$.operations[0].marker",
        }),
      );
  });

  test("preserves a batch-level document version precondition", () => {
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [{ id: "1", type: "deleteBlock", blockId: "a" }],
      precondition: { documentVersion: "entity-version-42" },
    });
    expect(batch.precondition).toEqual({
      documentVersion: "entity-version-42",
    });
    expect(Object.isFrozen(batch.precondition)).toBe(true);
    for (const [invalid, path, reason] of [
      [
        { documentVersion: "" },
        "$.precondition.documentVersion",
        "expected a non-empty string",
      ],
      [
        { documentVersion: 7 },
        "$.precondition.documentVersion",
        "expected a string",
      ],
      [{ versionId: "x" }, "$.precondition.versionId", "unexpected property"],
      ["v1", "$.precondition", "expected an object when provided"],
    ] as const) {
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [{ id: "1", type: "deleteBlock", blockId: "a" }],
          precondition: invalid,
        }),
      ).toThrow(
        expect.objectContaining({
          _tag: "InvalidFolioDocumentOperationBatchError",
          path,
          reason,
        }),
      );
    }
  });

  test("reports mode support for each operation type", () => {
    expect(
      isFolioDocumentOperationModeSupported(
        "replaceInBlock",
        "tracked-changes",
      ),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported("formatRange", "tracked-changes"),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported("insertSignatureTable", "direct"),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported(
        "insertSignatureTable",
        "tracked-changes",
      ),
    ).toBe(false);
    expect(
      isFolioDocumentOperationModeSupported(
        "deleteTableRow",
        "tracked-changes",
      ),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported("insertTableColumn", "direct"),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported(
        "insertTableColumn",
        "tracked-changes",
      ),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported("deleteTableColumn", "direct"),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported(
        "deleteTableColumn",
        "tracked-changes",
      ),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported("mergeTableCells", "direct"),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported(
        "mergeTableCells",
        "tracked-changes",
      ),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported("splitTableCell", "direct"),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported(
        "splitTableCell",
        "tracked-changes",
      ),
    ).toBe(true);
    // Suggested mode: inline + block/table structural ops, but not comment ops
    // or cell merge/split. A whole inserted table is suggested but not tracked.
    expect(
      isFolioDocumentOperationModeSupported("replaceInBlock", "suggested"),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported("insertAfterBlock", "suggested"),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported("insertTableRow", "suggested"),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported(
        "insertSignatureTable",
        "suggested",
      ),
    ).toBe(true);
    expect(
      isFolioDocumentOperationModeSupported("commentOnRange", "suggested"),
    ).toBe(false);
    expect(
      isFolioDocumentOperationModeSupported("mergeTableCells", "suggested"),
    ).toBe(false);
    expect(
      isFolioDocumentOperationModeSupported("splitTableCell", "suggested"),
    ).toBe(false);
    expect(
      Reflect.apply(isFolioDocumentOperationModeSupported, null, [
        "unknownOperation",
        "direct",
      ]),
    ).toBe(false);
    expect(Object.keys(FOLIO_DOCUMENT_OPERATION_MODES_BY_TYPE)).toEqual(
      getFolioDocumentOperationCapabilities().operationTypes,
    );
    expect(FOLIO_DOCUMENT_OPERATION_PRECONDITIONS).toEqual([
      "blockContentHash",
    ]);
    expect(FOLIO_DOCUMENT_OPERATION_BATCH_MODES).toEqual([
      "best-effort",
      "atomic",
    ]);
  });

  test("rejects prototype-key operation types instead of resolving inherited members", () => {
    // A plain indexed lookup on FOLIO_DOCUMENT_OPERATION_MODES_BY_TYPE
    // resolves "__proto__" / "constructor" / "toString" to an inherited
    // Object.prototype member instead of undefined, which would otherwise
    // reach `.includes` on a non-array value and throw. Untrusted input
    // (e.g. a document-operation batch parsed from an agent tool call) must
    // be rejected cleanly instead.
    for (const operationType of [
      "__proto__",
      "constructor",
      "toString",
      "hasOwnProperty",
    ]) {
      expect(
        Reflect.apply(isFolioDocumentOperationModeSupported, null, [
          operationType,
          "direct",
        ]),
      ).toBe(false);
      expect(
        Reflect.apply(isFolioDocumentOperationModeSupported, null, [
          operationType,
          "tracked-changes",
        ]),
      ).toBe(false);
    }
  });

  test("checks untyped contract versions at a serialization boundary", () => {
    expect(isSupportedFolioDocumentOperationVersion(1)).toBe(true);
    expect(isSupportedFolioDocumentOperationVersion("1")).toBe(false);
    expect(isSupportedFolioDocumentOperationVersion(2)).toBe(false);
    expect(FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION).toBe(1);
  });

  test("reparsing an already parsed batch is a fixed point", () => {
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [
        {
          id: "replace-heading",
          type: "replaceInBlock",
          blockId: "0304003A",
          find: "Heading",
          replace: "Intro",
          precondition: {
            blockContentHash: "12300000000000000000000000000000",
          },
        },
      ],
      mode: "tracked-changes",
    });

    expect(parseFolioDocumentOperationBatch(batch)).toBe(batch);
    expect(Object.isFrozen(batch)).toBe(true);
    expect(Object.isFrozen(batch.operations)).toBe(true);
    const operation = batch.operations.at(0);
    expect(operation).toBeDefined();
    expect(Object.isFrozen(operation)).toBe(true);
    expect(operation?.precondition).toEqual({
      blockContentHash: "12300000000000000000000000000000",
    });
    expect(Object.isFrozen(operation?.precondition)).toBe(true);
  });

  test("validates and preserves a direct paragraph outline level", () => {
    const operation = {
      id: "outline",
      type: "setBlockParagraphProperties",
      blockId: "0304003A",
      properties: { outlineLevel: { kind: "heading", level: 1 } },
    };
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [operation],
    });
    expect(batch.operations.at(0)).toMatchObject(operation);
    expect(parseFolioDocumentOperationBatch(batch)).toBe(batch);

    for (const outlineLevel of [
      { kind: "heading", level: 9 },
      { kind: "unknown" },
      { kind: "bodyText", level: 3 },
      { kind: "bodyText", level: undefined },
    ]) {
      for (const type of ["insertBeforeBlock", "insertAfterBlock"] as const) {
        expect(() =>
          parseFolioDocumentOperationBatch({
            version: 1,
            operations: [
              {
                id: "outline",
                type,
                blockId: "0304003A",
                text: "New",
                outlineLevel,
              },
            ],
          }),
        ).toThrow(
          expect.objectContaining({
            _tag: "InvalidFolioDocumentOperationBatchError",
            path: "$.operations[0].outlineLevel",
          }),
        );
      }
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [{ ...operation, properties: { outlineLevel } }],
        }),
      ).toThrow(
        expect.objectContaining({
          _tag: "InvalidFolioDocumentOperationBatchError",
          path: "$.operations[0].properties.outlineLevel",
        }),
      );
    }
  });

  test("validates an authored hard page-break carrier separately from paragraph layout", () => {
    expect(FOLIO_PAGE_BREAK_CLEAR_VALUES).toEqual([
      "none",
      "left",
      "right",
      "all",
    ]);
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [
        {
          id: "hard-page-break",
          type: "insertAfterBlock",
          blockId: "paragraph-2",
          text: "",
          hardPageBreak: { clear: "left" },
        },
      ],
    });
    expect(batch.operations.at(0)).toMatchObject({
      hardPageBreak: { clear: "left" },
    });

    for (const [hardPageBreak, path] of [
      ["page", "$.operations[0].hardPageBreak"],
      [{ clear: "page" }, "$.operations[0].hardPageBreak.clear"],
      [{ unknown: true }, "$.operations[0].hardPageBreak.unknown"],
    ] as const) {
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [
            {
              id: "hard-page-break",
              type: "insertAfterBlock",
              blockId: "paragraph-2",
              text: "",
              hardPageBreak,
            },
          ],
        }),
      ).toThrow(path);
    }

    for (const [operation, path] of [
      [{ text: "text", hardPageBreak: {} }, "$.operations[0].text"],
      [
        { text: "", hardPageBreak: {}, pageBreakBefore: true },
        "$.operations[0].pageBreakBefore",
      ],
      [
        { text: "", hardPageBreak: {}, lineBreakMode: "inline" },
        "$.operations[0].lineBreakMode",
      ],
    ] as const) {
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [
            {
              id: "hard-page-break",
              type: "insertAfterBlock",
              blockId: "paragraph-2",
              ...operation,
            },
          ],
        }),
      ).toThrow(path);
    }
  });

  test("validates and normalizes valued inline formatting", () => {
    const range = {
      type: "textRange",
      story: "main",
      blockId: "paragraph-2",
      startOffset: 0,
      endOffset: 4,
      selectedTextHash: "h123",
    } as const;
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [
        {
          id: "format",
          type: "formatRange",
          range,
          formatting: {
            fontFamily: " Georgia ",
            fontSizePt: 10.5,
            color: "c00000",
          },
        },
      ],
    });
    expect(batch.operations.at(0)).toMatchObject({
      formatting: { fontFamily: "Georgia", fontSizePt: 10.5, color: "C00000" },
    });

    for (const [formatting, property] of [
      [{ fontFamily: "" }, "fontFamily"],
      [{ fontFamily: "  " }, "fontFamily"],
      [{ fontSizePt: 10.25 }, "fontSizePt"],
      [{ color: "red" }, "color"],
    ] as const) {
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [
            { id: "format", type: "formatRange", range, formatting },
          ],
        }),
      ).toThrow(
        expect.objectContaining({
          _tag: "InvalidFolioDocumentOperationBatchError",
          path: `$.operations[0].formatting.${property}`,
        }),
      );
    }
  });

  test("distinguishes authoring boolean off from removing the direct property", () => {
    const range = {
      type: "textRange",
      story: "main",
      blockId: "paragraph-2",
      startOffset: 0,
      endOffset: 4,
      selectedTextHash: "h123",
    } as const;

    for (const property of ["bold", "italic", "underline", "strike"] as const) {
      for (const value of [true, false, null] as const) {
        const batch = parseFolioDocumentOperationBatch({
          version: 1,
          operations: [
            {
              id: "format",
              type: "formatRange",
              range,
              formatting: { [property]: value },
            },
          ],
        });
        expect(batch.operations.at(0)).toMatchObject({
          formatting: { [property]: value },
        });
      }
    }

    expect(() =>
      parseFolioDocumentOperationBatch({
        version: 1,
        operations: [
          {
            id: "format",
            type: "formatRange",
            range,
            formatting: { bold: "inherit" },
          },
        ],
      }),
    ).toThrow(
      expect.objectContaining({
        _tag: "InvalidFolioDocumentOperationBatchError",
        path: "$.operations[0].formatting.bold",
      }),
    );
  });

  test("validates every direct paragraph alignment and explicit inheritance", () => {
    for (const alignment of [...FOLIO_PARAGRAPH_ALIGNMENT_VALUES, null]) {
      const batch = parseFolioDocumentOperationBatch({
        version: 1,
        operations: [
          {
            id: "alignment",
            type: "setBlockParagraphProperties",
            blockId: "paragraph-2",
            properties: { alignment },
          },
        ],
      });
      expect(batch.operations.at(0)).toMatchObject({
        properties: { alignment },
      });

      for (const type of ["insertBeforeBlock", "insertAfterBlock"] as const) {
        const insertBatch = parseFolioDocumentOperationBatch({
          version: 1,
          operations: [
            {
              id: "insert-alignment",
              type,
              blockId: "paragraph-2",
              text: "Aligned paragraph",
              alignment,
            },
          ],
        });
        expect(insertBatch.operations.at(0)).toMatchObject({ alignment, type });
      }
    }

    // `justify` is the CSS spelling, `sideways` is nothing at all: neither is
    // an `ST_Jc` member. (`start` is one, and is accepted above.)
    for (const alignment of ["justify", "sideways", 1, false]) {
      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [
            {
              id: "alignment",
              type: "setBlockParagraphProperties",
              blockId: "paragraph-2",
              properties: { alignment },
            },
          ],
        }),
      ).toThrow("$.operations[0].properties.alignment");

      expect(() =>
        parseFolioDocumentOperationBatch({
          version: 1,
          operations: [
            {
              id: "insert-alignment",
              type: "insertAfterBlock",
              blockId: "paragraph-2",
              text: "Aligned paragraph",
              alignment,
            },
          ],
        }),
      ).toThrow("$.operations[0].alignment");
    }
  });

  test("preserves explicit numbering references", () => {
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [
        {
          id: "numbering",
          type: "setBlockParagraphProperties",
          blockId: "paragraph-2",
          properties: { numbering: { kind: "reference", numId: 5, ilvl: 0 } },
        },
      ],
    });
    expect(batch.operations).toMatchObject([
      { properties: { numbering: { kind: "reference", numId: 5, ilvl: 0 } } },
    ]);
  });

  test("preserves inline line breaks only when explicitly requested", () => {
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [
        {
          id: "inline-break",
          type: "insertAfterBlock",
          blockId: "paragraph-2",
          text: "First\nSecond",
          lineBreakMode: "inline",
        },
      ],
    });
    expect(batch.operations).toMatchObject([{ lineBreakMode: "inline" }]);

    expect(() =>
      parseFolioDocumentOperationBatch({
        version: 1,
        operations: [
          {
            id: "invalid-break",
            type: "insertAfterBlock",
            blockId: "paragraph-2",
            text: "First\nSecond",
            lineBreakMode: "literal",
          },
        ],
      }),
    ).toThrow("$.operations[0].lineBreakMode");
  });

  test("accepts a formatting scope and rejects an unknown one", () => {
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [
        {
          id: "list-items",
          type: "insertAfterBlock",
          blockId: "paragraph-2",
          text: "First\nSecond",
          formattingScope: "allParagraphs",
        },
      ],
    });
    expect(batch.operations).toMatchObject([
      { formattingScope: "allParagraphs" },
    ]);

    expect(() =>
      parseFolioDocumentOperationBatch({
        version: 1,
        operations: [
          {
            id: "invalid-scope",
            type: "insertBeforeBlock",
            blockId: "paragraph-2",
            text: "First\nSecond",
            formattingScope: "every",
          },
        ],
      }),
    ).toThrow("$.operations[0].formattingScope");
  });

  test("validates the complete direct paragraph-spacing cluster and explicit inheritance", () => {
    const spacing = {
      spaceBefore: 0,
      spaceAfter: 360,
      lineSpacing: -480,
      lineSpacingRule: FOLIO_LINE_SPACING_RULE_VALUES[2],
      beforeAutospacing: false,
      afterAutospacing: true,
    } as const;
    for (const value of [spacing, null]) {
      const batch = parseFolioDocumentOperationBatch({
        version: 1,
        operations: [
          {
            id: "spacing",
            type: "setBlockParagraphProperties",
            blockId: "paragraph-2",
            properties: { spacing: value },
          },
        ],
      });
      expect(batch.operations.at(0)).toMatchObject({
        properties: { spacing: value },
      });

      for (const type of ["insertBeforeBlock", "insertAfterBlock"] as const) {
        const insertBatch = parseFolioDocumentOperationBatch({
          version: 1,
          operations: [
            {
              id: "insert-spacing",
              type,
              blockId: "paragraph-2",
              text: "Spaced paragraph",
              spacing: value,
            },
          ],
        });
        expect(insertBatch.operations.at(0)).toMatchObject({
          spacing: value,
          type,
        });
      }
    }
  });

  test("preserves paragraph properties carried by split and merge operations", () => {
    const firstParagraphProperties = {
      styleId: "OpeningBody",
      alignment: "center",
      spacing: { spaceBefore: 240 },
    } as const;
    const secondParagraphProperties = {
      styleId: "ClosingBody",
      alignment: "right",
      spacing: { spaceAfter: 360 },
    } as const;
    const mergedParagraphProperties = {
      styleId: "JoinedBody",
      alignment: "both",
      spacing: { lineSpacing: 480, lineSpacingRule: "exact" },
    } as const;
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [
        {
          id: "split",
          type: "splitBlock",
          blockId: "paragraph-1",
          offset: 5,
          firstParagraphProperties,
          secondParagraphProperties,
        },
        {
          id: "merge",
          type: "mergeBlockWithNext",
          blockId: "paragraph-2",
          mergedParagraphProperties,
        },
      ],
    });

    expect(batch.operations).toEqual([
      {
        id: "split",
        type: "splitBlock",
        blockId: "paragraph-1",
        offset: 5,
        firstParagraphProperties,
        secondParagraphProperties,
      },
      {
        id: "merge",
        type: "mergeBlockWithNext",
        blockId: "paragraph-2",
        mergedParagraphProperties,
      },
    ]);
  });

  test.each([
    [{}, "spacing"],
    [{ spaceBefore: -1 }, "spacing.spaceBefore"],
    [{ spaceAfter: -1 }, "spacing.spaceAfter"],
    [{ spaceBefore: 1e100 }, "spacing.spaceBefore"],
    [{ lineSpacing: 1e100 }, "spacing.lineSpacing"],
    [{ lineSpacing: 1.5 }, "spacing.lineSpacing"],
    [{ lineSpacingRule: "minimum" }, "spacing.lineSpacingRule"],
    [{ beforeAutospacing: 0 }, "spacing.beforeAutospacing"],
    [{ afterAutospacing: "false" }, "spacing.afterAutospacing"],
    [{ unknown: 1 }, "spacing.unknown"],
  ] as const)("rejects invalid direct spacing at %s", (spacing, suffix) => {
    expect(() =>
      parseFolioDocumentOperationBatch({
        version: 1,
        operations: [
          {
            id: "spacing",
            type: "setBlockParagraphProperties",
            blockId: "paragraph-2",
            properties: { spacing },
          },
        ],
      }),
    ).toThrow(`$.operations[0].properties.${suffix}`);
  });

  test("rejects the removed listLevel patch field", () => {
    expect(() =>
      parseFolioDocumentOperationBatch({
        version: 1,
        operations: [
          {
            id: "list-level",
            type: "setBlockParagraphProperties",
            blockId: "paragraph-2",
            properties: { listLevel: 1e100 },
          },
        ],
      }),
    ).toThrow("$.operations[0].properties.listLevel");
  });

  test("accepts null to clear the paragraph style on a block replacement", () => {
    const batch = parseFolioDocumentOperationBatch({
      version: 1,
      operations: [
        {
          id: "replace-without-style",
          type: "replaceBlock",
          blockId: "paragraph-2",
          text: "Unstyled replacement",
          styleId: null,
        },
      ],
    });

    expect(batch.operations.at(0)).toMatchObject({
      type: "replaceBlock",
      styleId: null,
    });
  });

  test("builds input-ordered receipts for successful affected targets", () => {
    const range = {
      type: "textRange",
      story: "main",
      blockId: "paragraph-2",
      startOffset: 4,
      endOffset: 9,
      selectedTextHash: "h123",
    } as const;
    const operations = [
      {
        id: "replace",
        type: "replaceInBlock",
        blockId: "paragraph-1",
        find: "old",
        replace: "new",
        comment: { text: "Changed" },
      },
      {
        id: "comment",
        type: "commentOnRange",
        range,
        comment: { text: "Review" },
      },
      { id: "format", type: "formatRange", range, formatting: { bold: true } },
      {
        id: "insert",
        type: "insertBeforeBlock",
        blockId: "paragraph-3",
        text: "New",
      },
      { id: "delete", type: "deleteBlock", blockId: "paragraph-4" },
      {
        id: "signature",
        type: "insertSignatureTable",
        blockId: "paragraph-5",
        parties: [{ name: "Party", signatories: [] }],
      },
      {
        id: "row",
        type: "insertTableRow",
        blockId: "paragraph-6",
        position: "before",
        cellTexts: ["A", "B"],
      },
      { id: "delete-row", type: "deleteTableRow", blockId: "paragraph-7" },
      {
        id: "column",
        type: "insertTableColumn",
        blockId: "paragraph-8",
        cellTexts: ["A", "B"],
      },
      {
        id: "delete-column",
        type: "deleteTableColumn",
        blockId: "paragraph-9",
      },
      {
        id: "merge-cells",
        type: "mergeTableCells",
        blockId: "paragraph-10",
        endBlockId: "paragraph-11",
      },
      { id: "split-cell", type: "splitTableCell", blockId: "paragraph-12" },
    ] as const satisfies readonly FolioDocumentOperation[];

    expect(
      getFolioDocumentOperationReceipts(operations, [
        { id: "signature" },
        { id: "format" },
        { id: "replace", commentId: 17 },
        { id: "insert" },
        { id: "comment", commentId: 18 },
        { id: "delete" },
        { id: "row" },
        { id: "delete-row" },
        { id: "column" },
        { id: "delete-column" },
        { id: "merge-cells" },
        { id: "split-cell" },
      ]),
    ).toEqual([
      {
        operationId: "replace",
        operationIndex: 0,
        affected: [
          {
            type: "block",
            story: "main",
            blockId: "paragraph-1",
            effect: "updated",
          },
          { type: "comment", commentId: 17 },
        ],
      },
      {
        operationId: "comment",
        operationIndex: 1,
        affected: [
          { type: "textRange", range, effect: "commented" },
          { type: "comment", commentId: 18 },
        ],
      },
      {
        operationId: "format",
        operationIndex: 2,
        affected: [{ type: "textRange", range, effect: "formatted" }],
      },
      {
        operationId: "insert",
        operationIndex: 3,
        affected: [
          {
            type: "insertion",
            story: "main",
            anchorBlockId: "paragraph-3",
            position: "before",
            content: "block",
          },
        ],
      },
      {
        operationId: "delete",
        operationIndex: 4,
        affected: [
          {
            type: "block",
            story: "main",
            blockId: "paragraph-4",
            effect: "deleted",
          },
        ],
      },
      {
        operationId: "signature",
        operationIndex: 5,
        affected: [
          {
            type: "insertion",
            story: "main",
            anchorBlockId: "paragraph-5",
            position: "after",
            content: "signatureTable",
          },
        ],
      },
      {
        operationId: "row",
        operationIndex: 6,
        affected: [
          {
            type: "insertion",
            story: "main",
            anchorBlockId: "paragraph-6",
            position: "before",
            content: "tableRow",
          },
        ],
      },
      {
        operationId: "delete-row",
        operationIndex: 7,
        affected: [
          {
            type: "tableRow",
            story: "main",
            anchorBlockId: "paragraph-7",
            effect: "deleted",
          },
        ],
      },
      {
        operationId: "column",
        operationIndex: 8,
        affected: [
          {
            type: "insertion",
            story: "main",
            anchorBlockId: "paragraph-8",
            position: "after",
            content: "tableColumn",
          },
        ],
      },
      {
        operationId: "delete-column",
        operationIndex: 9,
        affected: [
          {
            type: "tableColumn",
            story: "main",
            anchorBlockId: "paragraph-9",
            effect: "deleted",
          },
        ],
      },
      {
        operationId: "merge-cells",
        operationIndex: 10,
        affected: [
          {
            type: "tableCells",
            story: "main",
            anchorBlockId: "paragraph-10",
            endAnchorBlockId: "paragraph-11",
            effect: "merged",
          },
        ],
      },
      {
        operationId: "split-cell",
        operationIndex: 11,
        affected: [
          {
            type: "tableCell",
            story: "main",
            anchorBlockId: "paragraph-12",
            effect: "split",
          },
        ],
      },
    ]);
  });

  test("parses and receipts a row-count cell merge target", () => {
    const batch = {
      version: 1,
      mode: "tracked-changes",
      operations: [
        {
          id: "merge-down",
          type: "mergeTableCells",
          blockId: "paragraph-10",
          rowCount: 3,
        },
      ],
    } as const;

    expect(parseFolioDocumentOperationBatch(batch)).toEqual(batch);
    expect(
      getFolioDocumentOperationReceipts(batch.operations, [
        { id: "merge-down" },
      ]),
    ).toEqual([
      {
        operationId: "merge-down",
        operationIndex: 0,
        affected: [
          {
            type: "tableCells",
            story: "main",
            anchorBlockId: "paragraph-10",
            rowCount: 3,
            effect: "merged",
          },
        ],
      },
    ]);
  });

  test("rejects an unsupported serialized contract version", () => {
    expect(() => assertSupportedFolioDocumentOperationVersion(2)).toThrow(
      UnsupportedFolioDocumentOperationVersionError,
    );
  });

  test("parses every v1 operation variant from serialized input", () => {
    const batch = {
      version: 1,
      mode: "tracked-changes",
      atomic: true,
      dryRun: true,
      operations: [
        {
          id: "1",
          type: "replaceInBlock",
          blockId: "a",
          find: "old",
          replace: "new",
          precondition: {
            blockContentHash: "12300000000000000000000000000000",
          },
        },
        {
          id: "range",
          type: "replaceRange",
          range: {
            type: "textRange",
            story: "main",
            blockId: "a",
            startOffset: 0,
            endOffset: 3,
            selectedTextHash: "h123",
          },
          replace: "new",
        },
        { id: "2", type: "insertAfterBlock", blockId: "a", text: "after" },
        { id: "3", type: "insertBeforeBlock", blockId: "a", text: "before" },
        { id: "4", type: "replaceBlock", blockId: "a", text: "replacement" },
        { id: "5", type: "deleteBlock", blockId: "a" },
        {
          id: "6",
          type: "commentOnBlock",
          blockId: "a",
          quote: "text",
          comment: { text: "note" },
        },
        {
          id: "7",
          type: "insertSignatureTable",
          blockId: "a",
          position: "before",
          parties: [
            {
              name: "Party",
              signatories: [{ name: "Signer", title: "Director" }],
            },
          ],
          severity: "high",
          area: "Execution",
        },
        {
          id: "8",
          type: "insertTableRow",
          blockId: "a",
          position: "after",
          cellTexts: ["First", "Second"],
        },
        { id: "9", type: "deleteTableRow", blockId: "a" },
        {
          id: "10",
          type: "insertTableColumn",
          blockId: "a",
          position: "before",
          cellTexts: ["Top", "Bottom"],
        },
        { id: "11", type: "deleteTableColumn", blockId: "a" },
        {
          id: "12",
          type: "mergeTableCells",
          blockId: "a",
          endBlockId: "b",
        },
        { id: "13", type: "splitTableCell", blockId: "a" },
      ],
    };

    expect(parseFolioDocumentOperationBatch(batch)).toEqual(batch);
  });

  const malformedBatches = [
    [null, "$", "expected an object"],
    [{ version: 1 }, "$.operations", "expected an array"],
    [{ version: 1, operations: [], mode: "review" }, "$.mode", "expected"],
    [
      { version: 1, operations: [], atomic: "yes" },
      "$.atomic",
      "expected a boolean",
    ],
    [
      { version: 1, operations: [], dryRun: "yes" },
      "$.dryRun",
      "expected a boolean",
    ],
    [
      {
        version: 1,
        operations: [
          { id: "duplicate", type: "deleteBlock", blockId: "a" },
          { id: "duplicate", type: "deleteBlock", blockId: "b" },
        ],
      },
      "$.operations[1].id",
      "expected a unique operation id",
    ],
    [
      {
        version: 1,
        operations: [
          {
            id: "1",
            type: "deleteBlock",
            blockId: "a",
            precondition: { blockContentHash: "not-a-hash" },
          },
        ],
      },
      "$.operations[0].precondition.blockContentHash",
      "expected a block content hash (32 lowercase hexadecimal digits)",
    ],
    [
      { version: 1, operations: [{ id: "1", type: "unknown", blockId: "a" }] },
      "$.operations[0].type",
      "unsupported operation type",
    ],
    [
      {
        version: 1,
        operations: [{ id: "1", type: "replaceInBlock", blockId: "a" }],
      },
      "$.operations[0].find",
      "expected a string",
    ],
    [
      {
        version: 1,
        operations: [
          {
            id: "1",
            type: "replaceRange",
            range: {
              type: "textRange",
              story: "main",
              blockId: "a",
              startOffset: 3,
              endOffset: 3,
              selectedTextHash: "h123",
            },
            replace: "new",
          },
        ],
      },
      "$.operations[0].range.endOffset",
      "greater than startOffset",
    ],
    [
      {
        version: 1,
        operations: [
          { id: "1", type: "deleteBlock", blockId: "a", typo: true },
        ],
      },
      "$.operations[0].typo",
      "unexpected property",
    ],
    [
      {
        version: 1,
        operations: [
          { id: "1", type: "commentOnBlock", blockId: "a", comment: "note" },
        ],
      },
      "$.operations[0].comment",
      "expected an object",
    ],
    [
      {
        version: 1,
        operations: [
          {
            id: "1",
            type: "insertSignatureTable",
            blockId: "a",
            parties: [{ name: 42 }],
          },
        ],
      },
      "$.operations[0].parties[0].name",
      "expected a string",
    ],
    [
      {
        version: 1,
        operations: [
          {
            id: "1",
            type: "insertSignatureTable",
            blockId: "a",
            parties: [
              { name: "Party A", signatories: [{ name: "Signer One" }] },
              { name: "Party B", signatories: [] },
              { name: " PARTY  a ", signatories: [{ name: "Signer Two" }] },
            ],
          },
        ],
      },
      "$.operations[0].parties[2].name",
      "repeats the party at parties[0]; list every signatory of one party in its signatories",
    ],
    [
      {
        version: 1,
        operations: [
          {
            id: "1",
            type: "insertSignatureTable",
            blockId: "a",
            parties: [{ name: "Party A", signatory: "Signer One" }],
          },
        ],
      },
      "$.operations[0].parties[0].signatory",
      "unexpected property",
    ],
    [
      {
        version: 1,
        operations: [
          {
            id: "1",
            type: "insertSignatureTable",
            blockId: "a",
            parties: [{ name: "Party A" }],
          },
        ],
      },
      "$.operations[0].parties[0].signatories",
      "expected an array",
    ],
    [
      {
        version: 1,
        operations: [
          {
            id: "1",
            type: "insertTableRow",
            blockId: "a",
            cellTexts: ["valid", 42],
          },
        ],
      },
      "$.operations[0].cellTexts[1]",
      "expected a string",
    ],
    [
      {
        version: 1,
        operations: [{ id: "1", type: "mergeTableCells", blockId: "a" }],
      },
      "$.operations[0]",
      "expected exactly one of endBlockId or rowCount",
    ],
    [
      {
        version: 1,
        operations: [
          {
            id: "1",
            type: "mergeTableCells",
            blockId: "a",
            endBlockId: "b",
            rowCount: 2,
          },
        ],
      },
      "$.operations[0]",
      "expected exactly one of endBlockId or rowCount",
    ],
    [
      {
        version: 1,
        operations: [
          { id: "1", type: "mergeTableCells", blockId: "a", rowCount: 1 },
        ],
      },
      "$.operations[0].rowCount",
      "greater than or equal to 2",
    ],
  ] as const;

  for (const [value, path, reason] of malformedBatches) {
    test(`rejects malformed serialized input at ${path}`, () => {
      expect(() => parseFolioDocumentOperationBatch(value)).toThrow(
        InvalidFolioDocumentOperationBatchError,
      );
      expect(() => parseFolioDocumentOperationBatch(value)).toThrow(path);
      expect(() => parseFolioDocumentOperationBatch(value)).toThrow(reason);
    });
  }
});
