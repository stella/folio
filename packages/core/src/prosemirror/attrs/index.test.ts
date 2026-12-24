import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { DRAWING_RAW_XML_MODES } from "@stll/docx-core/model";

import {
  expectParagraphAttrs,
  mergeImageAttrs,
  readCharacterSpacingMarkAttrs,
  readCommentMarkAttrs,
  readFieldAttrs,
  readFontSizeMarkAttrs,
  readFootnoteRefMarkAttrs,
  readHardBreakAttrs,
  readHighlightMarkAttrs,
  readHyperlinkMarkAttrs,
  readImageAttrs,
  readMathAttrs,
  readPageBreakRunAttrs,
  readParagraphAttrs,
  readRunFormattingOverrideMarkAttrs,
  readRunIdentityMarkAttrs,
  readSdtAttrs,
  readShapeAttrs,
  readTableAttrs,
  readTableCellAttrs,
  readTableRowAttrs,
  readTextBoxAttrs,
  readTextColorMarkAttrs,
  readTrackedChangeMarkAttrs,
  readUnderlineMarkAttrs,
} from ".";
import {
  requireMarkType,
  requireNodeType,
} from "../../../../../test/schemaTypes";
import { schema } from "../schema";
import {
  RUN_FORMATTING_BOOLEAN_PROPERTIES,
  RUN_FORMATTING_PROPERTY_SPECS,
  RUN_FORMATTING_VALUE_PROPERTIES,
} from "../schema/marks";
import { readTextBoxAnchorAttrs } from "../textBoxAnchorAttrs";

const issueMessages = (result: ReturnType<typeof readParagraphAttrs>) => {
  if (result.ok) {
    return [];
  }

  return result.issues.map((issue) => issue.message);
};

describe("ProseMirror attr readers", () => {
  test("run-formatting property classes are exhaustive, disjoint, and canonically ordered", () => {
    const entries = Object.entries(RUN_FORMATTING_PROPERTY_SPECS);
    const booleanProperties = entries
      .filter(([, kind]) => kind === "boolean")
      .map(([property]) => property);
    const valueProperties = entries
      .filter(([, kind]) => kind === "value")
      .map(([property]) => property);

    expect(RUN_FORMATTING_BOOLEAN_PROPERTIES).toEqual(booleanProperties);
    expect(RUN_FORMATTING_VALUE_PROPERTIES).toEqual(valueProperties);
    expect(
      new Set([...booleanProperties, ...valueProperties, "styleId"]).size,
    ).toBe(entries.length);
  });

  test.each([
    -50,
    601,
    Number.NaN,
    Number.POSITIVE_INFINITY,
    Number.NEGATIVE_INFINITY,
  ])("normalizes out-of-range character scale %p", (scale) => {
    const mark = requireMarkType(schema, "characterSpacing").create({ scale });
    const result = readCharacterSpacingMarkAttrs(mark);

    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.scale).toBeUndefined();
    }
  });

  test("preserves zero-width character scale", () => {
    const mark = requireMarkType(schema, "characterSpacing").create({
      scale: 0,
    });
    const result = readCharacterSpacingMarkAttrs(mark);

    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.scale).toBe(0);
    }
  });

  test("accepts valid paragraph attrs with preservation payloads", () => {
    const node = requireNodeType(schema, "paragraph").create({
      paraId: "para-1",
      alignment: "center",
      alignmentFromStyle: "right",
      numPr: { kind: "reference", numId: 4, ilvl: 1 },
      bookmarks: [{ id: 7, name: "_Ref7" }],
      _autospacingBase: { before: 200, after: null },
      lineSpacingExplicit: "both",
      spacingFromImplicitDefaultStyle: { after: true },
      _sectionProperties: { sectionStart: "nextPage" },
      _propertyChanges: [],
    });

    const result = readParagraphAttrs(node);

    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("Expected paragraph attrs to parse");
    }
    expect(
      result.value.numPr?.kind === "reference" && result.value.numPr.numId,
    ).toBe(4);
    expect(result.value.alignment).toBe("center");
    expect(result.value.alignmentFromStyle).toBe("right");
    expect(result.value.bookmarks?.at(0)?.name).toBe("_Ref7");
    expect(result.value._autospacingBase?.before).toBe(200);
    expect(result.value._autospacingBase?.after).toBeNull();
    expect(result.value.lineSpacingExplicit).toBe("both");
    expect(result.value.spacingFromImplicitDefaultStyle?.after).toBe(true);
    expect(expectParagraphAttrs(node).paraId).toBe("para-1");
  });

  test("shares one frozen paragraph attrs result per node", () => {
    const valid = requireNodeType(schema, "paragraph").create({
      paraId: "para-1",
      alignment: "center",
    });
    const invalid = requireNodeType(schema, "paragraph").create({
      alignment: "sideways",
    });

    const result = readParagraphAttrs(valid);
    expect(readParagraphAttrs(valid)).toBe(result);
    expect(expectParagraphAttrs(valid)).toBe(
      result.ok ? result.value : panic("expected ok"),
    );
    expect(Reflect.set(result, "ok", false)).toBe(false);
    const value = expectParagraphAttrs(valid);
    expect(() => Object.assign(value, { alignment: "right" })).toThrow(
      TypeError,
    );

    const failed = readParagraphAttrs(invalid);
    const issues = failed.ok ? panic("expected issues") : failed.issues;
    expect(Object.isFrozen(issues)).toBe(true);
    expect(issues.every((issue) => Object.isFrozen(issue))).toBe(true);
  });

  test("rejects paragraph preservation payloads that can escape their XML container", () => {
    const node = requireNodeType(schema, "paragraph").create({
      _originalFormatting: {
        preserved: {
          children: [{ index: 0, xml: "</w:pPr><w:sectPr/>" }],
        },
        indentPreservedAttributes: [{ name: 'x="1"/><w:sectPr', value: "1" }],
      },
    });

    const result = readParagraphAttrs(node);

    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.issues.map(({ path }) => path)).toEqual([
        "paragraph.attrs._originalFormatting.preserved.children[0].xml",
        "paragraph.attrs._originalFormatting.indentPreservedAttributes[0].name",
      ]);
    }
  });

  test("rejects paragraph preservation payloads over the aggregate budget", () => {
    const node = requireNodeType(schema, "paragraph").create({
      _originalFormatting: {
        preserved: {
          children: Array.from({ length: 4097 }, () => ({
            index: 0,
            xml: "<w:mirrorIndents/>",
          })),
        },
      },
    });

    const result = readParagraphAttrs(node);

    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.issues.map((issue) => issue.path)).toContain(
        "paragraph.attrs._originalFormatting.preserved.children",
      );
    }
  });

  test("accepts the legacy boolean line-spacing provenance marker", () => {
    const node = requireNodeType(schema, "paragraph").create({
      lineSpacingExplicit: true,
    });
    const result = readParagraphAttrs(node);

    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.lineSpacingExplicit).toBe(true);
    }
  });

  test("validates paragraph property change suggestion provenance", () => {
    const suggested = requireNodeType(schema, "paragraph").create({
      _propertyChanges: [
        {
          type: "paragraphPropertyChange",
          info: {
            id: 1,
            author: "Reviewer",
            provenance: "suggested",
            suggestionId: "suggestion-1",
          },
          previousFormatting: { alignment: "left" },
          currentFormatting: { alignment: "center" },
        },
      ],
    });
    const accepted = requireNodeType(schema, "paragraph").create({
      _propertyChanges: [
        {
          type: "paragraphPropertyChange",
          info: {
            id: 2,
            author: "Reviewer",
            provenance: "user",
            suggestionId: null,
          },
          previousFormatting: { alignment: "left" },
          currentFormatting: { alignment: "center" },
        },
      ],
    });

    expect(readParagraphAttrs(suggested).ok).toBe(true);
    expect(readParagraphAttrs(accepted).ok).toBe(true);

    for (const [info, expectedPath] of [
      [
        { id: 3, author: "Reviewer", provenance: "invalid" },
        "paragraph.attrs._propertyChanges[0].info.provenance",
      ],
      [
        { id: 4, author: "Reviewer", provenance: "suggested", suggestionId: 5 },
        "paragraph.attrs._propertyChanges[0].info.suggestionId",
      ],
    ] as const) {
      const node = requireNodeType(schema, "paragraph").create({
        _propertyChanges: [
          {
            type: "paragraphPropertyChange",
            info,
            previousFormatting: { alignment: "left" },
          },
        ],
      });
      const result = readParagraphAttrs(node);
      expect(result.ok).toBe(false);
      if (!result.ok) {
        expect(result.issues.map((issue) => issue.path)).toContain(
          expectedPath,
        );
      }
    }
  });

  test("rejects malformed paragraph attrs", () => {
    const node = requireNodeType(schema, "paragraph").create({
      alignmentFromStyle: "sideways",
      lineSpacingExplicit: "invalid",
      numPr: { numId: "bad" },
      bookmarks: [{ id: "bad", name: 7 }],
      _emptyHyperlinks: [
        {
          offset: -1,
          href: 42,
          _docxEmptyWrapperStacks: [
            [
              {
                kind: "smartTag",
                element: "place",
                propertiesXml: "<w:smartTagPr>",
              },
            ],
          ],
        },
      ],
    });

    const result = readParagraphAttrs(node);

    expect(result.ok).toBe(false);
    expect(issueMessages(result)).toContain("Expected a number.");
    expect(result.ok ? [] : result.issues.map((issue) => issue.path)).toEqual(
      expect.arrayContaining([
        "paragraph.attrs.alignmentFromStyle",
        "paragraph.attrs.lineSpacingExplicit",
        "paragraph.attrs._emptyHyperlinks[0].offset",
        "paragraph.attrs._emptyHyperlinks[0].href",
        "paragraph.attrs._emptyHyperlinks[0]._docxEmptyWrapperStacks[0][0].propertiesXml",
      ]),
    );
    expect(() => expectParagraphAttrs(node)).toThrow(
      "Invalid ProseMirror paragraph attrs",
    );
  });

  test("bounds empty hyperlink wrapper stacks before validating every stack", () => {
    const wrapperStacks = Array.from({ length: 4097 }, () => []);
    const node = requireNodeType(schema, "paragraph").create({
      _emptyHyperlinks: [{ offset: 0, _docxEmptyWrapperStacks: wrapperStacks }],
    });

    const result = readParagraphAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected paragraph attrs to be rejected");
    }
    expect(result.issues).toEqual([
      {
        path: "paragraph.attrs._emptyHyperlinks[0]._docxEmptyWrapperStacks",
        message:
          "Empty inline wrapper stacks exceed their aggregate resource budget.",
      },
    ]);
  });

  test.each([
    ["a fractional id", { kind: "reference", numId: 1.5 }],
    ["a negative level", { kind: "reference", numId: 1, ilvl: -1 }],
    ["a level without an id", { kind: "reference", ilvl: 1 }],
    ["the reserved id inside a reference", { kind: "reference", numId: 0 }],
    ["a levelOnly with no level", { kind: "levelOnly" }],
    ["no kind at all", { numId: 1, ilvl: 0 }],
    ["an unknown kind", { kind: "sentinel", numId: 1 }],
  ])("rejects paragraph numbering stating %s", (_name, numPr) => {
    const node = requireNodeType(schema, "paragraph").create({ numPr });

    const result = readParagraphAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected paragraph attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toEqual([
      "paragraph.attrs.numPr",
    ]);
  });

  test("rejects malformed paragraph preservation payloads", () => {
    const node = requireNodeType(schema, "paragraph").create({
      borders: { top: { style: 4, size: "wide" } },
      shading: { pattern: "confetti", fill: { rgb: 12 } },
      tabs: [{ position: "720", alignment: "edge", leader: "spark" }],
      defaultTextFormatting: {
        bold: "yes",
        highlight: "neon",
        underline: { style: "zigzag" },
      },
      _autospacingBase: { before: "tight" },
      _sectionProperties: { pageWidth: "wide", orientation: "diagonal" },
      _propertyChanges: [
        {
          type: "runPropertyChange",
          info: {
            id: "1",
            author: 7,
            utcDate: { attribute: "w16du:dateUtc", value: 42 },
          },
        },
      ],
    });

    const result = readParagraphAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected paragraph attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toEqual(
      expect.arrayContaining([
        "paragraph.attrs.borders.top.style",
        "paragraph.attrs.borders.top.size",
        "paragraph.attrs.shading.pattern",
        "paragraph.attrs.shading.fill.rgb",
        "paragraph.attrs.tabs[0].position",
        "paragraph.attrs.tabs[0].alignment",
        "paragraph.attrs.tabs[0].leader",
        "paragraph.attrs.defaultTextFormatting.bold",
        "paragraph.attrs.defaultTextFormatting.highlight",
        "paragraph.attrs.defaultTextFormatting.underline.style",
        "paragraph.attrs._autospacingBase.before",
        "paragraph.attrs._sectionProperties.pageWidth",
        "paragraph.attrs._sectionProperties.orientation",
        "paragraph.attrs._propertyChanges[0].type",
        "paragraph.attrs._propertyChanges[0].info.id",
        "paragraph.attrs._propertyChanges[0].info.author",
        "paragraph.attrs._propertyChanges[0].info.utcDate.value",
      ]),
    );
  });

  test("rejects malformed nested text formatting and paragraph property changes", () => {
    const node = requireNodeType(schema, "paragraph").create({
      defaultTextFormatting: {
        fontFamily: { csTheme: 42 },
        language: { bidi: 7 },
        scale: "wide",
        emphasisMark: "zigzag",
      },
      _propertyChanges: [
        {
          type: "paragraphPropertyChange",
          info: { id: 4, author: "Reviewer" },
          previousFormatting: {
            numPr: { numId: "bad" },
            tabs: [{ position: "720", alignment: "left" }],
            runProperties: { fontSize: "large" },
            suppressLineNumbers: "bad",
            runInWithNext: "bad",
            _autospacingBase: { before: "bad" },
          },
        },
      ],
    });

    const result = readParagraphAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected nested formatting attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toEqual(
      expect.arrayContaining([
        "paragraph.attrs.defaultTextFormatting.fontFamily.csTheme",
        "paragraph.attrs.defaultTextFormatting.language.bidi",
        "paragraph.attrs.defaultTextFormatting.scale",
        "paragraph.attrs.defaultTextFormatting.emphasisMark",
        "paragraph.attrs._propertyChanges[0].previousFormatting.numPr",
        "paragraph.attrs._propertyChanges[0].previousFormatting.tabs[0].position",
        "paragraph.attrs._propertyChanges[0].previousFormatting.runProperties.fontSize",
        "paragraph.attrs._propertyChanges[0].previousFormatting.suppressLineNumbers",
        "paragraph.attrs._propertyChanges[0].previousFormatting.runInWithNext",
        "paragraph.attrs._propertyChanges[0].previousFormatting._autospacingBase.before",
      ]),
    );
  });

  test("accepts a null previous numPr tombstone for an added list", () => {
    const node = requireNodeType(schema, "paragraph").create({
      _propertyChanges: [
        {
          type: "paragraphPropertyChange",
          info: { id: 4, author: "Reviewer" },
          previousFormatting: { numPr: null },
        },
      ],
    });

    expect(readParagraphAttrs(node).ok).toBe(true);
  });

  test("rejects malformed table column widths", () => {
    const node = requireNodeType(schema, "table").create({
      columnWidths: [1200, "bad"],
    });

    const result = readTableAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected table attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toContain(
      "table.attrs.columnWidths[1]",
    );
  });

  test("rejects invalid table row finite attrs", () => {
    const node = requireNodeType(schema, "tableRow").create({
      heightRule: "sometimes",
    });

    const result = readTableRowAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected table row attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toContain(
      "tableRow.attrs.heightRule",
    );
  });

  test("rejects a row move range start whose date is not a string", () => {
    const marker = (date: unknown) => ({
      index: 0,
      marker: {
        type: "moveFromRangeStart",
        id: 20,
        name: "Earlier",
        author: "Prior",
        date,
      },
    });
    const rowType = schema.nodes["tableRow"];
    if (rowType === undefined) throw new TypeError("Expected a row node type.");
    const paths = (date: unknown) => {
      const result = readTableRowAttrs(
        rowType.create({ _moveRangeMarkers: [marker(date)] }),
      );
      return result.ok ? [] : result.issues.map(({ path }) => path);
    };

    expect(paths(null)).toContain(
      "tableRow.attrs._moveRangeMarkers[0].marker.date",
    );
    expect(paths(42)).toContain(
      "tableRow.attrs._moveRangeMarkers[0].marker.date",
    );
    expect(paths("2026-11-28T00:00:00Z")).toEqual([]);
    expect(paths(undefined)).toEqual([]);
  });

  test("rejects malformed UTC metadata on structural table revisions", () => {
    const row = requireNodeType(schema, "tableRow").create({
      trIns: { revisionId: 7, author: "Reviewer", utcDate: 42 },
    });
    const cell = requireNodeType(schema, "tableCell").create({
      colspan: 1,
      rowspan: 1,
      cellMarker: {
        kind: "ins",
        info: { revisionId: 8, author: "Reviewer", utcDate: 42 },
      },
    });
    const rowResult = readTableRowAttrs(row);
    const cellResult = readTableCellAttrs(cell);

    expect(
      rowResult.ok ? [] : rowResult.issues.map(({ path }) => path),
    ).toContain("tableRow.attrs.trIns.utcDate");
    expect(
      cellResult.ok ? [] : cellResult.issues.map(({ path }) => path),
    ).toContain("tableCell.attrs.cellMarker.info.utcDate");
  });

  test("accepts nullable ProseMirror table cell colwidth", () => {
    const node = requireNodeType(schema, "tableCell").create({
      colspan: 1,
      rowspan: 1,
      colwidth: null,
    });

    const result = readTableCellAttrs(node);

    expect(result.ok).toBe(true);
  });

  test("rejects malformed table cell identity metadata", () => {
    const node = requireNodeType(schema, "tableCell").create({
      colspan: 1,
      rowspan: 1,
      _docxCellId: 7,
    });

    const result = readTableCellAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      panic("Expected table cell attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toContain(
      "tableCell.attrs._docxCellId",
    );
  });

  test("accepts unknown OOXML border style strings", () => {
    const paragraph = requireNodeType(schema, "paragraph").create({
      borders: { top: { style: "dashDotDot", size: 8 } },
    });
    const cell = requireNodeType(schema, "tableCell").create({
      colspan: 1,
      rowspan: 1,
      borders: { bottom: { style: "0", size: 0 } },
    });

    expect(readParagraphAttrs(paragraph).ok).toBe(true);
    expect(readTableCellAttrs(cell).ok).toBe(true);
  });

  test("rejects malformed table preservation payloads", () => {
    const table = requireNodeType(schema, "table").create({
      cellMargins: { top: "tight" },
    });
    const cell = requireNodeType(schema, "tableCell").create({
      colspan: 1,
      rowspan: 1,
      borders: { left: { style: 4, color: { auto: "yes" } } },
      margins: { bottom: "low" },
    });

    const tableResult = readTableAttrs(table);
    const cellResult = readTableCellAttrs(cell);

    expect(tableResult.ok).toBe(false);
    if (!tableResult.ok) {
      expect(tableResult.issues.map((issue) => issue.path)).toContain(
        "table.attrs.cellMargins.top",
      );
    }
    expect(cellResult.ok).toBe(false);
    if (!cellResult.ok) {
      expect(cellResult.issues.map((issue) => issue.path)).toEqual(
        expect.arrayContaining([
          "tableCell.attrs.borders.left.style",
          "tableCell.attrs.borders.left.color.auto",
          "tableCell.attrs.margins.bottom",
        ]),
      );
    }
  });

  test("rejects invalid image finite and nested position attrs", () => {
    const node = requireNodeType(schema, "image").create({
      src: "media/image.png",
      wrapText: "diagonal",
      position: {
        horizontal: { relativeTo: "viewport", posOffset: "bad" },
      },
    });

    const result = readImageAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected image attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toContain(
      "image.attrs.wrapText",
    );
    expect(result.issues.map((issue) => issue.path)).toContain(
      "image.attrs.position.horizontal.relativeTo",
    );
    expect(result.issues.map((issue) => issue.path)).toContain(
      "image.attrs.position.horizontal.posOffset",
    );
  });

  test("rejects classified image attrs without replayable XML", () => {
    for (const mode of ["preserveOnly", "previewOnly"]) {
      for (const rawXml of [undefined, "", "   "]) {
        const node = requireNodeType(schema, "image").create({
          src: "",
          _docxRawXml: rawXml,
          _docxRawXmlMode: mode,
        });

        const result = readImageAttrs(node);

        expect(result.ok).toBe(false);
        if (result.ok) {
          throw new Error(`Expected ${mode} image attrs to be rejected`);
        }
        expect(result.issues).toContainEqual({
          path: "image.attrs._docxRawXml",
          message: "Classified drawings require raw XML.",
        });
      }
    }
  });

  test("accepts lifted text boxes only on a preview-only image, and never none", () => {
    const lifted = [{ path: [0], text: "a" }];
    const issuesOf = (attrs: Record<string, unknown>) => {
      const result = readImageAttrs(
        requireNodeType(schema, "image").create({
          src: "",
          _docxRawXml: "<w:drawing/>",
          ...attrs,
        }),
      );
      return result.ok ? [] : result.issues;
    };
    expect(
      issuesOf({
        _docxRawXmlMode: DRAWING_RAW_XML_MODES.PREVIEW_ONLY,
        _docxLiftedTextBoxes: lifted,
      }),
    ).toEqual([]);
    for (const mode of [undefined, DRAWING_RAW_XML_MODES.PRESERVE_ONLY])
      expect(
        issuesOf({ _docxRawXmlMode: mode, _docxLiftedTextBoxes: lifted }),
      ).toContainEqual({
        path: "image.attrs._docxLiftedTextBoxes",
        message: "Only a preview-only drawing lifts text boxes.",
      });
    expect(
      issuesOf({
        _docxRawXmlMode: DRAWING_RAW_XML_MODES.PREVIEW_ONLY,
        _docxLiftedTextBoxes: [],
      }),
    ).toContainEqual({
      path: "image.attrs._docxLiftedTextBoxes",
      message: "Expected a non-empty array.",
    });
  });

  test("clears image attrs with explicit undefined patches", () => {
    const node = requireNodeType(schema, "image").create({
      src: "media/image.png",
      transform: "rotate(90deg)",
      alt: "Existing alt text",
      borderWidth: 2,
      borderColor: "currentColor",
      borderStyle: "solid",
    });

    const retainedNode = requireNodeType(schema, "image").create(
      mergeImageAttrs(node, { width: 120 }),
    );
    expect(retainedNode.attrs["transform"]).toBe("rotate(90deg)");
    expect(retainedNode.attrs["alt"]).toBe("Existing alt text");

    const clearedNode = requireNodeType(schema, "image").create(
      mergeImageAttrs(node, {
        transform: undefined,
        alt: undefined,
        borderWidth: undefined,
        borderColor: undefined,
        borderStyle: undefined,
      }),
    );

    expect(clearedNode.attrs["transform"]).toBeNull();
    expect(clearedNode.attrs["alt"]).toBeNull();
    expect(clearedNode.attrs["borderWidth"]).toBeNull();
    expect(clearedNode.attrs["borderColor"]).toBeNull();
    expect(clearedNode.attrs["borderStyle"]).toBeNull();
  });

  test("invalidates editable raw drawing XML only when image presentation changes", () => {
    const rawXml = "<w:drawing><wp:inline/></w:drawing>";
    const node = requireNodeType(schema, "image").create({
      src: "data:image/png;base64,AA==",
      width: 100,
      rId: "rId1",
      _docxRawXml: rawXml,
    });

    expect(mergeImageAttrs(node, { width: 100 })._docxRawXml).toBe(rawXml);
    expect(mergeImageAttrs(node, { rId: "rId2" })._docxRawXml).toBe(rawXml);
    expect(mergeImageAttrs(node, { width: 120 })._docxRawXml).toBeUndefined();

    const preserveOnly = requireNodeType(schema, "image").create({
      src: "",
      width: 100,
      _docxRawXml: rawXml,
      _docxRawXmlMode: DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
    });
    expect(mergeImageAttrs(preserveOnly, { width: 120 })._docxRawXml).toBe(
      rawXml,
    );
  });

  test("rejects malformed field and math attrs", () => {
    const field = requireNodeType(schema, "field").create({
      fieldType: "NOT_A_FIELD",
      fieldKind: "nested",
      fldLock: "true",
    });
    const math = requireNodeType(schema, "math").create({
      display: "display",
      ommlXml: 42,
    });

    const fieldResult = readFieldAttrs(field);
    const mathResult = readMathAttrs(math);

    expect(fieldResult.ok).toBe(false);
    if (!fieldResult.ok) {
      expect(fieldResult.issues.map((issue) => issue.path)).toContain(
        "field.attrs.fieldType",
      );
      expect(fieldResult.issues.map((issue) => issue.path)).toContain(
        "field.attrs.fieldKind",
      );
      expect(fieldResult.issues.map((issue) => issue.path)).toContain(
        "field.attrs.fldLock",
      );
    }
    expect(mathResult.ok).toBe(false);
    if (!mathResult.ok) {
      expect(mathResult.issues.map((issue) => issue.path)).toContain(
        "math.attrs.display",
      );
      expect(mathResult.issues.map((issue) => issue.path)).toContain(
        "math.attrs.ommlXml",
      );
    }
  });

  test("rejects malformed retained empty field result runs", () => {
    const field = requireNodeType(schema, "field").create({
      fieldType: "PAGE",
      instruction: " PAGE ",
      displayText: "",
      fieldKind: "simple",
      _docxEmptyResultRuns: [
        {
          type: "run",
          content: [{ type: "text", text: "visible" }],
          formatting: { bold: "yes" },
          propertyChanges: [{ type: "unknown" }],
          preservedAttributes: "invalid",
        },
      ],
    });

    const result = readFieldAttrs(field);
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.issues.map((issue) => issue.path)).toContain(
        "field.attrs._docxEmptyResultRuns[0].content",
      );
      expect(result.issues.map((issue) => issue.path)).toContain(
        "field.attrs._docxEmptyResultRuns[0].formatting.bold",
      );
      expect(result.issues.map((issue) => issue.path)).toContain(
        "field.attrs._docxEmptyResultRuns[0].propertyChanges[0].type",
      );
      expect(result.issues.map((issue) => issue.path)).toContain(
        "field.attrs._docxEmptyResultRuns[0].preservedAttributes",
      );
    }
  });

  test("rejects complex-field metadata on a simple field", () => {
    const field = requireNodeType(schema, "field").create({
      fieldType: "FORMCHECKBOX",
      instruction: " FORMCHECKBOX ",
      displayText: "",
      fieldKind: "simple",
      formFieldDataXml: "<w:ffData/>",
    });
    const result = readFieldAttrs(field);
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.issues.map(({ path }) => path)).toContain(
        "field.attrs.formFieldDataXml",
      );
    }
  });

  test("rejects malformed hard break attrs", () => {
    const node = requireNodeType(schema, "hardBreak").create({
      breakType: "page",
      clear: "both",
    });

    const result = readHardBreakAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected hard break attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toContain(
      "hardBreak.attrs.breakType",
    );
    expect(result.issues.map((issue) => issue.path)).toContain(
      "hardBreak.attrs.clear",
    );
  });

  test("rejects break attributes on a carriage-return element", () => {
    const node = requireNodeType(schema, "hardBreak").create({
      sourceElement: "cr",
      breakType: "column",
      clear: "left",
    });

    const result = readHardBreakAttrs(node);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected carriage-return attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toEqual([
      "hardBreak.attrs.breakType",
      "hardBreak.attrs.clear",
    ]);
  });

  test("rejects malformed page-break run attrs", () => {
    const node = requireNodeType(schema, "pageBreakRun").create({
      clear: "both",
    });

    const result = readPageBreakRunAttrs(node);

    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.issues.map((issue) => issue.path)).toContain(
        "pageBreakRun.attrs.clear",
      );
    }
  });

  test("rejects malformed page-break source-run ownership", () => {
    const mark = requireMarkType(schema, "runIdentity").create({ id: -1 });

    const result = readRunIdentityMarkAttrs(mark);

    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.issues.map((issue) => issue.path)).toContain(
        "runIdentity.attrs.id",
      );
    }
  });

  test("rejects malformed SDT list item attrs", () => {
    const sdt = requireNodeType(schema, "sdt").create({
      sdtType: "custom",
      lock: "frozen",
      listItems: JSON.stringify([{ displayText: 7, value: null }]),
      checked: "true",
    });

    const result = readSdtAttrs(sdt);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected SDT attrs to be rejected");
    }
    expect(result.issues.map((issue) => issue.path)).toContain(
      "sdt.attrs.sdtType",
    );
    expect(result.issues.map((issue) => issue.path)).toContain(
      "sdt.attrs.lock",
    );
    expect(result.issues.map((issue) => issue.path)).toContain(
      "sdt.attrs.listItems[0].displayText",
    );
    expect(result.issues.map((issue) => issue.path)).toContain(
      "sdt.attrs.checked",
    );
  });

  test("rejects malformed shape and text box attrs", () => {
    const shape = requireNodeType(schema, "shape").create({
      fill: {
        type: "custom",
        gradient: { type: "linear", stops: [{ position: "0", color: 7 }] },
      },
      outlineColor: { rgb: 7, alpha: "opaque" },
      displayMode: "sideways",
      outlineHeadEnd: { type: "hook", width: "wide" },
    });
    const textBox = requireNodeType(schema, "textBox").create({
      width: "wide",
      cssFloat: "center",
      wrapType: "sideways",
      position: { vertical: { relativeTo: "ceiling" } },
      _docxTrackedChange: {
        type: "replacement",
        info: { id: "41", author: 7 },
      },
      _docxInlineSdts: [{ sdtType: "custom", id: "forty-two" }],
    });

    const shapeResult = readShapeAttrs(shape);
    const textBoxResult = readTextBoxAttrs(textBox);

    expect(shapeResult.ok).toBe(false);
    if (!shapeResult.ok) {
      expect(shapeResult.issues.map((issue) => issue.path)).toContain(
        "shape.attrs.fill.type",
      );
      expect(shapeResult.issues.map((issue) => issue.path)).toContain(
        "shape.attrs.fill.gradient.stops[0].position",
      );
      expect(shapeResult.issues.map((issue) => issue.path)).toContain(
        "shape.attrs.outlineColor.alpha",
      );
      expect(shapeResult.issues.map((issue) => issue.path)).toContain(
        "shape.attrs.displayMode",
      );
      expect(shapeResult.issues.map((issue) => issue.path)).toContain(
        "shape.attrs.outlineHeadEnd.type",
      );
      expect(shapeResult.issues.map((issue) => issue.path)).toContain(
        "shape.attrs.outlineHeadEnd.width",
      );
    }
    expect(textBoxResult.ok).toBe(false);
    if (!textBoxResult.ok) {
      expect(textBoxResult.issues.map((issue) => issue.path)).toContain(
        "textBox.attrs.width",
      );
      expect(textBoxResult.issues.map((issue) => issue.path)).toContain(
        "textBox.attrs.cssFloat",
      );
      expect(textBoxResult.issues.map((issue) => issue.path)).toContain(
        "textBox.attrs.wrapType",
      );
      expect(textBoxResult.issues.map((issue) => issue.path)).toContain(
        "textBox.attrs.position.vertical.relativeTo",
      );
      expect(textBoxResult.issues.map((issue) => issue.path)).toContain(
        "textBox.attrs._docxTrackedChange.type",
      );
      expect(textBoxResult.issues.map((issue) => issue.path)).toContain(
        "textBox.attrs._docxTrackedChange.info.id",
      );
      expect(textBoxResult.issues.map((issue) => issue.path)).toContain(
        "textBox.attrs._docxTrackedChange.info.author",
      );
      expect(textBoxResult.issues.map((issue) => issue.path)).toContain(
        "textBox.attrs._docxInlineSdts[0].sdtType",
      );
      expect(textBoxResult.issues.map((issue) => issue.path)).toContain(
        "textBox.attrs._docxInlineSdts[0].id",
      );
    }
  });

  test("accepts the legacy center text-box alignment", () => {
    const result = readTextBoxAttrs(
      requireNodeType(schema, "textBox").create({ verticalAlign: "center" }),
    );

    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.verticalAlign).toBe("center");
    }
  });

  test("rejects malformed text-box anchor attrs", () => {
    const anchor = requireNodeType(schema, "textBoxAnchor").create({
      anchorId: 7,
    });
    const result = readTextBoxAnchorAttrs(anchor);

    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.issues.map((issue) => issue.path)).toContain(
        "textBoxAnchor.attrs.anchorId",
      );
    }
  });

  test("accepts non-OOXML outline styles persisted in existing docs", () => {
    // The folio attr also holds values outside ST_PresetLineDashVal: the CSS
    // aliases `dashed`/`dotted` (mapped to OOXML on export) and the `"none"`
    // no-outline sentinel. All must validate rather than panic, and stay
    // unchanged. See OUTLINE_STYLE_ATTR_VALUES. eigenpal #694.
    for (const outlineStyle of ["none", "dashed", "dotted"] as const) {
      const shapeResult = readShapeAttrs(
        requireNodeType(schema, "shape").create({ outlineStyle }),
      );
      const textBoxResult = readTextBoxAttrs(
        requireNodeType(schema, "textBox").create({ outlineStyle }),
      );

      expect(shapeResult.ok).toBe(true);
      if (shapeResult.ok) {
        expect(shapeResult.value.outlineStyle).toBe(outlineStyle);
      }
      expect(textBoxResult.ok).toBe(true);
      if (textBoxResult.ok) {
        expect(textBoxResult.value.outlineStyle).toBe(outlineStyle);
      }
    }
  });

  test("rejects malformed hyperlink mark attrs", () => {
    const mark = requireMarkType(schema, "hyperlink").create({
      href: 42,
      target: 7,
      history: "yes",
      docLocation: false,
    });

    const result = readHyperlinkMarkAttrs(mark);

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("Expected hyperlink attrs to be rejected");
    }
    expect(result.issues).toContainEqual({
      path: "hyperlink.attrs.href",
      message: "Expected a string.",
    });
    expect(result.issues.map((issue) => issue.path)).toEqual(
      expect.arrayContaining([
        "hyperlink.attrs.target",
        "hyperlink.attrs.history",
        "hyperlink.attrs.docLocation",
      ]),
    );
  });

  test.each([Number.MAX_SAFE_INTEGER + 1, Number.POSITIVE_INFINITY])(
    "rejects an unsafe imported hyperlink index %p",
    (_docxHyperlinkIndex) => {
      const result = readHyperlinkMarkAttrs(
        requireMarkType(schema, "hyperlink").create({
          href: "https://example.com/doc",
          _docxHyperlinkIndex,
        }),
      );

      expect(result.ok).toBe(false);
      if (!result.ok) {
        expect(result.issues.map((issue) => issue.path)).toContain(
          "hyperlink.attrs._docxHyperlinkIndex",
        );
      }
    },
  );

  test("rejects a malformed note-reference custom-mark decision", () => {
    const mark = requireMarkType(schema, "footnoteRef").create({
      occurrenceId: "fixture-note",
      id: "7",
      customMarkFollows: "yes",
    });

    const result = readFootnoteRefMarkAttrs(mark);

    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.issues).toContainEqual({
        path: "footnoteRef.attrs.customMarkFollows",
        message: "Expected a boolean.",
      });
    }
  });

  test("rejects malformed text formatting mark attrs", () => {
    const underline = requireMarkType(schema, "underline").create({
      style: "diagonal",
      color: { rgb: 123, themeColor: "brandAccent" },
    });
    const textColor = requireMarkType(schema, "textColor").create({
      themeColor: "brandAccent",
    });
    const fontSize = requireMarkType(schema, "fontSize").create({ size: "24" });
    const highlight = requireMarkType(schema, "highlight").create({
      color: "customYellow",
    });

    const underlineResult = readUnderlineMarkAttrs(underline);
    const textColorResult = readTextColorMarkAttrs(textColor);
    const fontSizeResult = readFontSizeMarkAttrs(fontSize);
    const highlightResult = readHighlightMarkAttrs(highlight);

    expect(underlineResult.ok).toBe(false);
    if (!underlineResult.ok) {
      expect(underlineResult.issues.map((issue) => issue.path)).toContain(
        "underline.attrs.style",
      );
      expect(underlineResult.issues.map((issue) => issue.path)).toContain(
        "underline.attrs.color.rgb",
      );
      expect(underlineResult.issues.map((issue) => issue.path)).toContain(
        "underline.attrs.color.themeColor",
      );
    }
    expect(textColorResult.ok).toBe(false);
    if (!textColorResult.ok) {
      expect(textColorResult.issues.map((issue) => issue.path)).toContain(
        "textColor.attrs.themeColor",
      );
    }
    expect(fontSizeResult.ok).toBe(false);
    if (!fontSizeResult.ok) {
      expect(fontSizeResult.issues).toContainEqual({
        path: "fontSize.attrs.size",
        message: "Expected a number.",
      });
    }
    expect(highlightResult.ok).toBe(false);
    if (!highlightResult.ok) {
      expect(highlightResult.issues.map((issue) => issue.path)).toContain(
        "highlight.attrs.color",
      );
    }
  });

  test("rejects malformed comment and tracked-change mark attrs", () => {
    const comment = requireMarkType(schema, "comment").create({
      commentId: "7",
    });
    const insertion = requireMarkType(schema, "insertion").create({
      revisionId: "42",
      author: 12,
      utcDate: 42,
      moveKind: "moveAround",
    });

    const commentResult = readCommentMarkAttrs(comment);
    const insertionResult = readTrackedChangeMarkAttrs(insertion);

    expect(commentResult.ok).toBe(false);
    if (!commentResult.ok) {
      expect(commentResult.issues).toContainEqual({
        path: "comment.attrs.commentId",
        message: "Expected a number.",
      });
    }
    expect(insertionResult.ok).toBe(false);
    if (!insertionResult.ok) {
      expect(insertionResult.issues.map((issue) => issue.path)).toContain(
        "insertion.attrs.revisionId",
      );
      expect(insertionResult.issues.map((issue) => issue.path)).toContain(
        "insertion.attrs.author",
      );
      expect(insertionResult.issues.map((issue) => issue.path)).toContain(
        "insertion.attrs.moveKind",
      );
      expect(insertionResult.issues.map((issue) => issue.path)).toContain(
        "insertion.attrs.utcDate",
      );
    }
  });

  test("tracked-change marks round-trip provenance and suggestionId", () => {
    const userInsertion = requireMarkType(schema, "insertion").create({
      revisionId: 1,
      author: "A",
    });
    const userResult = readTrackedChangeMarkAttrs(userInsertion);
    expect(userResult.ok).toBe(true);
    if (userResult.ok) {
      // Defaults fill in for existing/legacy marks; the reader normalizes the
      // null suggestionId default to an absent optional field.
      expect(userResult.value.provenance).toBe("user");
      expect(userResult.value.suggestionId).toBeUndefined();
    }

    const suggested = requireMarkType(schema, "deletion").create({
      revisionId: 2,
      author: "AI",
      provenance: "suggested",
      suggestionId: "s1",
    });
    const suggestedResult = readTrackedChangeMarkAttrs(suggested);
    expect(suggestedResult.ok).toBe(true);
    if (suggestedResult.ok) {
      expect(suggestedResult.value.provenance).toBe("suggested");
      expect(suggestedResult.value.suggestionId).toBe("s1");
    }
  });

  test("validates lossless run-formatting cancellation shading", () => {
    const shading = {
      pattern: "nil" as const,
      color: { rgb: "112233" },
      fill: { themeColor: "accent1" as const, themeShade: "80" },
    };
    const valid = readRunFormattingOverrideMarkAttrs(
      requireMarkType(schema, "runFormattingOverride").create({ shading }),
    );
    expect(valid).toEqual({
      ok: true,
      value: expect.objectContaining({ shading }),
    });

    const invalid = readRunFormattingOverrideMarkAttrs(
      requireMarkType(schema, "runFormattingOverride").create({
        shading: { pattern: "not-a-pattern", fill: { rgb: 123 } },
      }),
    );
    expect(invalid.ok).toBe(false);
    if (!invalid.ok) {
      expect(invalid.issues.map((issue) => issue.path)).toEqual(
        expect.arrayContaining([
          "runFormattingOverride.attrs.shading.pattern",
          "runFormattingOverride.attrs.shading.fill.rgb",
        ]),
      );
    }

    const active = readRunFormattingOverrideMarkAttrs(
      requireMarkType(schema, "runFormattingOverride").create({
        shading: { pattern: "clear", fill: { rgb: "AABBCC" } },
      }),
    );
    expect(active.ok).toBe(false);
    if (!active.ok) {
      expect(active.issues).toContainEqual({
        path: "runFormattingOverride.attrs.shading.pattern",
        message: 'Expected "nil".',
      });
    }
  });

  test("rejects an invalid tracked-change provenance", () => {
    const insertion = requireMarkType(schema, "insertion").create({
      revisionId: 1,
      author: "A",
      provenance: "bogus",
    });
    const result = readTrackedChangeMarkAttrs(insertion);
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.issues.map((issue) => issue.path)).toContain(
        "insertion.attrs.provenance",
      );
    }
  });

  test("accepts a current complex-script clear against an imported direct baseline", () => {
    const result = readRunFormattingOverrideMarkAttrs(
      requireMarkType(schema, "runFormattingOverride").create({
        _authoredOn: ["boldCs"],
        complexScriptPropertyAbsences: ["boldCs"],
      }),
    );

    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value._authoredOn).toEqual(["boldCs"]);
      expect(result.value.complexScriptPropertyAbsences).toEqual(["boldCs"]);
    }
  });
});
