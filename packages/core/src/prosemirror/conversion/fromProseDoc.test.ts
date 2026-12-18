import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import type { Node as PMNode } from "prosemirror-model";
import {
  EditorState,
  NodeSelection,
  type Transaction,
} from "prosemirror-state";
import { Step } from "prosemirror-transform";

import { PARSE_WARNING_CODES } from "@stll/docx-core/model";

import { fixtureRelationshipId } from "../../../../../test/relationshipId";
import {
  acceptAllChanges,
  acceptChange,
  rejectAIEditRevision,
  rejectAllChanges,
  rejectChange,
  resolveAllChangesInHeadlessState,
} from "../../__tests__/reference-editor/comments";
import { pluginsForHeadlessRevisionResolution } from "../../__tests__/reference-editor/headlessRevisionResolutionGuard";
import { parseDocx } from "../../docx/parser";
import { createDocx } from "../../docx/rezip";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  Run,
  Table,
  TableCell,
  TrackedChangeInfo,
  TrackedRunChange,
} from "../../types/document";
import { pixelsToEmu } from "../../utils/units";
import { expectHardBreakAttrs, expectParagraphAttrs } from "../attrs";
import { toggleBold } from "../commands/formatting";
import { directParagraphSpacing } from "../paragraphSpacing";
import { schema } from "../schema";
import { validateProseMirrorDocument } from "../validation";
import { stableProjectionIdentity } from "./__tests__/stableProjectionIdentity";
import { fromProseDoc, proseDocToBlocks } from "./fromProseDoc";
import { toProseDoc } from "./toProseDoc";

describe("fromProseDoc", () => {
  test.each(["simple", "complex"] as const)(
    "retains a %s field when its sole text-box anchor is removed",
    async (fieldKind) => {
      const document = documentWithTextBoxParagraph({ includeText: false });
      const sourceParagraph = document.package.document.content.at(0);
      if (sourceParagraph?.type !== "paragraph")
        panic("Expected source paragraph");
      const resultRun = sourceParagraph.content.at(0);
      if (resultRun?.type !== "run") panic("Expected source text-box run");
      const fieldCode = [
        {
          type: "run",
          formatting: { italic: true },
          content: [{ type: "instrText", text: " PAGE " }],
        },
      ] satisfies Run[];
      const sourceField =
        fieldKind === "complex"
          ? {
              type: "complexField" as const,
              instruction: " PAGE ",
              fieldType: "PAGE" as const,
              fieldCode,
              fieldResult: [resultRun],
            }
          : {
              type: "simpleField" as const,
              instruction: " PAGE ",
              fieldType: "PAGE" as const,
              content: [resultRun],
            };
      sourceParagraph.content = [sourceField];
      const proseDocument = toProseDoc(document);
      const fieldParagraph = proseDocument.firstChild;
      if (!fieldParagraph) panic("Expected projected field paragraph");
      let saved = fromProseDoc(
        schema.node("doc", null, [fieldParagraph]),
        document,
        {
          stylesheetSource: { type: "package" },
        },
      );
      const expectedField =
        sourceField.type === "complexField"
          ? { ...sourceField, fieldResult: [] }
          : { ...sourceField, content: [] };
      const savedParagraph = saved.package.document.content.at(0);
      expect(
        savedParagraph?.type === "paragraph"
          ? savedParagraph.content
          : undefined,
      ).toEqual([expectedField]);
      for (let cycle = 0; cycle < 2; cycle += 1) {
        const reopened = await parseDocx(await createDocx(saved), {
          detectVariables: false,
          preloadFonts: false,
        });
        const paragraph = reopened.package.document.content.at(0);
        const field =
          paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
        expect(field?.type).toBe(sourceField.type);
        if (field?.type !== "simpleField" && field?.type !== "complexField")
          panic("Expected retained field");
        expect(field.instruction).toBe(sourceField.instruction);
        expect(
          field.type === "complexField" ? field.fieldResult : field.content,
        ).toEqual([]);
        if (field.type === "complexField")
          expect(field.fieldCode).toMatchObject(fieldCode);
        saved = fromProseDoc(toProseDoc(reopened), reopened, {
          stylesheetSource: { type: "package" },
        });
      }
    },
  );

  test.each([
    {
      name: "paragraph style",
      node: schema.node("paragraph", { styleId: "BodyStyle" }, [
        schema.text("Text"),
      ]),
    },
    {
      name: "paragraph-mark character style",
      node: schema.node(
        "paragraph",
        {
          _originalFormatting: { runProperties: { styleId: "MarkStyle" } },
        },
        [schema.text("Text")],
      ),
    },
    {
      name: "table style",
      node: schema.node("table", { styleId: "TableStyle" }, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("Text")]),
          ]),
        ]),
      ]),
    },
  ])("refuses a missing stylesheet for $name without mutation", ({ node }) => {
    const pmDoc = schema.node("doc", null, [node]);
    const before = pmDoc.toJSON();
    expect(() =>
      fromProseDoc(pmDoc, undefined, { stylesheetSource: { type: "package" } }),
    ).toThrow(
      "Saving style-dependent content requires its authoritative stylesheet.",
    );
    expect(pmDoc.toJSON()).toEqual(before);
  });

  test("uses an explicit empty stylesheet for unresolved character references", () => {
    const styles = { styles: [] };
    const baseDocument: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  formatting: { bold: true, styleId: "MissingCharacterStyle" },
                  content: [{ type: "text", text: "Authored formatting" }],
                },
              ],
            },
          ],
        },
      },
    };
    const pmDoc = toProseDoc(baseDocument, { styles });
    const expected = proseDocToBlocks(pmDoc, undefined, styles);
    const restored = fromProseDoc(pmDoc, baseDocument, {
      stylesheetSource: { type: "supplied", styles },
    }).package.document.content;

    expect(expected.at(0)).toMatchObject({
      type: "paragraph",
      content: [
        {
          type: "run",
          formatting: { bold: true, styleId: "MissingCharacterStyle" },
        },
      ],
    });
    expect(restored).toEqual(expected);
  });

  test("does not author table-default fonts onto a deleted formatted header run", () => {
    const document: Document = {
      package: {
        styles: {
          styles: [
            {
              styleId: "Normal",
              type: "paragraph",
              default: true,
            },
            {
              styleId: "HeaderTable",
              type: "table",
              rPr: {
                fontFamily: { ascii: "Aptos", hAnsi: "Aptos" },
                fontSize: 24,
              },
            },
          ],
        },
        document: {
          content: [
            {
              type: "table",
              formatting: { styleId: "HeaderTable" },
              rows: [
                {
                  cells: [
                    {
                      content: [
                        {
                          type: "paragraph",
                          content: [
                            {
                              type: "run",
                              formatting: {
                                bold: true,
                                color: { rgb: "FFFFFF" },
                              },
                              content: [{ type: "text", text: "Header" }],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const prose = toProseDoc(document, { styles: document.package.styles });
    let textFrom: number | undefined;
    prose.descendants((node, pos) => {
      if (node.isText && node.text === "Header") {
        textFrom = pos;
        return false;
      }
      return true;
    });
    if (textFrom === undefined) {
      throw new Error("Expected table header text");
    }

    const deleted = EditorState.create({ doc: prose }).tr.addMark(
      textFrom,
      textFrom + "Header".length,
      schema.mark("deletion", {
        revisionId: 1,
        author: "Folio",
        date: "2026-09-13",
      }),
    ).doc;
    const restored = fromProseDoc(deleted, document, {
      stylesheetSource: { type: "package" },
    });
    const table = restored.package.document.content.at(0);
    if (table?.type !== "table") {
      throw new Error("Expected table");
    }
    const paragraph = table.rows.at(0)?.cells.at(0)?.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected table header paragraph");
    }
    const deletion = paragraph.content.at(0);
    if (deletion?.type !== "deletion") {
      throw new Error("Expected deletion");
    }
    const run = deletion.content.at(0);
    if (run?.type !== "run") {
      throw new Error("Expected deleted run");
    }

    expect(run.formatting).toEqual({ bold: true, color: { rgb: "FFFFFF" } });
  });

  test("round-trips naked bookmark boundaries through a JSON-cloned editor model", () => {
    const paragraph = {
      type: "paragraph",
      formatting: { spaceAfter: 160 },
      content: [
        {
          type: "bookmarkStart",
          id: 17,
          name: "clause",
          colFirst: 2,
          colLast: 4,
        },
        { type: "run", content: [{ type: "text", text: "Clause" }] },
        { type: "bookmarkEnd", id: 17 },
      ],
    } as const satisfies Paragraph;
    const document: Document = {
      package: { document: { content: [paragraph] } },
    };

    const pmDoc = toProseDoc(document);
    const cloned = pmDoc.type.schema.nodeFromJSON(pmDoc.toJSON());
    const roundTripped = fromProseDoc(cloned, undefined, {
      stylesheetSource: { type: "package" },
    });

    expect(roundTripped.package.document.content).toEqual([paragraph]);
  });

  test.each([
    {
      name: "starts outside and ends inside a hyperlink",
      content: [
        {
          type: "bookmarkStart",
          id: 18,
          name: "crossing-link",
          colFirst: 1,
          colLast: 3,
        },
        {
          type: "hyperlink",
          href: "https://example.com/terms",
          rId: "rId18",
          tooltip: "Terms",
          children: [
            { type: "run", content: [{ type: "text", text: "Terms" }] },
            { type: "bookmarkEnd", id: 18 },
          ],
        },
      ],
    },
    {
      name: "starts inside and ends outside a hyperlink",
      content: [
        {
          type: "hyperlink",
          href: "https://example.com/terms",
          rId: "rId19",
          tooltip: "Terms",
          children: [
            { type: "bookmarkStart", id: 19, name: "crossing-link" },
            { type: "run", content: [{ type: "text", text: "Terms" }] },
          ],
        },
        { type: "bookmarkEnd", id: 19 },
      ],
    },
  ] as const)("round-trips a bookmark that $name", ({ content }) => {
    const paragraph = {
      type: "paragraph",
      formatting: { spaceAfter: 160 },
      content,
    } as const satisfies Paragraph;
    const document: Document = {
      package: { document: { content: [paragraph] } },
    };

    const pmDoc = toProseDoc(document);
    const cloned = pmDoc.type.schema.nodeFromJSON(
      JSON.parse(JSON.stringify(pmDoc.toJSON())),
    );
    const roundTripped = fromProseDoc(cloned, undefined, {
      stylesheetSource: { type: "package" },
    });

    expect(roundTripped.package.document.content).toEqual([paragraph]);
  });

  test.each([
    {
      name: "ends in a simple-field hyperlink",
      content: [
        { type: "bookmarkStart", id: 20, name: "field-link" },
        {
          type: "simpleField",
          instruction: " REF field-link \\h ",
          fieldType: "REF",
          content: [
            {
              type: "hyperlink",
              href: "https://example.com/field",
              rId: "rId20",
              children: [
                {
                  type: "run",
                  content: [{ type: "text", text: "Field value" }],
                },
                { type: "bookmarkEnd", id: 20 },
              ],
            },
          ],
        },
      ],
    },
    {
      name: "starts and ends in a simple-field hyperlink",
      content: [
        {
          type: "simpleField",
          instruction: " REF field-link \\h ",
          fieldType: "REF",
          content: [
            {
              type: "hyperlink",
              anchor: "field-link",
              tooltip: "Field target",
              children: [
                { type: "bookmarkStart", id: 21, name: "field-link" },
                {
                  type: "run",
                  content: [{ type: "text", text: "Field value" }],
                },
                { type: "bookmarkEnd", id: 21 },
              ],
            },
          ],
        },
      ],
    },
  ] as const)("round-trips a bookmark that $name", ({ content }) => {
    const paragraph = {
      type: "paragraph",
      formatting: { spaceAfter: 160 },
      content,
    } as const satisfies Paragraph;
    const document: Document = {
      package: { document: { content: [paragraph] } },
    };

    const pmDoc = toProseDoc(document);
    const field =
      content.at(0)?.type === "simpleField"
        ? pmDoc.firstChild?.firstChild
        : pmDoc.firstChild?.lastChild;
    expect(field?.type.name).toBe("structuredField");
    expect(field?.childCount).toBeGreaterThan(0);
    expect(field?.attrs["_docxSimpleFieldContent"]).toBeUndefined();
    const cloned = pmDoc.type.schema.nodeFromJSON(
      JSON.parse(JSON.stringify(pmDoc.toJSON())),
    );
    const roundTripped = fromProseDoc(cloned, undefined, {
      stylesheetSource: { type: "package" },
    });

    expect(roundTripped.package.document.content).toEqual([paragraph]);
  });

  test("round-trips a complex field result without structural payload", () => {
    const paragraph = {
      type: "paragraph",
      formatting: { spaceAfter: 160 },
      content: [
        {
          type: "complexField",
          instruction: " PAGE ",
          fieldType: "PAGE",
          fieldCode: [],
          fieldResult: [
            { type: "run", content: [{ type: "text", text: "7" }] },
          ],
        },
      ],
    } as const satisfies Paragraph;
    const document: Document = {
      package: { document: { content: [paragraph] } },
    };

    const pmDoc = toProseDoc(document);
    const field = pmDoc.firstChild?.firstChild;
    expect(field?.type.name).toBe("field");
    expect(field?.childCount).toBe(0);
    const cloned = pmDoc.type.schema.nodeFromJSON(
      JSON.parse(JSON.stringify(pmDoc.toJSON())),
    );

    expect(
      fromProseDoc(cloned, undefined, { stylesheetSource: { type: "package" } })
        .package.document.content,
    ).toEqual([paragraph]);
  });

  test.each([
    { content: [], label: "no result run" },
    {
      content: [{ type: "run", content: [{ type: "text", text: "" }] }],
      label: "an empty result run",
    },
    {
      content: [
        { type: "run", formatting: {}, content: [{ type: "text", text: "" }] },
      ],
      label: "an explicit empty result property set",
    },
    {
      content: [
        {
          type: "run",
          formatting: { bold: true },
          content: [{ type: "text", text: "" }],
        },
      ],
      label: "a formatted empty result run",
    },
    {
      content: [
        {
          type: "run",
          formatting: { bold: true },
          content: [{ type: "text", text: "" }],
        },
        {
          type: "run",
          formatting: { italic: true },
          content: [{ type: "text", text: "" }],
        },
      ],
      label: "differently formatted empty result runs",
    },
    {
      content: [
        { type: "run", content: [{ type: "text", text: "" }] },
        {
          type: "run",
          formatting: { italic: true },
          content: [{ type: "text", text: "" }],
        },
      ],
      label: "an unformatted run before a formatted one",
    },
  ] as const)("preserves a simple field with $label", ({ content }) => {
    const paragraph = {
      type: "paragraph",
      content: [
        {
          type: "simpleField",
          instruction: " PAGE ",
          fieldType: "PAGE",
          content,
        },
      ],
    } as const satisfies Paragraph;
    const document: Document = {
      package: { document: { content: [paragraph] } },
    };
    const pmDoc = toProseDoc(document);
    const cloned = pmDoc.type.schema.nodeFromJSON(
      JSON.parse(JSON.stringify(pmDoc.toJSON())),
    );

    expect(
      fromProseDoc(cloned, undefined, { stylesheetSource: { type: "package" } })
        .package.document.content,
    ).toEqual([paragraph]);
  });

  test.each([
    { fieldResult: [], label: "no result run" },
    {
      fieldResult: [
        {
          type: "run",
          formatting: { bold: true },
          content: [{ type: "text", text: "" }],
        },
        {
          type: "run",
          formatting: { italic: true },
          content: [{ type: "text", text: "" }],
        },
      ],
      label: "differently formatted empty result runs",
    },
    {
      fieldResult: [
        { type: "run", content: [{ type: "text", text: "" }] },
        {
          type: "run",
          formatting: { italic: true },
          content: [{ type: "text", text: "" }],
        },
      ],
      label: "an unformatted run before a formatted one",
    },
  ] as const)("preserves a complex field with $label", ({ fieldResult }) => {
    const paragraph = {
      type: "paragraph",
      content: [
        {
          type: "complexField",
          instruction: " PAGE ",
          fieldType: "PAGE",
          fieldCode: [],
          fieldResult,
        },
      ],
    } as const satisfies Paragraph;
    const document: Document = {
      package: { document: { content: [paragraph] } },
    };
    const pmDoc = toProseDoc(document);
    const cloned = pmDoc.type.schema.nodeFromJSON(
      JSON.parse(JSON.stringify(pmDoc.toJSON())),
    );

    expect(
      fromProseDoc(cloned, undefined, { stylesheetSource: { type: "package" } })
        .package.document.content,
    ).toEqual([paragraph]);
  });

  test("a newly populated result replaces an authored empty run", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "simpleField",
                  instruction: " PAGE ",
                  fieldType: "PAGE",
                  content: [
                    {
                      type: "run",
                      formatting: { bold: true },
                      content: [{ type: "text", text: "" }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const field = toProseDoc(document).firstChild?.firstChild;
    if (!field) throw new Error("Expected field");
    const edited = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node(
          "field",
          { ...field.attrs, displayText: "42" },
          null,
          field.marks,
        ),
      ]),
    ]);
    const paragraph = fromProseDoc(edited, undefined, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    const result =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    if (result?.type !== "simpleField")
      throw new Error("Expected simple field");

    expect(result.content).toEqual([
      {
        type: "run",
        formatting: { bold: true },
        content: [{ type: "text", text: "42" }],
      },
    ]);
  });

  test.each([
    { fieldKind: "simple", mode: "accept", expectedFormatting: { bold: true } },
    {
      fieldKind: "simple",
      mode: "reject",
      expectedFormatting: { italic: true },
    },
    {
      fieldKind: "complex",
      mode: "accept",
      expectedFormatting: { bold: true },
    },
    {
      fieldKind: "complex",
      mode: "reject",
      expectedFormatting: { italic: true },
    },
  ] as const)(
    "$mode of an empty $fieldKind field's run property change updates its retained result",
    ({ fieldKind, mode, expectedFormatting }) => {
      const run: Run = {
        type: "run",
        formatting: { bold: true },
        propertyChanges: [
          {
            type: "runPropertyChange",
            info: { id: 42, author: "Reviewer", date: "2026-09-26" },
            previousFormatting: { italic: true },
            currentFormatting: { bold: true },
          },
        ],
        content: [{ type: "text", text: "" }],
      };
      const untouched: Run = {
        type: "run",
        formatting: { underline: { style: "single" } },
        content: [{ type: "text", text: "" }],
      };
      const field = (
        fieldKind === "simple"
          ? {
              type: "simpleField",
              instruction: " PAGE ",
              fieldType: "PAGE",
              content: [run, untouched],
            }
          : {
              type: "complexField",
              instruction: " PAGE ",
              fieldType: "PAGE",
              fieldCode: [],
              fieldResult: [run, untouched],
            }
      ) satisfies ParagraphContent;
      const source: Document = {
        package: {
          document: { content: [{ type: "paragraph", content: [field] }] },
        },
      };
      const doc = toProseDoc(source);
      const state = EditorState.create({ doc });
      let transaction: Transaction | undefined;
      const command =
        mode === "accept"
          ? acceptChange(0, doc.content.size)
          : rejectChange(0, doc.content.size);
      expect(
        command(state, (dispatched) => {
          transaction = dispatched;
        }),
      ).toBe(true);
      if (!transaction) throw new Error("Expected a revision transaction");
      const paragraph = fromProseDoc(transaction.doc, undefined, {
        stylesheetSource: { type: "package" },
      }).package.document.content.at(0);
      const resolved =
        paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
      if (
        resolved?.type !== "simpleField" &&
        resolved?.type !== "complexField"
      ) {
        throw new Error("Expected a field");
      }
      const result =
        resolved.type === "simpleField"
          ? resolved.content
          : resolved.fieldResult;

      expect(result.at(0)).toEqual({
        type: "run",
        formatting: expectedFormatting,
        content: [{ type: "text", text: "" }],
      });
      expect(result.at(1)).toEqual(untouched);
    },
  );

  test("individual revision IDs remain reachable across distinct empty result runs", () => {
    const source: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "simpleField",
                  instruction: " PAGE ",
                  fieldType: "PAGE",
                  content: [
                    {
                      type: "run",
                      formatting: { bold: true },
                      propertyChanges: [
                        {
                          type: "runPropertyChange",
                          info: {
                            id: 41,
                            author: "Reviewer",
                            date: "2026-09-26",
                          },
                          previousFormatting: { italic: true },
                          currentFormatting: { bold: true },
                        },
                      ],
                      content: [{ type: "text", text: "" }],
                    },
                    {
                      type: "run",
                      formatting: { underline: { style: "single" } },
                      propertyChanges: [
                        {
                          type: "runPropertyChange",
                          info: {
                            id: 42,
                            author: "Reviewer",
                            date: "2026-09-26",
                          },
                          previousFormatting: { smallCaps: true },
                          currentFormatting: { underline: { style: "single" } },
                        },
                      ],
                      content: [{ type: "text", text: "" }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const doc = toProseDoc(source);
    let state = EditorState.create({ doc });
    const resolve = (revisionId: number): void => {
      let transaction: Transaction | undefined;
      expect(
        rejectAIEditRevision(revisionId)(state, (dispatched) => {
          transaction = dispatched;
        }),
      ).toBe(true);
      if (!transaction) throw new Error("Expected a revision transaction");
      state = state.apply(transaction);
    };

    resolve(41);
    const intermediateParagraph = fromProseDoc(state.doc, undefined, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    const intermediateField =
      intermediateParagraph?.type === "paragraph"
        ? intermediateParagraph.content.at(0)
        : undefined;
    if (intermediateField?.type !== "simpleField")
      throw new Error("Expected simple field");
    expect(intermediateField.content.at(0)).toEqual({
      type: "run",
      formatting: { italic: true },
      content: [{ type: "text", text: "" }],
    });
    expect(intermediateField.content.at(1)).toMatchObject({
      propertyChanges: [{ info: { id: 42 } }],
    });

    resolve(42);
    const resolvedParagraph = fromProseDoc(state.doc, undefined, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    const resolvedField =
      resolvedParagraph?.type === "paragraph"
        ? resolvedParagraph.content.at(0)
        : undefined;
    if (resolvedField?.type !== "simpleField")
      throw new Error("Expected simple field");
    expect(resolvedField.content).toEqual([
      {
        type: "run",
        formatting: { italic: true },
        content: [{ type: "text", text: "" }],
      },
      {
        type: "run",
        formatting: { smallCaps: true },
        content: [{ type: "text", text: "" }],
      },
    ]);
    expect(rejectAIEditRevision(42)(state)).toBe(false);
  });

  test("formatting an empty field updates its first retained run and leaves later runs intact", () => {
    const untouched: Run = {
      type: "run",
      formatting: { italic: true },
      content: [{ type: "text", text: "" }],
    };
    const source: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "simpleField",
                  instruction: " PAGE ",
                  fieldType: "PAGE",
                  content: [
                    {
                      type: "run",
                      formatting: {},
                      content: [{ type: "text", text: "" }],
                    },
                    untouched,
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const doc = toProseDoc(source);
    const state = EditorState.create({
      doc,
      selection: NodeSelection.create(doc, 1),
    });
    let transaction: Transaction | undefined;
    expect(
      toggleBold(state, (dispatched) => {
        transaction = dispatched;
      }),
    ).toBe(true);
    if (!transaction) throw new Error("Expected a formatting transaction");
    const paragraph = fromProseDoc(transaction.doc, undefined, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    const field =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    if (field?.type !== "simpleField") throw new Error("Expected simple field");

    expect(field.content.at(0)).toMatchObject({ formatting: { bold: true } });
    expect(field.content.at(1)).toEqual(untouched);
  });

  test.each(["accept", "reject"] as const)(
    "%s all resolves property changes on every empty field result run",
    (mode) => {
      const first: Run = {
        type: "run",
        formatting: { bold: true },
        propertyChanges: [
          {
            type: "runPropertyChange",
            info: { id: 41, author: "Reviewer", date: "2026-09-26" },
            previousFormatting: { italic: true },
            currentFormatting: { bold: true },
          },
        ],
        content: [{ type: "text", text: "" }],
      };
      const second: Run = {
        type: "run",
        formatting: { underline: { style: "single" } },
        propertyChanges: [
          {
            type: "runPropertyChange",
            info: { id: 42, author: "Reviewer", date: "2026-09-26" },
            previousFormatting: { smallCaps: true },
            currentFormatting: { underline: { style: "single" } },
          },
        ],
        content: [{ type: "text", text: "" }],
      };
      const source: Document = {
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                content: [
                  {
                    type: "simpleField",
                    instruction: " PAGE ",
                    fieldType: "PAGE",
                    content: [first, second],
                  },
                ],
              },
            ],
          },
        },
      };
      const doc = toProseDoc(source);
      const untouchedParagraph = fromProseDoc(doc, undefined, {
        stylesheetSource: { type: "package" },
      }).package.document.content.at(0);
      const untouchedField =
        untouchedParagraph?.type === "paragraph"
          ? untouchedParagraph.content.at(0)
          : undefined;
      if (untouchedField?.type !== "simpleField")
        throw new Error("Expected simple field");
      expect(untouchedField.content).toEqual([first, second]);

      const state = EditorState.create({ doc });
      let transaction: Transaction | undefined;
      const command =
        mode === "accept"
          ? acceptChange(0, doc.content.size)
          : rejectChange(0, doc.content.size);
      expect(
        command(state, (dispatched) => {
          transaction = dispatched;
        }),
      ).toBe(true);
      if (!transaction) throw new Error("Expected a revision transaction");
      const paragraph = fromProseDoc(transaction.doc, undefined, {
        stylesheetSource: { type: "package" },
      }).package.document.content.at(0);
      const field =
        paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
      if (field?.type !== "simpleField")
        throw new Error("Expected simple field");

      expect(field.content).toEqual([
        {
          type: "run",
          formatting: mode === "accept" ? { bold: true } : { italic: true },
          content: [{ type: "text", text: "" }],
        },
        {
          type: "run",
          formatting:
            mode === "accept"
              ? { underline: { style: "single" } }
              : { smallCaps: true },
          content: [{ type: "text", text: "" }],
        },
      ]);

      const headless = resolveAllChangesInHeadlessState(
        EditorState.create({
          doc,
          plugins: pluginsForHeadlessRevisionResolution([]),
        }),
        mode,
      );
      const headlessParagraph = fromProseDoc(headless.doc, undefined, {
        stylesheetSource: { type: "package" },
      }).package.document.content.at(0);
      const headlessField =
        headlessParagraph?.type === "paragraph"
          ? headlessParagraph.content.at(0)
          : undefined;
      if (headlessField?.type !== "simpleField")
        throw new Error("Expected simple field");
      expect(headlessField.content).toEqual(field.content);

      let bulk = state.tr;
      const resolveAll =
        mode === "accept" ? acceptAllChanges() : rejectAllChanges();
      expect(
        resolveAll(state, (dispatched) => {
          bulk = dispatched;
        }),
      ).toBe(true);
      expect(bulk.doc.eq(headless.doc)).toBe(true);
      expect(bulk.steps).toHaveLength(1);
      const step = bulk.steps[0];
      if (!step) throw new Error("Expected a bulk resolution step");
      const replay = Step.fromJSON(schema, step.toJSON()).apply(doc);
      expect(replay.doc?.eq(bulk.doc)).toBe(true);
      const undo = Step.fromJSON(schema, step.invert(doc).toJSON()).apply(
        bulk.doc,
      );
      expect(undo.doc?.eq(doc)).toBe(true);
    },
  );

  test("rejecting a later empty run property change preserves the earlier run's formatting", () => {
    const source: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "complexField",
                  instruction: " PAGE ",
                  fieldType: "PAGE",
                  fieldCode: [],
                  fieldResult: [
                    {
                      type: "run",
                      formatting: { bold: true },
                      content: [{ type: "text", text: "" }],
                    },
                    {
                      type: "run",
                      formatting: { underline: { style: "single" } },
                      propertyChanges: [
                        {
                          type: "runPropertyChange",
                          info: {
                            id: 42,
                            author: "Reviewer",
                            date: "2026-09-26",
                          },
                          previousFormatting: { italic: true },
                          currentFormatting: { underline: { style: "single" } },
                        },
                      ],
                      content: [{ type: "text", text: "" }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const doc = toProseDoc(source);
    const state = EditorState.create({ doc });
    let transaction: Transaction | undefined;
    expect(
      rejectChange(0, doc.content.size)(state, (dispatched) => {
        transaction = dispatched;
      }),
    ).toBe(true);
    if (!transaction) throw new Error("Expected a revision transaction");
    const paragraph = fromProseDoc(transaction.doc, undefined, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    const field =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    if (field?.type !== "complexField")
      throw new Error("Expected complex field");

    expect(field.fieldResult).toEqual([
      {
        type: "run",
        formatting: { bold: true },
        content: [{ type: "text", text: "" }],
      },
      {
        type: "run",
        formatting: { italic: true },
        content: [{ type: "text", text: "" }],
      },
    ]);
  });

  test("does not invent a whitespace result for an empty complex field", () => {
    const paragraph = {
      type: "paragraph",
      content: [
        {
          type: "complexField",
          instruction: ' TOC \\o "1-3" ',
          fieldType: "TOC",
          fieldCode: [],
          fieldResult: [],
        },
      ],
    } as const satisfies Paragraph;
    const document: Document = {
      package: { document: { content: [paragraph] } },
    };

    const pmDoc = toProseDoc(document);
    expect(pmDoc.firstChild?.firstChild?.attrs["displayText"]).toBe("");

    expect(
      fromProseDoc(pmDoc, undefined, { stylesheetSource: { type: "package" } })
        .package.document.content,
    ).toEqual([paragraph]);
  });

  test("uses a leaf field when an empty hyperlink leaves no converted link content", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "simpleField",
                  instruction: " REF target ",
                  fieldType: "REF",
                  content: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "Target" }],
                    },
                    {
                      type: "hyperlink",
                      href: "https://example.test",
                      children: [],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const field = toProseDoc(document).firstChild?.firstChild;

    expect(field?.type.name).toBe("field");
    expect(field?.childCount).toBe(0);
    expect(field?.textContent).toBe("Target");
  });

  test("does not classify a bookmark end that precedes its start as an inline pair", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                { type: "bookmarkEnd", id: 29 },
                { type: "run", content: [{ type: "text", text: "Target" }] },
                { type: "bookmarkStart", id: 29, name: "reversed" },
              ],
            },
          ],
        },
      },
    };

    const paragraph = toProseDoc(document).firstChild;

    expect(paragraph?.childCount).toBe(1);
    expect(paragraph?.firstChild?.type.name).toBe("text");
    expect(
      paragraph ? expectParagraphAttrs(paragraph).bookmarks : undefined,
    ).toEqual([{ id: 29, name: "reversed" }]);
  });

  for (const reversed of [false, true])
    for (const structural of ["start", "end", "both"] as const)
      test(`projects each boundary of a bookmark once with its ${structural} between blocks${reversed ? ", the end first" : ""}`, () => {
        const start = {
          type: "bookmarkStart",
          id: 29,
          name: "Target",
        } as const;
        const end = { type: "bookmarkEnd", id: 29 } as const;
        const blocks = (["start", "end"] as const).map((type): BlockContent => {
          const boundary = type === "start" ? start : end;
          return structural === type || structural === "both"
            ? boundary
            : { type: "paragraph", content: [boundary] };
        });
        const content: BlockContent[] = [
          ...(reversed ? blocks.toReversed() : blocks),
          { type: "paragraph", content: [] },
        ];
        const projected = toProseDoc({ package: { document: { content } } });
        expect(validateProseMirrorDocument(projected).issues).toEqual([]);
        expect(
          fromProseDoc(projected, undefined, {
            stylesheetSource: { type: "package" },
          }).package.document.content.map((block) =>
            block.type === "paragraph" ? block.content : block,
          ),
        ).toEqual(
          content.map((block) =>
            block.type === "paragraph" ? block.content : block,
          ),
        );
      });

  test("round-trips a text-box anchor inside a structured field hyperlink", () => {
    const hyperlink = schema.mark("hyperlink", {
      href: "https://example.test/box",
      _docxHyperlinkIndex: 1,
    });
    const wrapper = schema.mark("inlineWrapper", {
      stack: [{ kind: "bidi", control: "override", direction: "rtl" }],
      _docxHyperlinkIndex: 1,
      _docxInsideHyperlinkStackStart: 0,
    });
    const structuredField = schema.node(
      "structuredField",
      {
        fieldType: "REF",
        instruction: " REF box-link \\h ",
        displayText: "Box",
        fieldKind: "simple",
      },
      [
        schema.text("Box", [hyperlink]),
        schema.node("textBoxAnchor", { anchorId: "field-box" }, null, [
          hyperlink,
          wrapper,
        ]),
      ],
    );
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [structuredField]),
      schema.node(
        "textBox",
        { _docxPlacement: "inlineWithPrevious", _docxAnchorId: "field-box" },
        [schema.node("paragraph", null, [schema.text("Inside")])],
      ),
    ]);
    const cloned = pmDoc.type.schema.nodeFromJSON(
      JSON.parse(JSON.stringify(pmDoc.toJSON())),
    );
    const roundTripped = fromProseDoc(cloned, undefined, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    const field = paragraph.content.at(0);
    if (field?.type !== "simpleField") {
      throw new Error("Expected simple field");
    }
    expect(field.content.every((content) => content.type === "hyperlink")).toBe(
      true,
    );
    expect(inlineContentOrder(field.content)).toEqual(["Box", "textBox"]);
    const anchorLink = field.content.at(1);
    if (anchorLink?.type !== "hyperlink") {
      throw new Error("Expected the text-box anchor hyperlink");
    }
    const nestedWrapper = anchorLink.children.at(0);
    if (nestedWrapper?.type !== "inlineWrapper") {
      throw new Error(
        "Expected the text-box anchor wrapper inside its hyperlink",
      );
    }
    expect(inlineContentOrder(nestedWrapper.content)).toEqual(["textBox"]);
  });

  test.each([
    {
      name: "ordinary-field child",
      nodeType: "field",
      fieldKind: "simple",
      message: "Ordinary fields cannot contain structured result children.",
    },
    {
      name: "plain structured simple-field child",
      nodeType: "structuredField",
      fieldKind: "simple",
      message:
        "Structured fields require run metadata, distinct run marks or inline structure.",
    },
    {
      name: "plain structured complex-field child",
      nodeType: "structuredField",
      fieldKind: "complex",
      message:
        "Structured fields require run metadata, distinct run marks or inline structure.",
    },
  ] as const)(
    "fails closed before saving a JSON-cloned $name",
    ({ nodeType, fieldKind, message }) => {
      const field = schema.nodes[nodeType]?.create(
        {
          fieldType: "REF",
          instruction: " REF target ",
          displayText: "Target",
          fieldKind,
        },
        schema.text("Target"),
      );
      if (!field) {
        throw new Error(`Missing ${nodeType} schema node`);
      }
      const pmDoc = schema.node("doc", null, [
        schema.node("paragraph", null, [field]),
      ]);
      const cloned = pmDoc.type.schema.nodeFromJSON(
        JSON.parse(JSON.stringify(pmDoc.toJSON())),
      );

      expect(() =>
        fromProseDoc(cloned, undefined, {
          stylesheetSource: { type: "package" },
        }),
      ).toThrow(message);
    },
  );

  test("writes a bookmark boundary without a partner as it stands", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("body"),
        schema.node("bookmarkBoundary", {
          type: "start",
          id: 99,
          name: "unpaired",
        }),
      ]),
    ]);

    const paragraph = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);

    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") return;
    expect(
      paragraph.content.filter(
        (item) => item.type === "bookmarkStart" || item.type === "bookmarkEnd",
      ),
    ).toEqual([{ type: "bookmarkStart", id: 99, name: "unpaired" }]);
  });

  test("round-trips table row structural revision markers through the editor model", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  structuralChange: {
                    type: "tableRowInsertion",
                    info: {
                      id: 71,
                      author: "Reviewer",
                      date: "2026-07-16T08:00:00.000Z",
                      utcDate: {
                        attribute: "alternate:dateUtc",
                        value: "2026-07-16T08:00:01.000Z",
                      },
                      initials: "RV",
                    },
                  },
                  cells: [
                    {
                      type: "tableCell",
                      content: [{ type: "paragraph", content: [] }],
                    },
                  ],
                },
                {
                  type: "tableRow",
                  structuralChange: {
                    type: "tableRowDeletion",
                    info: { id: 72, author: "Reviewer" },
                  },
                  cells: [
                    {
                      type: "tableCell",
                      content: [{ type: "paragraph", content: [] }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const sourcePmDoc = toProseDoc(document);
    const pmDoc = sourcePmDoc.type.schema.nodeFromJSON(sourcePmDoc.toJSON());
    expect(pmDoc.firstChild?.child(0).attrs["trIns"]).toEqual({
      revisionId: 71,
      author: "Reviewer",
      date: "2026-07-16T08:00:00.000Z",
      utcDate: "2026-07-16T08:00:01.000Z",
      initials: "RV",
    });
    expect(pmDoc.firstChild?.child(1).attrs["trDel"]).toEqual({
      revisionId: 72,
      author: "Reviewer",
      date: null,
    });

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const table = roundTripped.package.document.content.at(0);
    if (table?.type !== "table") {
      throw new Error("Expected table");
    }
    expect(table.rows.map(({ structuralChange }) => structuralChange)).toEqual([
      {
        type: "tableRowInsertion",
        info: {
          id: 71,
          author: "Reviewer",
          date: "2026-07-16T08:00:00.000Z",
          utcDate: {
            attribute: "w16du:dateUtc",
            value: "2026-07-16T08:00:01.000Z",
          },
          initials: "RV",
        },
      },
      {
        type: "tableRowDeletion",
        info: { id: 72, author: "Reviewer" },
      },
    ]);
  });

  test("round-trips table cell insertion and deletion markers through the editor model", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      structuralChange: {
                        type: "tableCellInsertion",
                        info: {
                          id: 81,
                          author: "Reviewer",
                          date: "2026-07-16T09:00:00.000Z",
                          utcDate: {
                            attribute: "alternate:dateUtc",
                            value: "2026-07-16T09:00:01.000Z",
                          },
                          initials: "RV",
                        },
                      },
                      content: [{ type: "paragraph", content: [] }],
                    },
                    {
                      type: "tableCell",
                      structuralChange: {
                        type: "tableCellDeletion",
                        info: { id: 82, author: "Reviewer" },
                      },
                      content: [{ type: "paragraph", content: [] }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const sourcePmDoc = toProseDoc(document);
    const pmDoc = sourcePmDoc.type.schema.nodeFromJSON(sourcePmDoc.toJSON());
    const row = pmDoc.firstChild?.firstChild;
    expect(row?.child(0).attrs["cellMarker"]).toEqual({
      kind: "ins",
      info: {
        revisionId: 81,
        author: "Reviewer",
        date: "2026-07-16T09:00:00.000Z",
        utcDate: "2026-07-16T09:00:01.000Z",
        initials: "RV",
      },
    });
    expect(row?.child(1).attrs["cellMarker"]).toEqual({
      kind: "del",
      info: {
        revisionId: 82,
        author: "Reviewer",
        date: null,
      },
    });

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const table = roundTripped.package.document.content.at(0);
    if (table?.type !== "table") {
      throw new Error("Expected table");
    }
    expect(
      table.rows.at(0)?.cells.map(({ structuralChange }) => structuralChange),
    ).toEqual([
      {
        type: "tableCellInsertion",
        info: {
          id: 81,
          author: "Reviewer",
          date: "2026-07-16T09:00:00.000Z",
          utcDate: {
            attribute: "w16du:dateUtc",
            value: "2026-07-16T09:00:01.000Z",
          },
          initials: "RV",
        },
      },
      {
        type: "tableCellDeletion",
        info: { id: 82, author: "Reviewer" },
      },
    ]);
  });

  test("round-trips vertical cell merge revision states through visible cells", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      structuralChange: {
                        type: "tableCellMerge",
                        info: { id: 83, author: "Reviewer" },
                        verticalMergeOriginal: "continue",
                      },
                      content: [{ type: "paragraph", content: [] }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    expect(
      pmDoc.firstChild?.firstChild?.firstChild?.attrs["cellMarker"],
    ).toEqual({
      kind: "merge",
      info: { revisionId: 83, author: "Reviewer", date: null },
      verticalMergeOriginal: "continue",
    });

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const table = roundTripped.package.document.content.at(0);
    if (table?.type !== "table") {
      throw new Error("Expected table");
    }
    expect(table.rows.at(0)?.cells.at(0)?.structuralChange).toEqual({
      type: "tableCellMerge",
      info: { id: 83, author: "Reviewer" },
      verticalMergeOriginal: "continue",
    });
  });

  test("preserves merge revisions on collapsed vertical continuation cells", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      formatting: { vMerge: "restart" },
                      content: [{ type: "paragraph", content: [] }],
                    },
                    {
                      type: "tableCell",
                      content: [{ type: "paragraph", content: [] }],
                    },
                  ],
                },
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      formatting: { vMerge: "continue" },
                      structuralChange: {
                        type: "tableCellMerge",
                        info: { id: 84, author: "Reviewer" },
                        verticalMerge: "continue",
                      },
                      content: [{ type: "paragraph", content: [] }],
                    },
                    {
                      type: "tableCell",
                      content: [{ type: "paragraph", content: [] }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const mergedCell = pmDoc.firstChild?.firstChild?.firstChild;
    expect(mergedCell?.attrs["rowspan"]).toBe(2);
    expect(mergedCell?.attrs["_docxVMergeContinuationCells"]).toHaveLength(1);

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const table = roundTripped.package.document.content.at(0);
    if (table?.type !== "table") {
      throw new Error("Expected table");
    }
    expect(table.rows.at(1)?.cells.at(0)?.structuralChange).toEqual({
      type: "tableCellMerge",
      info: { id: 84, author: "Reviewer" },
      verticalMerge: "continue",
    });
  });

  test("round-trips authored table-cell anchor scope through the editor model", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [
                    {
                      type: "drawing",
                      image: {
                        type: "image",
                        rId: fixtureRelationshipId("rId1"),
                        size: { width: 914_400, height: 914_400 },
                        wrap: { type: "square" },
                        anchor: { layoutInCell: true },
                      },
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const imageNode = pmDoc.firstChild?.firstChild;
    expect(imageNode?.attrs["anchor"]).toEqual({ layoutInCell: true });

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    const run = paragraph.content.at(0);
    if (run?.type !== "run") {
      throw new Error("Expected run");
    }
    const drawing = run.content.at(0);
    if (drawing?.type !== "drawing" || drawing.image?.type !== "image") {
      throw new Error("Expected image drawing");
    }
    expect(drawing.image.anchor).toEqual({ layoutInCell: true });
  });

  test("rejects malformed paragraph attrs at the conversion boundary", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: 12 }, [schema.text("invalid")]),
    ]);

    expect(() =>
      fromProseDoc(pmDoc, undefined, { stylesheetSource: { type: "package" } }),
    ).toThrow("paragraph.attrs.paraId");
  });

  test("rejects malformed table row revision attrs at the conversion boundary", () => {
    const invalidRevisionDoc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node(
          "tableRow",
          {
            trIns: {
              revisionId: "71",
              author: "Reviewer",
            },
          },
          [schema.node("tableCell", null, [schema.node("paragraph")])],
        ),
      ]),
    ]);

    const conflictingRevisionDoc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node(
          "tableRow",
          {
            trIns: {
              revisionId: 71,
              author: "Reviewer",
            },
            trDel: {
              revisionId: 72,
              author: "Reviewer",
            },
          },
          [schema.node("tableCell", null, [schema.node("paragraph")])],
        ),
      ]),
    ]);

    expect(() =>
      fromProseDoc(invalidRevisionDoc, undefined, {
        stylesheetSource: { type: "package" },
      }),
    ).toThrow("tableRow.attrs.trIns.revisionId");
    expect(() =>
      fromProseDoc(conflictingRevisionDoc, undefined, {
        stylesheetSource: { type: "package" },
      }),
    ).toThrow("Expected at most one structural revision marker.");
  });

  test("rejects malformed table cell revision attrs at the conversion boundary", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node(
            "tableCell",
            {
              cellMarker: {
                kind: "ins",
                info: {
                  revisionId: "81",
                  author: "Reviewer",
                },
              },
            },
            [schema.node("paragraph")],
          ),
        ]),
      ]),
    ]);

    expect(() =>
      fromProseDoc(pmDoc, undefined, { stylesheetSource: { type: "package" } }),
    ).toThrow("tableCell.attrs.cellMarker.info.revisionId");
  });

  test("rejects malformed hyperlink attrs at the conversion boundary", () => {
    const hyperlinkMark = schema.mark("hyperlink", { href: 123 });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("linked", [hyperlinkMark])]),
    ]);

    expect(() =>
      fromProseDoc(pmDoc, undefined, { stylesheetSource: { type: "package" } }),
    ).toThrow("hyperlink.attrs.href");
  });

  test("rejects malformed comment attrs at the conversion boundary", () => {
    const commentMark = schema.mark("comment", { commentId: "123" });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("commented", [commentMark])]),
    ]);

    expect(() =>
      fromProseDoc(pmDoc, undefined, { stylesheetSource: { type: "package" } }),
    ).toThrow("comment.attrs.commentId");
  });

  test("rejects malformed tracked-change attrs at the conversion boundary", () => {
    const insertionMark = schema.mark("insertion", {
      revisionId: "bad",
      author: "Reviewer",
    });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("inserted", [insertionMark]),
      ]),
    ]);

    expect(() =>
      fromProseDoc(pmDoc, undefined, { stylesheetSource: { type: "package" } }),
    ).toThrow("insertion.attrs.revisionId");
  });

  test("rejects malformed field and math attrs at the conversion boundary", () => {
    const fieldDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("field", {
          fieldType: "NOT_A_FIELD",
          instruction: " PAGE ",
          displayText: "1",
          fieldKind: "simple",
        }),
      ]),
    ]);
    const mathDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("math", {
          display: "inline",
          ommlXml: 42,
          plainText: "x",
        }),
      ]),
    ]);

    expect(() =>
      fromProseDoc(fieldDoc, undefined, {
        stylesheetSource: { type: "package" },
      }),
    ).toThrow("field.attrs.fieldType");
    expect(() =>
      fromProseDoc(mathDoc, undefined, {
        stylesheetSource: { type: "package" },
      }),
    ).toThrow("math.attrs.ommlXml");
  });

  test("keeps a result-less PAGE field result-less", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("field", {
          fieldType: "PAGE",
          instruction: " PAGE ",
          displayText: "",
          fieldKind: "simple",
        }),
      ]),
    ]);
    const fieldResultText = (blocks: BlockContent[]): string[] => {
      const paragraph = blocks.at(0);
      const field =
        paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
      if (field?.type !== "simpleField") {
        throw new Error("expected a simple field");
      }
      return field.content.flatMap((content) =>
        content.type === "run"
          ? content.content.flatMap((runContent) =>
              runContent.type === "text" ? [runContent.text] : [],
            )
          : [],
      );
    };

    // A page number is computed at layout, so writing one into the saved
    // result states a page the author's document never stated.
    expect(fieldResultText(proseDocToBlocks(pmDoc))).toEqual([]);
  });

  test("rejects malformed SDT attrs at the conversion boundary", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node(
          "sdt",
          {
            sdtType: "dropdown",
            listItems: JSON.stringify([{ displayText: 7, value: "x" }]),
          },
          [schema.text("Choice")],
        ),
      ]),
    ]);

    expect(() =>
      fromProseDoc(pmDoc, undefined, { stylesheetSource: { type: "package" } }),
    ).toThrow("sdt.attrs.listItems[0].displayText");
  });

  test("surfaces the same strict list-items failure for block and inline SDTs", () => {
    const listItems = "not-json";
    const inlineDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("sdt", { sdtType: "dropdown", listItems }, [
          schema.text("Choice"),
        ]),
      ]),
    ]);
    const blockDoc = schema.node("doc", null, [
      schema.node("blockSdt", { sdtType: "dropdown", listItems }, [
        schema.node("paragraph", null, [schema.text("Choice")]),
      ]),
    ]);

    expect(() =>
      fromProseDoc(inlineDoc, undefined, {
        stylesheetSource: { type: "package" },
      }),
    ).toThrow("Expected valid JSON");
    expect(() =>
      fromProseDoc(blockDoc, undefined, {
        stylesheetSource: { type: "package" },
      }),
    ).toThrow("Expected valid JSON");
  });

  test("keeps tracked run changes inside inline content controls", () => {
    const insertion = schema.mark("insertion", {
      revisionId: 11,
      author: "Reviewer",
      date: "2026-07-14T08:00:00Z",
      moveKind: null,
    });
    const deletion = schema.mark("deletion", {
      revisionId: 12,
      author: "Reviewer",
      date: null,
      moveKind: null,
    });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("sdt", { sdtType: "richText", tag: "reviewed-control" }, [
          schema.text("added", [insertion]),
          schema.text("removed", [deletion]),
        ]),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = document.package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    const sdt = paragraph.content.at(0);
    expect(sdt?.type).toBe("inlineSdt");
    if (sdt?.type !== "inlineSdt") {
      return;
    }
    expect(sdt.content.map((content) => content.type)).toEqual([
      "insertion",
      "deletion",
    ]);
    expect(sdt.content.at(0)).toMatchObject({
      type: "insertion",
      info: { id: 11, author: "Reviewer", date: "2026-07-14T08:00:00Z" },
    });
    expect(sdt.content.at(1)).toMatchObject({
      type: "deletion",
      info: { id: 12, author: "Reviewer" },
    });
  });

  test("round-trips paragraph automatic-hyphenation suppression through ProseMirror", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { suppressAutoHyphens: true },
              content: [
                {
                  type: "run",
                  content: [
                    { type: "text", text: "Keep this paragraph unhyphenated" },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const attrs = expectParagraphAttrs(pmDoc.child(0));
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(attrs.suppressAutoHyphens).toBe(true);
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.formatting?.suppressAutoHyphens).toBe(true);
  });

  test("round-trips an explicit document-grid opt-out through ProseMirror", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { snapToGrid: false },
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "Independent line" }],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const attrs = expectParagraphAttrs(pmDoc.child(0));
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(attrs.snapToGrid).toBe(false);
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.formatting?.snapToGrid).toBe(false);
  });

  test("round-trips unedited inherited auto spacing without inlining the style value", () => {
    const document: Document = {
      package: {
        styles: {
          styles: [
            {
              styleId: "Normal",
              type: "paragraph",
              default: true,
              pPr: { spaceBefore: 200 },
            },
          ],
        },
        document: {
          content: [
            {
              type: "paragraph",
              formatting: {
                styleId: "Normal",
                beforeAutospacing: true,
              },
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "Auto spaced" }],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document, { styles: document.package.styles });
    const attrs = expectParagraphAttrs(pmDoc.child(0));
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(attrs.spaceBefore).toBe(200);
    expect(attrs._autospacingBase).toEqual({ before: 200 });
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.formatting?.beforeAutospacing).toBe(true);
    expect(block.formatting?.spaceBefore).toBeUndefined();
    expect(
      (block.formatting as Record<string, unknown>)["_autospacingBase"],
    ).toBeUndefined();
  });

  test.each([
    {
      label: "neither value nor rule",
      direct: undefined,
      provenance: undefined,
    },
    { label: "value only", direct: { lineSpacing: 240 }, provenance: "value" },
    {
      label: "rule only",
      direct: { lineSpacingRule: "auto" },
      provenance: "rule",
    },
    {
      label: "both value and rule",
      direct: { lineSpacing: 240, lineSpacingRule: "auto" },
      provenance: "both",
    },
  ] as const)(
    "round-trips independent line-spacing provenance: $label",
    ({ direct, provenance }) => {
      const document: Document = {
        package: {
          styles: {
            styles: [
              {
                styleId: "Normal",
                type: "paragraph",
                default: true,
                pPr: { lineSpacing: 276, lineSpacingRule: "exact" },
              },
            ],
          },
          document: {
            content: [
              {
                type: "paragraph",
                formatting: { styleId: "Normal", ...direct },
                content: [
                  {
                    type: "run",
                    content: [
                      { type: "text", text: "Independent line spacing" },
                    ],
                  },
                ],
              },
            ],
          },
        },
      };

      const pmDoc = toProseDoc(document, { styles: document.package.styles });
      const attrs = expectParagraphAttrs(pmDoc.child(0));
      const roundTripped = fromProseDoc(pmDoc, document, {
        stylesheetSource: { type: "package" },
      });
      const block = roundTripped.package.document.content.at(0);

      expect(attrs.lineSpacing).toBe(direct?.lineSpacing ?? 276);
      expect(attrs.lineSpacingRule).toBe(direct?.lineSpacingRule ?? "exact");
      expect(attrs.lineSpacingExplicit).toBe(provenance);
      expect(directParagraphSpacing(attrs)).toEqual(direct);
      expect(block?.type).toBe("paragraph");
      if (block?.type !== "paragraph") {
        return;
      }
      expect(block.formatting?.styleId).toBe("Normal");
      expect(block.formatting?.lineSpacing).toBe(direct?.lineSpacing);
      expect(block.formatting?.lineSpacingRule).toBe(direct?.lineSpacingRule);
    },
  );

  test("disambiguates the legacy line-spacing marker from imported direct formatting", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          styleId: "Normal",
          lineSpacing: 240,
          lineSpacingRule: "exact",
          lineSpacingExplicit: true,
          _originalFormatting: { styleId: "Normal", lineSpacing: 240 },
        },
        [schema.text("Legacy provenance")],
      ),
    ]);

    expect(
      directParagraphSpacing(expectParagraphAttrs(pmDoc.child(0))),
    ).toEqual({
      lineSpacing: 240,
    });
    const paragraph = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "supplied", styles: { styles: [] } },
    }).package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type === "paragraph") {
      expect(paragraph.formatting).toEqual({
        styleId: "Normal",
        lineSpacing: 240,
      });
    }
  });

  test("reconstructs a rule-only direct spacing value without imported formatting", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          lineSpacing: 276,
          lineSpacingRule: "exact",
          lineSpacingExplicit: "rule",
        },
        [schema.text("Rule provenance")],
      ),
    ]);

    const paragraph = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type === "paragraph") {
      expect(paragraph.formatting).toEqual({ lineSpacingRule: "exact" });
    }
  });

  test("saves edited inherited auto spacing as direct spacing with auto disabled", () => {
    const document: Document = {
      package: {
        styles: {
          styles: [
            {
              styleId: "Normal",
              type: "paragraph",
              default: true,
              pPr: { spaceBefore: 200 },
            },
          ],
        },
        document: {
          content: [
            {
              type: "paragraph",
              formatting: {
                styleId: "Normal",
                beforeAutospacing: true,
              },
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "Edited spacing" }],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document, { styles: document.package.styles });
    const paragraph = pmDoc.child(0);
    const editedParagraph = schema.node(
      "paragraph",
      { ...paragraph.attrs, spaceBefore: 240 },
      paragraph.content,
    );
    const editedPmDoc = schema.node("doc", null, [editedParagraph]);
    expect(
      directParagraphSpacing(expectParagraphAttrs(editedParagraph)),
    ).toEqual({
      spaceBefore: 240,
      beforeAutospacing: false,
    });
    const roundTripped = fromProseDoc(editedPmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.formatting?.beforeAutospacing).toBe(false);
    expect(block.formatting?.spaceBefore).toBe(240);
  });

  test("round-trips style-sourced auto spacing without inlining the style value", () => {
    const document: Document = {
      package: {
        styles: {
          styles: [
            {
              styleId: "AutoSpacing",
              type: "paragraph",
              pPr: { beforeAutospacing: true, spaceBefore: 200 },
            },
          ],
        },
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { styleId: "AutoSpacing" },
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "Style auto spaced" }],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document, { styles: document.package.styles });
    const attrs = expectParagraphAttrs(pmDoc.child(0));
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(attrs.spaceBefore).toBe(200);
    expect(attrs._autospacingBase).toEqual({ before: 200 });
    expect(attrs._originalFormatting?.beforeAutospacing).toBeUndefined();
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.formatting?.styleId).toBe("AutoSpacing");
    expect(block.formatting?.beforeAutospacing).toBeUndefined();
    expect(block.formatting?.spaceBefore).toBeUndefined();
  });

  test("saves edited style-sourced auto spacing as direct spacing with auto disabled", () => {
    const document: Document = {
      package: {
        styles: {
          styles: [
            {
              styleId: "AutoSpacing",
              type: "paragraph",
              pPr: { beforeAutospacing: true, spaceBefore: 200 },
            },
          ],
        },
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { styleId: "AutoSpacing" },
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "Edited style auto" }],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document, { styles: document.package.styles });
    const paragraph = pmDoc.child(0);
    const editedParagraph = schema.node(
      "paragraph",
      { ...paragraph.attrs, spaceBefore: 240 },
      paragraph.content,
    );
    const editedPmDoc = schema.node("doc", null, [editedParagraph]);
    const roundTripped = fromProseDoc(editedPmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.formatting?.styleId).toBe("AutoSpacing");
    expect(block.formatting?.beforeAutospacing).toBe(false);
    expect(block.formatting?.spaceBefore).toBe(240);
  });

  test("saves edited docDefaults auto spacing with auto disabled", () => {
    const document: Document = {
      package: {
        styles: {
          docDefaults: {
            pPr: { beforeAutospacing: true, spaceBefore: 200 },
          },
        },
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "Edited default auto" }],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document, { styles: document.package.styles });
    const paragraph = pmDoc.child(0);
    const editedParagraph = schema.node(
      "paragraph",
      { ...paragraph.attrs, spaceBefore: 240 },
      paragraph.content,
    );
    const editedPmDoc = schema.node("doc", null, [editedParagraph]);
    expect(
      directParagraphSpacing(expectParagraphAttrs(editedParagraph)),
    ).toEqual({
      spaceBefore: 240,
      beforeAutospacing: false,
    });
    const roundTripped = fromProseDoc(editedPmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.formatting?.beforeAutospacing).toBe(false);
    expect(block.formatting?.spaceBefore).toBe(240);
  });

  test("preserves direct auto spacing with no numeric spacing on a no-op save", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { beforeAutospacing: true },
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "No numeric spacing" }],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const attrs = expectParagraphAttrs(pmDoc.child(0));
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(typeof Reflect.get(attrs, "spaceBefore")).not.toBe("number");
    expect(attrs._autospacingBase).toEqual({ before: null });
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.formatting?.beforeAutospacing).toBe(true);
    expect(block.formatting?.spaceBefore).toBeUndefined();
  });

  test.each([
    { attr: "spaceBefore", formatting: { spaceBefore: 200 }, side: "before" },
    { attr: "spaceAfter", formatting: { spaceAfter: 200 }, side: "after" },
  ] as const)(
    "does not restore cleared direct numeric $side spacing from imported provenance",
    ({ attr, formatting }) => {
      const document: Document = {
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                formatting,
                content: [
                  {
                    type: "run",
                    content: [{ type: "text", text: "Clear spacing" }],
                  },
                ],
              },
            ],
          },
        },
      };

      const pmDoc = toProseDoc(document);
      const paragraph = pmDoc.child(0);
      const cleared = paragraph.type.create(
        { ...paragraph.attrs, [attr]: null },
        paragraph.content,
      );
      const clearedPmDoc = schema.node("doc", null, [cleared]);

      expect(
        directParagraphSpacing(expectParagraphAttrs(cleared)),
      ).toBeUndefined();
      const clearedDocument = fromProseDoc(clearedPmDoc, document, {
        stylesheetSource: { type: "package" },
      });
      const block = clearedDocument.package.document.content.at(0);
      expect(block?.type).toBe("paragraph");
      if (block?.type !== "paragraph") {
        return;
      }
      expect(block.formatting?.[attr]).toBeUndefined();
      expect(
        directParagraphSpacing(
          expectParagraphAttrs(toProseDoc(clearedDocument).child(0)),
        ),
      ).toBeUndefined();
    },
  );

  test("saves a style reset from direct auto spacing with auto disabled", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { beforeAutospacing: true },
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "Reset spacing" }],
                },
              ],
            },
          ],
        },
      },
    };

    document.package.styles = {
      styles: [{ type: "paragraph", styleId: "Normal", name: "Normal" }],
    };
    const pmDoc = toProseDoc(document);
    const paragraph = pmDoc.child(0);
    const resetParagraph = schema.node(
      "paragraph",
      {
        ...paragraph.attrs,
        styleId: "Normal",
        spaceBefore: null,
        _autospacingBase: null,
      },
      paragraph.content,
    );
    const resetPmDoc = schema.node("doc", null, [resetParagraph]);
    const roundTripped = fromProseDoc(resetPmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.formatting?.styleId).toBe("Normal");
    expect(block.formatting?.beforeAutospacing).toBe(false);
    expect(block.formatting?.spaceBefore).toBeUndefined();
  });

  test("round-trips explicit baseline footnote references", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  formatting: { vertAlign: "baseline" },
                  content: [{ type: "footnoteRef", id: 1 }],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const textNode = pmDoc.child(0).child(0);
    const footnoteMark = textNode.marks.find(
      (mark) => mark.type.name === "footnoteRef",
    );
    expect(footnoteMark?.attrs["vertAlign"]).toBe("baseline");

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    const run = block.content.at(0);
    expect(run?.type).toBe("run");
    if (run?.type !== "run") {
      return;
    }
    expect(run.formatting?.vertAlign).toBe("baseline");
  });

  test("exports subscript overrides on superscript note references", () => {
    const footnoteRef = schema.mark("footnoteRef", {
      occurrenceId: "fixture-note",
      id: "1",
      noteType: "footnote",
      vertAlign: "superscript",
    });
    const subscript = schema.mark("subscript");
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("1", [footnoteRef, subscript]),
      ]),
    ]);

    const roundTripped = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    const run = block.content.at(0);
    expect(run?.type).toBe("run");
    if (run?.type !== "run") {
      return;
    }
    expect(run.content).toEqual([{ type: "footnoteRef", id: 1 }]);
    expect(run.formatting?.vertAlign).toBe("subscript");
  });

  test("keeps a deleted footnote reference inside the tracked-change wrapper", () => {
    const footnoteRef = schema.mark("footnoteRef", {
      occurrenceId: "fixture-note",
      id: "7",
      noteType: "footnote",
      vertAlign: "superscript",
    });
    const deletion = schema.mark("deletion", {
      revisionId: 42,
      author: "Reviewer",
      date: null,
    });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("7", [footnoteRef, deletion]),
      ]),
    ]);

    const roundTripped = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    const trackedChange = block.content.at(0);
    expect(trackedChange?.type).toBe("deletion");
    if (trackedChange?.type !== "deletion") {
      return;
    }
    expect(trackedChange.content.at(0)?.content).toEqual([
      { type: "footnoteRef", id: 7 },
    ]);
  });

  test.each([
    {
      noteType: "footnote",
      contentType: "footnoteRef",
      styleId: "FootnoteReference",
    },
    {
      noteType: "endnote",
      contentType: "endnoteRef",
      styleId: "EndnoteReference",
    },
  ] as const)(
    "preserves the $noteType reference style through DOCX save and reopen",
    async ({ contentType, styleId }) => {
      const document: Document = {
        package: {
          styles: {
            styles: [
              {
                styleId,
                type: "character",
                rPr: { vertAlign: "superscript" },
              },
            ],
          },
          document: {
            content: [
              {
                type: "paragraph",
                content: [
                  {
                    type: "run",
                    formatting: { styleId },
                    content: [{ type: contentType, id: 1 }],
                  },
                ],
              },
            ],
          },
          ...(contentType === "footnoteRef"
            ? {
                footnotes: [
                  {
                    type: "footnote" as const,
                    id: 1,
                    content: [{ type: "paragraph" as const, content: [] }],
                  },
                ],
              }
            : {
                endnotes: [
                  {
                    type: "endnote" as const,
                    id: 1,
                    content: [{ type: "paragraph" as const, content: [] }],
                  },
                ],
              }),
        },
      };

      const saved = fromProseDoc(
        toProseDoc(document, { styles: document.package.styles }),
        document,
        { stylesheetSource: { type: "package" } },
      );
      const reopened = await parseDocx(await createDocx(saved), {
        detectVariables: false,
        preloadFonts: false,
      });
      const paragraph = reopened.package.document.content.at(0);
      const run =
        paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;

      expect(run?.type).toBe("run");
      expect(run?.type === "run" ? run.formatting : undefined).toEqual({
        styleId,
      });
      expect(run?.type === "run" ? run.content : undefined).toEqual([
        { type: contentType, id: 1 },
      ]);
    },
  );

  test.each(
    ["tab", "break", "symbol"].flatMap((atom) =>
      ["plain", "hyperlink", "tracked"].map((container) => ({
        atom,
        container,
      })),
    ),
  )(
    "does not materialize inherited formatting on a $container $atom atom",
    async ({ atom, container }) => {
      let runContent: Run["content"][number];
      if (atom === "tab") {
        runContent = { type: "tab" };
      } else if (atom === "break") {
        runContent = { type: "break", breakType: "textWrapping" };
      } else {
        runContent = { type: "symbol", font: "Wingdings", char: "F06F" };
      }
      const run: Run = { type: "run", content: [runContent] };
      let paragraphContent: ParagraphContent;
      if (container === "plain") {
        paragraphContent = run;
      } else if (container === "hyperlink") {
        paragraphContent = {
          type: "hyperlink",
          href: "https://example.com",
          children: [run],
        };
      } else {
        paragraphContent = {
          type: "insertion",
          info: { id: 7, author: "Reviewer" },
          content: [run],
        };
      }
      const document: Document = {
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                formatting: {
                  runProperties: {
                    fontFamily: { ascii: "Aptos", hAnsi: "Aptos" },
                    fontSize: 22,
                    language: { val: "en-US" },
                  },
                },
                content: [paragraphContent],
              },
            ],
          },
        },
      };

      const saved = fromProseDoc(toProseDoc(document), document, {
        stylesheetSource: { type: "package" },
      });
      const reopened = await parseDocx(await createDocx(saved), {
        detectVariables: false,
        preloadFonts: false,
      });
      const paragraph = reopened.package.document.content.at(0);
      if (paragraph?.type !== "paragraph") {
        throw new Error("Expected a paragraph");
      }
      const content = paragraph.content.at(0);
      let savedRun: Run | undefined;
      if (content?.type === "run") {
        savedRun = content;
      } else if (content?.type === "hyperlink") {
        savedRun = content.children.find((child) => child.type === "run");
      } else if (content?.type === "insertion") {
        savedRun = content.content.find((child) => child.type === "run");
      }

      expect(savedRun?.type).toBe("run");
      expect(
        savedRun?.type === "run" ? savedRun.formatting : undefined,
      ).toBeUndefined();
    },
  );

  test.each([
    { name: "tab", content: { type: "tab" } },
    {
      name: "hard break",
      content: { type: "break", breakType: "textWrapping" },
    },
  ] as const)(
    "preserves direct formatting on a $name through editor and package cycles",
    async ({ content }) => {
      const document: Document = {
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                content: [
                  {
                    type: "run",
                    formatting: { underline: { style: "single" } },
                    content: [content],
                  },
                ],
              },
            ],
          },
        },
      };
      const imported = toProseDoc(document);
      const atom = imported.firstChild?.firstChild;

      expect(atom?.marks.some(({ type }) => type.name === "underline")).toBe(
        true,
      );

      const cloned = schema.nodeFromJSON(imported.toJSON());
      const first = await parseDocx(
        await createDocx(
          fromProseDoc(cloned, document, {
            stylesheetSource: { type: "package" },
          }),
        ),
        {
          detectVariables: false,
          preloadFonts: false,
        },
      );
      const second = await parseDocx(
        await createDocx(
          fromProseDoc(toProseDoc(first), first, {
            stylesheetSource: { type: "package" },
          }),
        ),
        {
          detectVariables: false,
          preloadFonts: false,
        },
      );

      for (const reopened of [first, second]) {
        const paragraph = reopened.package.document.content.at(0);
        const run =
          paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
        expect(
          run?.type === "run" ? run.formatting?.underline : undefined,
        ).toEqual({
          style: "single",
        });
      }
    },
  );

  test.each([
    { name: "tab", content: { type: "tab" } },
    {
      name: "hard break",
      content: { type: "break", breakType: "textWrapping" },
    },
  ] as const)(
    "a raw mark removal updates formatting on a $name",
    async ({ content }) => {
      const document: Document = {
        package: {
          document: {
            content: [
              {
                type: "paragraph",
                content: [
                  {
                    type: "run",
                    formatting: { underline: { style: "single" } },
                    content: [content],
                  },
                ],
              },
            ],
          },
        },
      };
      const state = EditorState.create({ doc: toProseDoc(document) });
      const underline = schema.marks["underline"];
      if (!underline) {
        throw new Error("Expected underline mark type");
      }
      const withoutUnderline = state.apply(
        state.tr.removeMark(1, 2, underline),
      ).doc;
      const reopened = await parseDocx(
        await createDocx(
          fromProseDoc(withoutUnderline, document, {
            stylesheetSource: { type: "package" },
          }),
        ),
        {
          detectVariables: false,
          preloadFonts: false,
        },
      );
      const paragraph = reopened.package.document.content.at(0);
      const run =
        paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;

      expect(run?.type === "run" ? run.formatting : undefined).toBeUndefined();
    },
  );

  test("preserves hyperlink ownership and direct formatting on a hard break", async () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "hyperlink",
                  href: "https://example.com/terms",
                  children: [
                    {
                      type: "run",
                      formatting: { underline: { style: "single" } },
                      content: [{ type: "break", breakType: "textWrapping" }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const imported = toProseDoc(document);
    const hardBreak = imported.firstChild?.firstChild;

    expect(hardBreak?.marks.map(({ type }) => type.name)).toContainAllValues([
      "hyperlink",
      "underline",
    ]);

    const reopened = await parseDocx(
      await createDocx(
        fromProseDoc(schema.nodeFromJSON(imported.toJSON()), document, {
          stylesheetSource: { type: "package" },
        }),
      ),
      { detectVariables: false, preloadFonts: false },
    );
    const paragraph = reopened.package.document.content.at(0);
    const hyperlink =
      paragraph?.type === "paragraph" ? paragraph.content.at(0) : undefined;
    const run =
      hyperlink?.type === "hyperlink" ? hyperlink.children.at(0) : undefined;

    expect(hyperlink?.type === "hyperlink" ? hyperlink.href : undefined).toBe(
      "https://example.com/terms",
    );
    expect(run?.type === "run" ? run.formatting?.underline : undefined).toEqual(
      {
        style: "single",
      },
    );
  });

  test("round-trips tracked-change image atoms", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "deletion",
                  info: {
                    id: 7,
                    author: "Reviewer",
                    date: "2022-02-07T10:00:00Z",
                  },
                  content: [
                    {
                      type: "run",
                      content: [
                        {
                          type: "drawing",
                          image: {
                            type: "image",
                            rId: fixtureRelationshipId("rIdImage"),
                            src: "data:image/png;base64,AA==",
                            size: { width: 914_400, height: 457_200 },
                            wrap: { type: "inFront" },
                          },
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const image = firstDescendant(pmDoc, "image");
    expect(image?.marks.some((mark) => mark.type.name === "deletion")).toBe(
      true,
    );

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);
    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    const deletion = paragraph.content.at(0);
    expect(deletion?.type).toBe("deletion");
    if (deletion?.type !== "deletion") {
      return;
    }
    expect(deletion.info).toEqual({
      id: 7,
      author: "Reviewer",
      date: "2022-02-07T10:00:00Z",
    });
    const run = deletion.content.at(0);
    expect(run?.type).toBe("run");
    if (run?.type !== "run") {
      return;
    }
    expect(run.content.at(0)?.type).toBe("drawing");
  });

  test.each(["insertion", "deletion", "moveFrom", "moveTo"] as const)(
    "preserves a bookmarked hyperlink as one %s wrapper",
    (type) => {
      const info = {
        id: 91,
        author: "Reviewer",
        date: "2026-08-29T10:15:00Z",
        initials: "RV",
      } satisfies TrackedChangeInfo;
      const hyperlink = {
        type: "hyperlink",
        href: "https://example.com/terms",
        rId: "rId91",
        tooltip: "Defined term",
        children: [
          {
            type: "bookmarkStart",
            id: 91,
            name: "defined-term",
            colFirst: 2,
            colLast: 4,
          },
          { type: "run", content: [{ type: "text", text: "Agreement" }] },
          { type: "bookmarkEnd", id: 91 },
        ],
      } satisfies TrackedRunChange["content"][number];
      const trackedChange = trackedRunWrapper(type, info, hyperlink);
      const document: Document = {
        package: {
          document: {
            content: [{ type: "paragraph", content: [trackedChange] }],
          },
        },
      };

      const pmDoc = toProseDoc(document);
      const boundaries: PMNode[] = [];
      pmDoc.descendants((node) => {
        if (node.type.name === "bookmarkBoundary") {
          boundaries.push(node);
        }
      });
      expect(boundaries).toHaveLength(2);
      expect(
        boundaries.every((node) =>
          node.marks.some(
            (mark) =>
              mark.type.name ===
              (type === "deletion" || type === "moveFrom"
                ? "deletion"
                : "insertion"),
          ),
        ),
      ).toBe(true);

      const roundTripped = fromProseDoc(pmDoc, document, {
        stylesheetSource: { type: "package" },
      });
      const paragraph = roundTripped.package.document.content.at(0);
      if (paragraph?.type !== "paragraph") {
        throw new Error("Expected round-tripped paragraph");
      }
      expect(paragraph.content).toEqual([trackedChange]);
    },
  );

  test.each(["insertion", "deletion", "moveFrom", "moveTo"] as const)(
    "preserves direct bookmark boundaries inside one %s wrapper",
    (type) => {
      const info = {
        id: 92,
        author: "Reviewer",
        date: "2026-08-29T10:15:00Z",
      } satisfies TrackedChangeInfo;
      const trackedChange: TrackedRunChange = {
        type,
        info,
        content: [
          { type: "bookmarkStart", id: 92, name: "defined-term" },
          { type: "run", content: [{ type: "text", text: "Agreement" }] },
          { type: "bookmarkEnd", id: 92 },
        ],
      };
      const document: Document = {
        package: {
          document: {
            content: [{ type: "paragraph", content: [trackedChange] }],
          },
        },
      };

      const roundTripped = fromProseDoc(toProseDoc(document), document, {
        stylesheetSource: { type: "package" },
      });
      const paragraph = roundTripped.package.document.content.at(0);
      if (paragraph?.type !== "paragraph") {
        throw new Error("Expected round-tripped paragraph");
      }
      expect(paragraph.content).toEqual([trackedChange]);
    },
  );

  test("preserves drawing content in vMerge continuation cells", () => {
    const rawXml = "<w:drawing><wp:anchor/></w:drawing>";
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  cells: [
                    {
                      type: "tableCell",
                      formatting: { vMerge: "restart" },
                      content: [{ type: "paragraph", content: [] }],
                    },
                  ],
                },
                {
                  cells: [
                    {
                      type: "tableCell",
                      formatting: { vMerge: "continue" },
                      content: [
                        {
                          type: "paragraph",
                          content: [
                            {
                              type: "run",
                              content: [
                                {
                                  type: "drawing",
                                  rawXml,
                                  image: {
                                    type: "image",
                                    src: "",
                                    size: {
                                      width: 12_191,
                                      height: 9_177_528,
                                    },
                                    wrap: { type: "behind" },
                                  },
                                },
                              ],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    expect(countDescendants(pmDoc, "image")).toBe(1);

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const table = roundTripped.package.document.content.at(0);
    expect(table?.type).toBe("table");
    if (table?.type !== "table") {
      return;
    }
    const restartCell = table.rows.at(0)?.cells.at(0);
    const continuationCell = table.rows.at(1)?.cells.at(0);
    expect(restartCell?.formatting?.vMerge).toBe("restart");
    expect(continuationCell?.formatting?.vMerge).toBe("continue");
    const continuationParagraph = continuationCell?.content.at(0);
    expect(continuationParagraph?.type).toBe("paragraph");
    if (continuationParagraph?.type !== "paragraph") {
      return;
    }
    const run = continuationParagraph.content.at(0);
    expect(run?.type).toBe("run");
    if (run?.type !== "run") {
      return;
    }
    const drawing = run.content.at(0);
    expect(drawing?.type).toBe("drawing");
    if (drawing?.type !== "drawing") {
      return;
    }
    expect(drawing.rawXml).toBe(rawXml);
  });

  test("rejects malformed shape and text box attrs at the conversion boundary", () => {
    const shapeDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.node("shape", { width: "wide" })]),
    ]);
    const textBoxDoc = schema.node("doc", null, [
      schema.node("textBox", { width: "wide" }, [
        schema.node("paragraph", null, [schema.text("Inside")]),
      ]),
    ]);
    const textBoxContentStateDoc = schema.node("doc", null, [
      schema.node(
        "textBox",
        { _docxTextBodyContentState: { type: "unknown" } },
        [schema.node("paragraph", null, [schema.text("Inside")])],
      ),
    ]);

    expect(() =>
      fromProseDoc(shapeDoc, undefined, {
        stylesheetSource: { type: "package" },
      }),
    ).toThrow("shape.attrs.width");
    expect(() =>
      fromProseDoc(textBoxDoc, undefined, {
        stylesheetSource: { type: "package" },
      }),
    ).toThrow("textBox.attrs.width");
    expect(() =>
      fromProseDoc(textBoxContentStateDoc, undefined, {
        stylesheetSource: { type: "package" },
      }),
    ).toThrow("textBox.attrs._docxTextBodyContentState.type");
  });

  test("accepts table header cell attrs at the table-cell boundary", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableHeader", null, [
            schema.node("paragraph", null, [schema.text("Header")]),
          ]),
        ]),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const table = document.package.document.content[0];

    expect(table?.type).toBe("table");
    if (table?.type !== "table") {
      return;
    }
    expect(table.rows[0]?.cells[0]?.content[0]?.type).toBe("paragraph");
  });

  test("coalesces page break blocks into the following paragraph for DOCX output", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Before")]),
      schema.node("pageBreak"),
      schema.node("paragraph", null, [schema.text("After")]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const firstBlock = document.package.document.content.at(0);
    const secondBlock = document.package.document.content.at(1);

    expect(document.package.document.content).toHaveLength(2);
    expect(firstBlock?.type).toBe("paragraph");
    expect(secondBlock?.type).toBe("paragraph");
    if (secondBlock?.type !== "paragraph") {
      return;
    }

    expect(paragraphStartsWithPageBreak(secondBlock)).toBe(true);
  });

  test("normalizes the legacy block boundary to the inline carrier at a fixed point", () => {
    const legacy = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Before")]),
      schema.node("pageBreak"),
      schema.node("paragraph", null, [schema.text("After")]),
    ]);

    const normalized = toProseDoc(
      fromProseDoc(legacy, undefined, {
        stylesheetSource: { type: "package" },
      }),
    );
    const normalizedAgain = toProseDoc(
      fromProseDoc(normalized, undefined, {
        stylesheetSource: { type: "package" },
      }),
    );

    expect(normalized.toJSON()).toEqual(normalizedAgain.toJSON());
    expect(
      Array.from(
        { length: normalized.childCount },
        (_, index) => normalized.child(index).type.name,
      ),
    ).toEqual(["paragraph", "paragraph"]);
    expect(normalized.child(1).child(0).type.name).toBe("pageBreakRun");
  });

  test("round-trips imported leading page breaks without inventing paragraphs", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "Before" }],
                },
              ],
            },
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [
                    { type: "break", breakType: "page" },
                    { type: "text", text: "After" },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const secondBlock = roundTripped.package.document.content.at(1);

    expect(roundTripped.package.document.content).toHaveLength(2);
    expect(secondBlock?.type).toBe("paragraph");
    if (secondBlock?.type !== "paragraph") {
      return;
    }
    expect(paragraphStartsWithPageBreak(secondBlock)).toBe(true);
  });

  test("keeps page breaks before tables on the previous paragraph", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Before")]),
      schema.node("pageBreak"),
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("Cell")]),
          ]),
        ]),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const firstBlock = document.package.document.content.at(0);
    const secondBlock = document.package.document.content.at(1);

    expect(document.package.document.content).toHaveLength(2);
    expect(firstBlock?.type).toBe("paragraph");
    expect(secondBlock?.type).toBe("table");
    if (firstBlock?.type !== "paragraph") {
      return;
    }
    expect(paragraphEndsWithPageBreak(firstBlock)).toBe(true);
  });

  test("round-trips imported trailing page breaks before tables without inventing paragraphs", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [
                    { type: "text", text: "Before" },
                    { type: "break", breakType: "page" },
                  ],
                },
              ],
            },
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
                          type: "paragraph",
                          content: [
                            {
                              type: "run",
                              content: [{ type: "text", text: "Cell" }],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const firstBlock = roundTripped.package.document.content.at(0);
    const secondBlock = roundTripped.package.document.content.at(1);

    expect(pmDoc.child(0).lastChild?.type.name).toBe("pageBreakRun");
    expect(roundTripped.package.document.content).toHaveLength(2);
    expect(firstBlock?.type).toBe("paragraph");
    expect(secondBlock?.type).toBe("table");
    if (firstBlock?.type !== "paragraph") {
      return;
    }
    expect(paragraphEndsWithPageBreak(firstBlock)).toBe(true);
  });

  test("serializes table rowspans as vertical merge continuation cells", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", { rowspan: 2 }, [
            schema.node("paragraph", null, [schema.text("Merged")]),
          ]),
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("Top")]),
          ]),
        ]),
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("Bottom")]),
          ]),
        ]),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const table = document.package.document.content.at(0);

    expect(table?.type).toBe("table");
    if (table?.type !== "table") {
      return;
    }

    expect(table.rows.at(0)?.cells.at(0)?.formatting?.vMerge).toBe("restart");
    expect(table.rows.at(1)?.cells).toHaveLength(2);
    expect(table.rows.at(1)?.cells.at(0)?.formatting?.vMerge).toBe("continue");
    expect(table.rows.at(1)?.cells.at(0)?.content).toHaveLength(1);
    expect(paragraphText(table.rows.at(1)?.cells.at(1)?.content.at(0))).toBe(
      "Bottom",
    );
  });

  test("preserves skipped vertical-merge continuation cell content", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      formatting: { vMerge: "restart" },
                      content: [
                        {
                          type: "paragraph",
                          content: [
                            {
                              type: "run",
                              content: [{ type: "text", text: "Merged" }],
                            },
                          ],
                        },
                      ],
                    },
                    cellWithText("Top right"),
                  ],
                },
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      formatting: { vMerge: "continue" },
                      content: [
                        { type: "paragraph", content: [] },
                        { type: "paragraph", content: [] },
                      ],
                    },
                    cellWithText("Bottom right"),
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const table = roundTripped.package.document.content.at(0);

    expect(table?.type).toBe("table");
    if (table?.type !== "table") {
      return;
    }
    const continuationCell = table.rows.at(1)?.cells.at(0);
    expect(continuationCell?.formatting?.vMerge).toBe("continue");
    expect(continuationCell?.content).toHaveLength(2);
    expect(paragraphText(table.rows.at(1)?.cells.at(1)?.content.at(0))).toBe(
      "Bottom right",
    );
  });

  test("preserves unmatched vertical-merge continuation cells", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  cells: [cellWithText("Top left"), cellWithText("Top right")],
                },
                {
                  type: "tableRow",
                  cells: [
                    cellWithText("Bottom left"),
                    {
                      type: "tableCell",
                      formatting: { vMerge: "continue" },
                      content: [
                        {
                          type: "paragraph",
                          content: [
                            {
                              type: "run",
                              content: [{ type: "text", text: "Metadata" }],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const table = roundTripped.package.document.content.at(0);

    expect(table?.type).toBe("table");
    if (table?.type !== "table") {
      return;
    }
    expect(table.rows.at(1)?.cells).toHaveLength(2);
    expect(paragraphText(table.rows.at(1)?.cells.at(1)?.content.at(0))).toBe(
      "Metadata",
    );
    expect(table.rows.at(1)?.cells.at(1)?.formatting?.vMerge).toBe("continue");
  });

  test("preserves fully vertically merged continuation rows", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      formatting: { vMerge: "restart" },
                      content: [
                        {
                          type: "paragraph",
                          content: [
                            {
                              type: "run",
                              content: [{ type: "text", text: "Merged" }],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      formatting: { vMerge: "continue" },
                      content: [{ type: "paragraph", content: [] }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const table = roundTripped.package.document.content.at(0);

    expect(table?.type).toBe("table");
    if (table?.type !== "table") {
      return;
    }
    expect(table.rows).toHaveLength(2);
    expect(table.rows.at(0)?.cells.at(0)?.formatting?.vMerge).toBe("restart");
    expect(table.rows.at(1)?.cells.at(0)?.formatting?.vMerge).toBe("continue");
  });

  test("preserves empty hyperlinks through ProseMirror attrs", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "Before" }] },
                {
                  type: "hyperlink",
                  href: "https://example.test",
                  rId: "rId9",
                  children: [],
                },
                { type: "run", content: [{ type: "text", text: "After" }] },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);

    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }
    expect(paragraph.content.map((content) => content.type)).toEqual([
      "run",
      "hyperlink",
      "run",
    ]);
    expect(paragraphText(paragraph)).toBe("BeforeAfter");
    const hyperlink = paragraph.content.find(
      (content) => content.type === "hyperlink",
    );
    expect(hyperlink?.type).toBe("hyperlink");
    if (hyperlink?.type !== "hyperlink") {
      return;
    }
    expect(hyperlink.href).toBe("https://example.test");
    expect(hyperlink.rId).toBe("rId9");
    expect(hyperlink.children).toHaveLength(0);
  });

  test("converts textBox nodes back to DOCX text box shapes", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node(
        "textBox",
        {
          width: 120,
          height: 60,
          autoFit: "shape",
          textWrap: "none",
          verticalAlign: "center",
        },
        [schema.node("paragraph", null, [schema.text("Inside")])],
      ),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const block = document.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }

    const firstRun = block.content.at(0);
    const firstRunContent =
      firstRun?.type === "run" ? firstRun.content.at(0) : undefined;

    expect(firstRunContent?.type).toBe("shape");
    if (firstRunContent?.type !== "shape") {
      return;
    }
    expect(firstRunContent.shape.shapeType).toBe("textBox");
    expect(firstRunContent.shape.textBody?.content).toHaveLength(1);
    expect(firstRunContent.shape.textBody?.autoFit).toBe("shape");
    expect(firstRunContent.shape.textBody?.textWrap).toBe("none");
    expect(firstRunContent.shape.textBody?.anchor).toBe("middle");
  });

  test("converts tables inside text boxes back to shape content", () => {
    const textBoxDoc = schema.node("doc", null, [
      schema.node(
        "textBox",
        { width: 160, height: 90, textBoxId: "table-box" },
        [
          schema.node("paragraph", null, [schema.text("Before")]),
          schema.node("table", null, [
            schema.node("tableRow", null, [
              schema.node("tableCell", null, [
                schema.node("paragraph", null, [schema.text("Cell text")]),
              ]),
            ]),
          ]),
        ],
      ),
    ]);

    const blocks = proseDocToBlocks(textBoxDoc);
    const host = blocks.at(0);
    const run = host?.type === "paragraph" ? host.content.at(0) : undefined;
    const shape = run?.type === "run" ? run.content.at(0) : undefined;

    expect(shape?.type).toBe("shape");
    if (shape?.type !== "shape") {
      return;
    }
    expect(shape.shape.textBody?.content.map(({ type }) => type)).toEqual([
      "paragraph",
      "table",
    ]);
  });

  test("preserves textBox wrap and position attrs on save", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node(
        "textBox",
        {
          width: 120,
          height: 60,
          wrapType: "topAndBottom",
          distTop: 3,
          distBottom: 4,
          position: {
            horizontal: { relativeTo: "margin", align: "center" },
            vertical: { relativeTo: "page", posOffset: 123_456 },
          },
        },
        [schema.node("paragraph", null, [schema.text("Inside")])],
      ),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const block = document.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    const shape = firstShapeContent(block)?.shape;
    expect(shape?.shapeType).toBe("textBox");
    expect(shape?.wrap).toEqual({
      type: "topAndBottom",
      distT: pixelsToEmu(3),
      distB: pixelsToEmu(4),
    });
    expect(shape?.position).toEqual({
      horizontal: { relativeTo: "margin", alignment: "center" },
      vertical: { relativeTo: "page", posOffset: 123_456 },
    });
  });

  test("preserves OOXML outline dash tokens on shape nodes", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("shape", {
          width: 120,
          height: 60,
          outlineWidth: 1,
          outlineStyle: "dash",
        }),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const block = document.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(firstShapeContent(block)?.shape.outline?.dash).toBe("dash");
  });

  test("drops a text-box outline for the 'none' sentinel even with a lingering width", () => {
    const exportTextBox = (outlineStyle: string) => {
      const document = fromProseDoc(
        schema.node("doc", null, [
          schema.node(
            "textBox",
            { width: 120, height: 60, outlineWidth: 2, outlineStyle },
            [schema.node("paragraph", null, [schema.text("x")])],
          ),
        ]),
        undefined,
        { stylesheetSource: { type: "package" } },
      );
      const block = document.package.document.content.at(0);
      const run = block?.type === "paragraph" ? block.content.at(0) : undefined;
      const content = run?.type === "run" ? run.content.at(0) : undefined;
      return content?.type === "shape" ? content.shape : undefined;
    };

    // "none" suppresses the outline; a real style with the same width keeps it.
    expect(exportTextBox("none")?.outline).toBeUndefined();
    expect(exportTextBox("solid")?.outline?.width).toBeGreaterThan(0);
  });

  test("preserves imported shape transform attrs on save", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("shape", {
          width: 120,
          height: 60,
          transform: "rotate(45deg) scaleX(-1) scaleY(-1)",
        }),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const block = document.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(firstShapeContent(block)?.shape.transform).toEqual({
      rotation: 45,
      flipH: true,
      flipV: true,
    });
  });

  test("reattaches imported mixed-paragraph text boxes to their source paragraph", () => {
    const document = documentWithTextBoxParagraph({ includeText: true });
    const pmDoc = toProseDoc(document);

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(pmDoc.childCount).toBe(2);
    expect(roundTripped.package.document.content).toHaveLength(1);
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.content).toHaveLength(2);
    expect(firstShapeType(block)).toBe("textBox");
  });

  test("preserves run metadata on an inline text-box carrier", () => {
    const document = documentWithTextBoxParagraph({
      includeText: true,
      textBoxCount: 2,
    });
    const sourceParagraph = document.package.document.content.at(0);
    if (sourceParagraph?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    sourceParagraph.content.push({
      type: "run",
      content: [{ type: "text", text: "After" }],
    });
    const carriers = sourceParagraph.content.filter(
      (item): item is Run =>
        item.type === "run" &&
        item.content.some(({ type }) => type === "shape"),
    );
    if (carriers.length !== 2) {
      throw new Error("Expected two inline text-box carrier runs");
    }
    const formattedCarrier = carriers.at(0);
    const emptyCarrier = carriers.at(1);
    if (!formattedCarrier || !emptyCarrier) {
      throw new Error("Expected both inline text-box carrier runs");
    }
    formattedCarrier.formatting = {
      noProof: true,
      language: { eastAsia: "ru-RU" },
    };
    formattedCarrier.preservedAttributes = [
      {
        namespace:
          "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        name: "rsidRPr",
        value: "00A20602",
      },
    ];
    emptyCarrier.formatting = {};
    emptyCarrier.preservedAttributes = [
      {
        namespace:
          "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        name: "rsidR",
        value: "00A20603",
      },
    ];

    const roundTripped = fromProseDoc(toProseDoc(document), document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }
    const savedCarriers = paragraph.content.filter(
      (item): item is Run =>
        item.type === "run" &&
        item.content.some(({ type }) => type === "shape"),
    );

    expect(paragraphInlineOrder(paragraph)).toEqual([
      "Before",
      "textBox",
      "textBox",
      "After",
    ]);
    expect(savedCarriers.map(({ formatting }) => formatting)).toEqual([
      { noProof: true, language: { eastAsia: "ru-RU" } },
      {},
    ]);
    expect(
      savedCarriers.map(({ preservedAttributes }) => preservedAttributes),
    ).toEqual([
      [
        {
          namespace:
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
          name: "rsidRPr",
          value: "00A20602",
        },
      ],
      [
        {
          namespace:
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
          name: "rsidR",
          value: "00A20603",
        },
      ],
    ]);
    for (const carrier of savedCarriers) {
      const innerRuns = carrier.content.flatMap((item) => {
        if (item.type !== "shape") return [];
        return (item.shape.textBody?.content ?? []).flatMap((block) =>
          block.type === "paragraph"
            ? block.content.filter(
                (content): content is Run => content.type === "run",
              )
            : [],
        );
      });
      expect(innerRuns.map(({ formatting }) => formatting)).toEqual([
        undefined,
      ]);
    }
  });

  test("keeps inline text-box content in its authored run", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      textBoxCount: 2,
    });
    const sourceParagraph = document.package.document.content.at(0);
    if (sourceParagraph?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    const sourceRuns = sourceParagraph.content.filter(
      (item): item is Run =>
        item.type === "run" &&
        item.content.some(({ type }) => type === "shape"),
    );
    const sourceRun = sourceRuns.at(0);
    const followingRun = sourceRuns.at(1);
    if (!sourceRun || !followingRun) {
      throw new Error("Expected two source text-box runs");
    }
    sourceRun.content.push(...followingRun.content);
    sourceParagraph.content.splice(
      sourceParagraph.content.indexOf(followingRun),
      1,
    );
    sourceRun.content.unshift({ type: "text", text: "Before" });
    sourceRun.content.push({ type: "text", text: "After" });
    sourceRun.formatting = { noProof: true };
    sourceRun.preservedAttributes = [
      {
        namespace:
          "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        name: "rsidRPr",
        value: "00A20604",
      },
    ];

    const roundTripped = fromProseDoc(toProseDoc(document), document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }
    const [savedRun] = paragraph.content;

    expect(paragraph.content).toHaveLength(1);
    expect(savedRun?.type).toBe("run");
    if (savedRun?.type !== "run") return;
    expect(savedRun.content.map(({ type }) => type)).toEqual([
      "text",
      "shape",
      "shape",
      "text",
    ]);
    expect(savedRun.content.at(0)).toMatchObject({ text: "Before" });
    expect(savedRun.content.at(3)).toMatchObject({ text: "After" });
    expect(savedRun.formatting).toEqual({ noProof: true });
    expect(savedRun.preservedAttributes).toEqual([
      {
        namespace:
          "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        name: "rsidRPr",
        value: "00A20604",
      },
    ]);
  });

  test.each([
    { fieldKind: "simple", hasPageBreak: false },
    { fieldKind: "simple", hasPageBreak: true },
    { fieldKind: "complex", hasPageBreak: false },
    { fieldKind: "complex", hasPageBreak: true },
  ] as const)(
    "reattaches text-box anchors inside $fieldKind field result runs with page break: $hasPageBreak",
    ({ fieldKind, hasPageBreak }) => {
      const document = documentWithTextBoxParagraph({
        includeText: false,
        textBoxCount: 2,
      });
      const sourceParagraph = document.package.document.content.at(0);
      if (sourceParagraph?.type !== "paragraph") {
        throw new Error("Expected source paragraph");
      }
      const sourceRuns = sourceParagraph.content.filter(
        (item): item is Run =>
          item.type === "run" &&
          item.content.some(({ type }) => type === "shape"),
      );
      const resultRun = sourceRuns.at(0);
      const secondShapeRun = sourceRuns.at(1);
      if (!resultRun || !secondShapeRun) {
        throw new Error("Expected two source text-box runs");
      }
      resultRun.content.unshift({ type: "text", text: "Before" });
      if (hasPageBreak) {
        resultRun.content.push({ type: "break", breakType: "page" });
      }
      resultRun.content.push(...secondShapeRun.content, {
        type: "text",
        text: "After",
      });
      const resultRunWithMetadata = {
        ...resultRun,
        formatting: { noProof: true },
        preservedAttributes: [
          {
            namespace:
              "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            name: "rsidRPr",
            value: "00A20606",
          },
        ],
      } satisfies Run;
      const sourceField =
        fieldKind === "complex"
          ? {
              type: "complexField" as const,
              instruction: " PAGE ",
              fieldType: "PAGE" as const,
              fieldCode: [
                {
                  type: "run" as const,
                  content: [{ type: "instrText" as const, text: " PAGE " }],
                  formatting: { italic: true },
                  preservedAttributes: [
                    {
                      namespace:
                        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
                      name: "rsidR",
                      value: "00A20605",
                    },
                  ],
                },
              ],
              fieldResult: [resultRunWithMetadata],
            }
          : {
              type: "simpleField" as const,
              instruction: " PAGE ",
              fieldType: "PAGE" as const,
              content: [resultRunWithMetadata],
            };
      sourceParagraph.content = [sourceField];

      const proseDocument = toProseDoc(document);
      const roundTripped = fromProseDoc(proseDocument, document, {
        stylesheetSource: { type: "package" },
      });
      const paragraph = roundTripped.package.document.content.at(0);
      if (paragraph?.type !== "paragraph") {
        throw new Error("Expected round-tripped paragraph");
      }
      const field = paragraph.content.at(0);
      if (
        (fieldKind === "complex" && field?.type !== "complexField") ||
        (fieldKind === "simple" && field?.type !== "simpleField")
      ) {
        throw new Error(`Expected round-tripped ${fieldKind} field`);
      }
      let savedResultRuns: Run[];
      if (field?.type === "complexField") {
        savedResultRuns = field.fieldResult;
      } else if (field?.type === "simpleField") {
        savedResultRuns = field.content.filter(
          (item): item is Run => item.type === "run",
        );
      } else {
        throw new Error("Expected round-tripped field result runs");
      }
      const savedResultRun = savedResultRuns.at(0);
      if (
        field?.type === "complexField" &&
        sourceField.type === "complexField"
      ) {
        expect(field.fieldCode).toEqual(sourceField.fieldCode);
      }
      expect(savedResultRuns).toHaveLength(1);
      expect(savedResultRun?.content.map(({ type }) => type)).toEqual([
        "text",
        "shape",
        ...(hasPageBreak ? ["break"] : []),
        "shape",
        "text",
      ]);
      expect(savedResultRun?.content.at(0)).toMatchObject({ text: "Before" });
      expect(savedResultRun?.content.at(-1)).toMatchObject({ text: "After" });
      expect(savedResultRun?.formatting).toEqual({ noProof: true });
      expect(savedResultRun?.preservedAttributes).toEqual([
        {
          namespace:
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
          name: "rsidRPr",
          value: "00A20606",
        },
      ]);

      const fieldParagraph = proseDocument.firstChild;
      if (!fieldParagraph) {
        throw new Error("Expected projected field paragraph");
      }
      const orphanedAnchorsDocument = schema.node("doc", null, [
        fieldParagraph,
      ]);
      const cleaned = fromProseDoc(orphanedAnchorsDocument, document, {
        stylesheetSource: { type: "package" },
      });
      const cleanedParagraph = cleaned.package.document.content.at(0);
      if (cleanedParagraph?.type !== "paragraph") {
        throw new Error("Expected cleaned paragraph");
      }
      const cleanedField = cleanedParagraph.content.at(0);
      if (
        (fieldKind === "complex" && cleanedField?.type !== "complexField") ||
        (fieldKind === "simple" && cleanedField?.type !== "simpleField")
      ) {
        throw new Error(`Expected cleaned ${fieldKind} field`);
      }
      let cleanedResultRuns: Run[];
      if (cleanedField?.type === "complexField") {
        cleanedResultRuns = cleanedField.fieldResult;
      } else if (cleanedField?.type === "simpleField") {
        cleanedResultRuns = cleanedField.content.filter(
          (item): item is Run => item.type === "run",
        );
      } else {
        throw new Error("Expected cleaned field result runs");
      }
      const cleanedResultRun = cleanedResultRuns.at(0);
      expect(cleanedResultRuns).toHaveLength(1);
      expect(cleanedResultRun?.content).toEqual([
        { type: "text", text: "Before" },
        ...(hasPageBreak ? [{ type: "break", breakType: "page" }] : []),
        { type: "text", text: "After" },
      ]);
      expect(cleanedResultRun?.formatting).toEqual({ noProof: true });
      expect(cleanedResultRun?.preservedAttributes).toEqual(
        savedResultRun?.preservedAttributes,
      );
    },
  );

  test("preserves an inline text box between surrounding text", () => {
    const document = documentWithTextBoxParagraph({ includeText: true });
    const sourceParagraph = document.package.document.content.at(0);
    if (sourceParagraph?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    sourceParagraph.content.push({
      type: "run",
      content: [{ type: "text", text: "After" }],
    });

    const roundTripped = fromProseDoc(toProseDoc(document), document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }

    expect(paragraphInlineOrder(paragraph)).toEqual([
      "Before",
      "textBox",
      "After",
    ]);
  });

  test("preserves the source order of multiple inline text boxes", () => {
    const document = documentWithTextBoxParagraph({
      includeText: true,
      textBoxCount: 2,
    });
    const sourceParagraph = document.package.document.content.at(0);
    if (sourceParagraph?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    const secondTextBox = sourceParagraph.content.pop();
    if (secondTextBox?.type !== "run") {
      throw new Error("Expected second text box run");
    }
    sourceParagraph.content.push(
      { type: "run", content: [{ type: "text", text: "Middle" }] },
      secondTextBox,
      { type: "run", content: [{ type: "text", text: "After" }] },
    );

    const roundTripped = fromProseDoc(toProseDoc(document), document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }

    expect(paragraphInlineOrder(paragraph)).toEqual([
      "Before",
      "textBox",
      "Middle",
      "textBox",
      "After",
    ]);
  });

  test("keeps an inline text-box anchor stable across surrounding text edits", () => {
    const document = documentWithTextBoxParagraph({ includeText: true });
    const sourceParagraph = document.package.document.content.at(0);
    if (sourceParagraph?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    sourceParagraph.content.push({
      type: "run",
      content: [{ type: "text", text: "After" }],
    });
    let state = EditorState.create({ doc: toProseDoc(document) });
    const firstAnchorPosition = findNodePosition(state.doc, "textBoxAnchor");
    if (firstAnchorPosition === undefined) {
      throw new Error("Expected text-box anchor");
    }
    state = state.apply(
      state.tr.insertText(" edited-before", firstAnchorPosition),
    );
    const editedAnchorPosition = findNodePosition(state.doc, "textBoxAnchor");
    if (editedAnchorPosition === undefined) {
      throw new Error("Expected mapped text-box anchor");
    }
    state = state.apply(
      state.tr.insertText("edited-after ", editedAnchorPosition + 1),
    );

    const roundTripped = fromProseDoc(state.doc, document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }

    expect(paragraphInlineOrder(paragraph)).toEqual([
      "Before edited-before",
      "textBox",
      "edited-after After",
    ]);
  });

  test("removes an orphaned inline anchor when its text box is deleted", () => {
    const document = documentWithTextBoxParagraph({ includeText: true });
    const sourceParagraph = document.package.document.content.at(0);
    if (sourceParagraph?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    sourceParagraph.content.push({
      type: "run",
      content: [{ type: "text", text: "After" }],
    });
    const pmDoc = toProseDoc(document);
    const editedDoc = schema.node("doc", null, [pmDoc.child(0)]);

    const roundTripped = fromProseDoc(editedDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = roundTripped.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }

    expect(paragraphText(paragraph)).toBe("BeforeAfter");
    expect(
      paragraph.content.some(
        (content) => content.type === "run" && content.content.length === 0,
      ),
    ).toBe(false);
  });

  test("removes orphaned anchor slots without removing their authored run", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      textBoxCount: 2,
    });
    const sourceParagraph = document.package.document.content.at(0);
    if (sourceParagraph?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    const [firstRun, secondRun] = sourceParagraph.content;
    if (firstRun?.type !== "run" || secondRun?.type !== "run") {
      throw new Error("Expected two text-box runs");
    }
    firstRun.content.unshift({ type: "text", text: "Before" });
    firstRun.content.push(...secondRun.content, {
      type: "text",
      text: "After",
    });
    firstRun.formatting = { noProof: true };
    sourceParagraph.content = [firstRun];
    const projected = toProseDoc(document);
    const edited = schema.node("doc", null, [projected.child(0)]);

    const saved = fromProseDoc(edited, document, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = saved.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }
    expect(paragraph.content).toEqual([
      {
        type: "run",
        formatting: { noProof: true },
        content: [
          { type: "text", text: "Before" },
          { type: "text", text: "After" },
        ],
      },
    ]);
  });

  test("preserves inline text-box order inside a table cell", () => {
    const document = documentWithTextBoxParagraph({ includeText: true });
    const sourceParagraph = document.package.document.content.at(0);
    if (sourceParagraph?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    sourceParagraph.content.push({
      type: "run",
      content: [{ type: "text", text: "After" }],
    });
    document.package.document.content = [
      {
        type: "table",
        rows: [
          {
            type: "tableRow",
            cells: [{ type: "tableCell", content: [sourceParagraph] }],
          },
        ],
      },
    ];

    const roundTripped = fromProseDoc(toProseDoc(document), document, {
      stylesheetSource: { type: "package" },
    });
    const table = roundTripped.package.document.content.at(0);
    if (table?.type !== "table") {
      throw new Error("Expected round-tripped table");
    }
    const paragraph = table.rows.at(0)?.cells.at(0)?.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected table-cell paragraph");
    }

    expect(paragraphInlineOrder(paragraph)).toEqual([
      "Before",
      "textBox",
      "After",
    ]);
  });

  test("keeps imported text-box-only paragraphs as standalone wrappers", () => {
    const document = documentWithTextBoxParagraph({ includeText: false });
    const pmDoc = toProseDoc(document);

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(pmDoc.childCount).toBe(1);
    expect(pmDoc.firstChild?.type.name).toBe("textBox");
    expect(roundTripped.package.document.content).toHaveLength(1);
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(firstShapeType(block)).toBe("textBox");
  });

  test("keeps the paragraph properties of a text-box-only paragraph", () => {
    const document = documentWithTextBoxParagraph({ includeText: false });
    const source = document.package.document.content.at(0);
    if (source?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    source.paraId = "1A2B3C4D";
    source.formatting = {
      alignment: "center",
      keepNext: true,
      spaceBefore: 120,
      spaceAfter: 200,
      indentLeft: 360,
    };

    const pmDoc = toProseDoc(document);
    const host = pmDoc.firstChild?.attrs["_docxHostParagraph"];
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(pmDoc.firstChild?.type.name).toBe("textBox");
    expect(host).toMatchObject({
      alignment: "center",
      keepNext: true,
      spaceBefore: 120,
      spaceAfter: 200,
      indentLeft: 360,
    });
    // A copy of the node must not make a second claim on the host's identity.
    expect(host).not.toHaveProperty("paraId");
    if (block?.type !== "paragraph") {
      throw new Error("Expected rebuilt paragraph");
    }
    expect(block.formatting).toMatchObject(source.formatting);
    expect(firstShapeType(block)).toBe("textBox");
  });

  test("round-trips a DrawingML text-box transform", () => {
    const document = documentWithTextBoxParagraph({ includeText: false });
    const sourceParagraph = document.package.document.content.at(0);
    const sourceRun =
      sourceParagraph?.type === "paragraph"
        ? sourceParagraph.content.at(0)
        : undefined;
    const sourceShape =
      sourceRun?.type === "run" ? sourceRun.content.at(0) : undefined;
    if (sourceShape?.type !== "shape") {
      throw new Error("Expected source text-box shape");
    }
    sourceShape.shape.position = {
      horizontal: { relativeTo: "column", posOffset: 0 },
      vertical: { relativeTo: "paragraph", posOffset: 0 },
    };
    sourceShape.shape.transform = { rotation: 270, flipH: true, flipV: true };

    const pmDoc = toProseDoc(document);
    const restored = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const restoredParagraph = restored.package.document.content.at(0);

    expect(pmDoc.childCount).toBe(1);
    expect(pmDoc.lastChild?.attrs["transform"]).toBe(
      "rotate(270deg) scaleX(-1) scaleY(-1)",
    );
    if (restoredParagraph?.type !== "paragraph") {
      throw new Error("Expected restored text-box paragraph");
    }
    expect(firstShapeContent(restoredParagraph)?.shape.transform).toEqual({
      rotation: 270,
      flipH: true,
      flipV: true,
    });
  });

  test("round-trips editable WordArt metadata through ProseMirror", () => {
    const document = documentWithTextBoxParagraph({ includeText: false });
    const sourceParagraph = document.package.document.content.at(0);
    const sourceRun =
      sourceParagraph?.type === "paragraph"
        ? sourceParagraph.content.at(0)
        : undefined;
    const sourceShape =
      sourceRun?.type === "run" ? sourceRun.content.at(0) : undefined;
    if (sourceShape?.type !== "shape" || !sourceShape.shape.textBody) {
      throw new Error("Expected source text-box shape");
    }
    sourceShape.shape.textBody.wordArt = {
      fromWordArt: true,
      preset: "textWave1",
      adjustments: [{ name: "adj1", formula: "val 123" }],
    };

    const imported = toProseDoc(document);
    const importedTextBox = imported.firstChild;
    if (importedTextBox?.type.name !== "textBox") {
      throw new Error("Expected imported text box");
    }
    expect(importedTextBox.attrs["wordArt"]).toEqual(
      sourceShape.shape.textBody.wordArt,
    );

    const editedTextBox = importedTextBox.type.create(
      {
        ...importedTextBox.attrs,
        wordArt: { fromWordArt: true, preset: "textArchUp" },
      },
      importedTextBox.content,
    );
    const edited = schema.node("doc", imported.attrs, [editedTextBox]);
    const restored = fromProseDoc(edited, document, {
      stylesheetSource: { type: "package" },
    });
    const restoredParagraph = restored.package.document.content.at(0);
    if (restoredParagraph?.type !== "paragraph") {
      throw new Error("Expected restored paragraph");
    }
    expect(
      firstShapeContent(restoredParagraph)?.shape.textBody?.wordArt,
    ).toEqual({
      fromWordArt: true,
      preset: "textArchUp",
    });
  });

  test.each(["insertion", "deletion", "moveFrom", "moveTo"] as const)(
    "round-trips a text box inside the %s wrapper",
    (type) => {
      const document = documentWithTextBoxParagraph({ includeText: false });
      const paragraph = document.package.document.content.at(0);
      if (paragraph?.type !== "paragraph") {
        throw new Error("Expected paragraph");
      }
      const run = paragraph.content.at(0);
      if (run?.type !== "run") {
        throw new Error("Expected text-box run");
      }
      const info = {
        id: 41,
        author: "Reviewer",
        date: "2026-07-15T12:00:00Z",
      } satisfies TrackedChangeInfo;
      paragraph.content = [trackedRunWrapper(type, info, run)];

      const pmDoc = toProseDoc(document);
      const textBoxNode = pmDoc.firstChild;
      expect(textBoxNode?.type.name).toBe("textBox");
      expect(textBoxNode?.attrs["_docxTrackedChange"]).toEqual({ type, info });

      const roundTripped = fromProseDoc(pmDoc, document, {
        stylesheetSource: { type: "package" },
      });
      const block = roundTripped.package.document.content.at(0);
      if (block?.type !== "paragraph") {
        throw new Error("Expected round-tripped paragraph");
      }
      const trackedChange = block.content.at(0);
      expect(trackedChange).toMatchObject({ type, info });
      if (
        trackedChange?.type !== "insertion" &&
        trackedChange?.type !== "deletion" &&
        trackedChange?.type !== "moveFrom" &&
        trackedChange?.type !== "moveTo"
      ) {
        throw new Error("Expected round-tripped tracked change");
      }
      const trackedRun = trackedChange.content.at(0);
      if (trackedRun?.type !== "run") {
        throw new Error("Expected round-tripped tracked run");
      }
      const trackedShape = trackedRun.content.at(0);
      expect(trackedShape?.type).toBe("shape");
      if (trackedShape?.type !== "shape") {
        throw new Error("Expected round-tripped text-box shape");
      }
      expect(trackedShape.shape.shapeType).toBe("textBox");
    },
  );

  test("preserves text-box order inside a hyperlink nested in a tracked change", () => {
    const document = documentWithTextBoxParagraph({ includeText: false });
    const paragraph = document.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    const textBoxRun = paragraph.content.at(0);
    if (textBoxRun?.type !== "run") {
      throw new Error("Expected text-box run");
    }
    textBoxRun.content.unshift({ type: "text", text: "Before" });
    textBoxRun.content.push({ type: "text", text: "After" });
    paragraph.content = [
      {
        type: "insertion",
        info: { id: 42, author: "Reviewer" },
        content: [
          {
            type: "hyperlink",
            href: "https://example.com",
            children: [textBoxRun],
          },
        ],
      },
    ];

    const roundTripped = fromProseDoc(toProseDoc(document), document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);
    if (block?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }
    expect(block.content).toHaveLength(1);
    expect(
      block.content.every(
        (content) =>
          content.type === "insertion" &&
          content.content.every(
            (trackedContent) =>
              trackedContent.type === "hyperlink" &&
              trackedContent.href === "https://example.com",
          ),
      ),
    ).toBe(true);
    const insertion = block.content.at(0);
    if (insertion?.type !== "insertion") {
      throw new Error("Expected tracked hyperlink wrapper");
    }
    const hyperlink = insertion.content.at(0);
    if (hyperlink?.type !== "hyperlink") {
      throw new Error("Expected text-box hyperlink");
    }
    const hyperlinkRun = hyperlink.children.at(0);
    if (hyperlinkRun?.type !== "run") {
      throw new Error("Expected text-box hyperlink run");
    }
    expect(hyperlinkRun.content.map(({ type }) => type)).toEqual([
      "text",
      "shape",
      "text",
    ]);
    expect(paragraphInlineOrder(block)).toEqual(["Before", "textBox", "After"]);
  });

  test("round-trips text boxes through nested inline content controls", () => {
    const document = documentWithTextBoxParagraph({ includeText: false });
    const paragraph = document.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    const textBoxRun = paragraph.content.at(0);
    if (textBoxRun?.type !== "run") {
      throw new Error("Expected text-box run");
    }
    paragraph.content = [
      {
        type: "inlineSdt",
        properties: {
          sdtType: "richText",
          alias: "Outer",
          preserved: { children: [{ index: 18, xml: "<w:richText/>" }] },
        },
        content: [
          { type: "run", content: [{ type: "text", text: "Before " }] },
          {
            type: "inlineSdt",
            properties: { sdtType: "plainText", alias: "Inner", tag: "inner" },
            content: [
              { type: "run", content: [{ type: "text", text: "inside " }] },
              textBoxRun,
              { type: "run", content: [{ type: "text", text: " after" }] },
            ],
          },
        ],
      },
    ];

    const pmDoc = toProseDoc(document);
    const textBoxNode = pmDoc.child(1);
    expect(pmDoc.childCount).toBe(2);
    expect(pmDoc.child(0).type.name).toBe("paragraph");
    expect(textBoxNode.type.name).toBe("textBox");
    expect(textBoxNode.attrs["_docxInlineSdts"]).toMatchObject([
      { sdtType: "richText", alias: "Outer" },
      { sdtType: "plainText", alias: "Inner", tag: "inner" },
    ]);

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);
    if (block?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }
    const outer = block.content.at(0);
    if (outer?.type !== "inlineSdt") {
      throw new Error("Expected outer content control");
    }
    const inner = outer.content.find((content) => content.type === "inlineSdt");
    if (inner?.type !== "inlineSdt") {
      throw new Error("Expected inner content control");
    }
    const shapes = inner.content.flatMap((content) =>
      content.type === "run"
        ? content.content.filter((runContent) => runContent.type === "shape")
        : [],
    );

    expect(block.content).toHaveLength(1);
    expect(outer.properties.alias).toBe("Outer");
    expect(inner.properties).toMatchObject({
      sdtType: "plainText",
      alias: "Inner",
      tag: "inner",
    });
    expect(shapes).toHaveLength(1);
    expect(shapes.at(0)?.shape.shapeType).toBe("textBox");
    expect(paragraphInlineOrder(block)).toEqual([
      "Before ",
      "inside ",
      "textBox",
      " after",
    ]);
  });

  test("preserves a tracked text box between tracked text runs", () => {
    const document = documentWithTextBoxParagraph({ includeText: false });
    const paragraph = document.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    const textBoxRun = paragraph.content.at(0);
    if (textBoxRun?.type !== "run") {
      throw new Error("Expected text-box run");
    }
    textBoxRun.content.unshift({ type: "text", text: "Before" });
    textBoxRun.content.push({ type: "text", text: "After" });
    const info = { id: 43, author: "Reviewer" } satisfies TrackedChangeInfo;
    paragraph.content = [
      {
        type: "insertion",
        info,
        content: [textBoxRun],
      },
    ];

    const roundTripped = fromProseDoc(toProseDoc(document), document, {
      stylesheetSource: { type: "package" },
    });
    const result = roundTripped.package.document.content.at(0);
    if (result?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }

    expect(paragraphInlineOrder(result)).toEqual([
      "Before",
      "textBox",
      "After",
    ]);
    expect(
      result.content.map((content) =>
        content.type === "insertion"
          ? `${content.type}:${content.info.id}`
          : content.type,
      ),
    ).toEqual(["insertion:43"]);
    const insertion = result.content.at(0);
    if (insertion?.type !== "insertion") {
      throw new Error("Expected tracked text-box wrapper");
    }
    const trackedRun = insertion.content.at(0);
    if (trackedRun?.type !== "run") {
      throw new Error("Expected grouped tracked text-box run");
    }
    expect(trackedRun.content.map(({ type }) => type)).toEqual([
      "text",
      "shape",
      "text",
    ]);
  });

  test.each(["moveFrom", "moveTo"] as const)(
    "round-trips a text box inside an inline content control and %s wrapper",
    (type) => {
      const document = documentWithTextBoxParagraph({ includeText: false });
      const paragraph = document.package.document.content.at(0);
      if (paragraph?.type !== "paragraph") {
        throw new Error("Expected paragraph");
      }
      const textBoxRun = paragraph.content.at(0);
      if (textBoxRun?.type !== "run") {
        throw new Error("Expected text-box run");
      }
      const info = {
        id: 42,
        author: "Reviewer",
        date: "2026-07-16T12:00:00Z",
      } satisfies TrackedChangeInfo;
      paragraph.content = [
        {
          type: "inlineSdt",
          properties: { sdtType: "richText", alias: "Tracked shape" },
          content: [trackedRunWrapper(type, info, textBoxRun)],
        },
      ];

      const pmDoc = toProseDoc(document);
      const textBoxNode = pmDoc.firstChild;
      expect(textBoxNode?.type.name).toBe("textBox");
      expect(textBoxNode?.attrs["_docxTrackedChange"]).toEqual({ type, info });
      expect(textBoxNode?.attrs["_docxInlineSdts"]).toMatchObject([
        { sdtType: "richText", alias: "Tracked shape" },
      ]);

      const roundTripped = fromProseDoc(pmDoc, document, {
        stylesheetSource: { type: "package" },
      });
      const block = roundTripped.package.document.content.at(0);
      if (block?.type !== "paragraph") {
        throw new Error("Expected round-tripped paragraph");
      }
      const sdt = block.content.at(0);
      if (sdt?.type !== "inlineSdt") {
        throw new Error("Expected content control");
      }
      const trackedChange = sdt.content.at(0);
      expect(trackedChange).toMatchObject({ type, info });
      if (trackedChange?.type !== type) {
        throw new Error("Expected round-tripped move wrapper");
      }
      const trackedRun = trackedChange.content.at(0);
      if (trackedRun?.type !== "run") {
        throw new Error("Expected round-tripped tracked run");
      }
      const trackedShape = trackedRun.content.at(0);
      expect(trackedShape?.type).toBe("shape");
      if (trackedShape?.type !== "shape") {
        throw new Error("Expected round-tripped text-box shape");
      }
      expect(trackedShape.shape.shapeType).toBe("textBox");
    },
  );

  test("keeps multiple standalone text boxes in one inline content control", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      textBoxCount: 2,
    });
    const paragraph = document.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    paragraph.content = [
      {
        type: "inlineSdt",
        properties: { sdtType: "richText", alias: "Cards" },
        content: paragraph.content.filter(
          (content): content is Run => content.type === "run",
        ),
      },
    ];

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);
    if (block?.type !== "paragraph") {
      throw new Error("Expected round-tripped paragraph");
    }
    const sdt = block.content.at(0);
    if (sdt?.type !== "inlineSdt") {
      throw new Error("Expected content control");
    }
    const shapes = sdt.content.flatMap((content) =>
      content.type === "run"
        ? content.content.filter((runContent) => runContent.type === "shape")
        : [],
    );

    expect(pmDoc.childCount).toBe(2);
    expect(block.content).toHaveLength(1);
    expect(shapes).toHaveLength(2);
  });

  test("keeps empty imported text boxes as text boxes", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      emptyTextBoxContent: true,
    });
    const pmDoc = toProseDoc(document);

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(pmDoc.childCount).toBe(1);
    expect(pmDoc.firstChild?.type.name).toBe("textBox");
    expect(pmDoc.firstChild?.attrs["_docxTextBodyContentState"]).toEqual({
      type: "source-empty",
    });
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(firstShapeType(block)).toBe("textBox");
    expect(firstShapeTextBody(block)?.content).toEqual([]);
    expectTextBoxProjectionFixedPoint(toProseDoc(roundTripped), pmDoc);
  });

  test("preserves an authored empty paragraph inside a text box", () => {
    const document = documentWithTextBoxParagraph({ includeText: false });
    const block = document.package.document.content.at(0);
    if (block?.type !== "paragraph") {
      throw new Error("Expected source paragraph");
    }
    const textBody = firstShapeTextBody(block);
    if (!textBody) {
      throw new Error("Expected source text body");
    }
    textBody.content = [{ type: "paragraph", content: [] }];

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const restoredBlock = roundTripped.package.document.content.at(0);
    if (restoredBlock?.type !== "paragraph") {
      throw new Error("Expected restored paragraph");
    }

    expect(pmDoc.firstChild?.attrs["_docxTextBodyContentState"]).toEqual({
      type: "authored",
    });
    expect(firstShapeTextBody(restoredBlock)?.content).toEqual([
      { type: "paragraph", content: [] },
    ]);
    expectTextBoxProjectionFixedPoint(toProseDoc(roundTripped), pmDoc);
  });

  test("transitions an edited source-empty text box to authored content", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      emptyTextBoxContent: true,
    });
    const imported = toProseDoc(document);
    const importedTextBox = imported.firstChild;
    if (importedTextBox?.type.name !== "textBox") {
      throw new Error("Expected imported text box");
    }
    const editedTextBox = importedTextBox.type.create(importedTextBox.attrs, [
      schema.node("paragraph", null, [schema.text("Authored after import")]),
    ]);
    const edited = schema.node("doc", imported.attrs, [editedTextBox]);

    const roundTripped = fromProseDoc(edited, document, {
      stylesheetSource: { type: "package" },
    });
    const restoredBlock = roundTripped.package.document.content.at(0);
    if (restoredBlock?.type !== "paragraph") {
      throw new Error("Expected restored paragraph");
    }
    const restoredBody = firstShapeTextBody(restoredBlock);
    const reprojected = toProseDoc(roundTripped);

    expect(restoredBody?.content).toMatchObject([
      {
        type: "paragraph",
        content: [
          {
            type: "run",
            content: [{ type: "text", text: "Authored after import" }],
          },
        ],
      },
    ]);
    expect(reprojected.firstChild?.attrs["_docxTextBodyContentState"]).toEqual({
      type: "authored",
    });
    expectTextBoxProjectionFixedPoint(
      toProseDoc(
        fromProseDoc(reprojected, roundTripped, {
          stylesheetSource: { type: "package" },
        }),
      ),
      reprojected,
    );
  });

  test("transitions direct formatting on a source-empty placeholder to authored content", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      emptyTextBoxContent: true,
    });
    const imported = toProseDoc(document);
    const importedTextBox = imported.firstChild;
    const placeholder = importedTextBox?.firstChild;
    if (
      importedTextBox?.type.name !== "textBox" ||
      placeholder?.type.name !== "paragraph"
    ) {
      throw new Error("Expected imported text-box placeholder");
    }
    const formattedPlaceholder = placeholder.type.create(
      { ...placeholder.attrs, alignment: "center" },
      placeholder.content,
    );
    const edited = schema.node("doc", imported.attrs, [
      importedTextBox.type.create(importedTextBox.attrs, [
        formattedPlaceholder,
      ]),
    ]);

    const roundTripped = fromProseDoc(edited, document, {
      stylesheetSource: { type: "package" },
    });
    const restoredBlock = roundTripped.package.document.content.at(0);
    if (restoredBlock?.type !== "paragraph") {
      throw new Error("Expected restored paragraph");
    }

    expect(firstShapeTextBody(restoredBlock)?.content).toEqual([
      { type: "paragraph", content: [], formatting: { alignment: "center" } },
    ]);
  });

  test("does not treat allocated placeholder identity as authored text-box content", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      emptyTextBoxContent: true,
    });
    const imported = toProseDoc(document);
    const importedTextBox = imported.firstChild;
    const placeholder = importedTextBox?.firstChild;
    if (
      importedTextBox?.type.name !== "textBox" ||
      placeholder?.type.name !== "paragraph"
    ) {
      throw new Error("Expected imported text-box placeholder");
    }
    const identifiedPlaceholder = placeholder.type.create(
      { ...placeholder.attrs, paraId: "10203040", textId: "50607080" },
      placeholder.content,
    );
    const identified = schema.node("doc", imported.attrs, [
      importedTextBox.type.create(importedTextBox.attrs, [
        identifiedPlaceholder,
      ]),
    ]);

    const roundTripped = fromProseDoc(identified, document, {
      stylesheetSource: { type: "package" },
    });
    const restoredBlock = roundTripped.package.document.content.at(0);
    if (restoredBlock?.type !== "paragraph") {
      throw new Error("Expected restored paragraph");
    }

    expect(firstShapeTextBody(restoredBlock)?.content).toEqual([]);
  });

  test("keeps a source-empty text box fixed under document-default presentation", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      emptyTextBoxContent: true,
    });
    document.package.styles = {
      docDefaults: {
        pPr: {
          alignment: "both",
          indentLeft: 50,
          indentRight: 50,
          indentFirstLine: 200,
          widowControl: false,
        },
        rPr: { fontSize: 22, fontFamily: { ascii: "Aptos", hAnsi: "Aptos" } },
      },
      styles: [],
    };

    const imported = toProseDoc(document);
    const roundTripped = fromProseDoc(imported, document, {
      stylesheetSource: { type: "package" },
    });
    const restoredBlock = roundTripped.package.document.content.at(0);
    if (restoredBlock?.type !== "paragraph") {
      throw new Error("Expected restored paragraph");
    }

    expect(firstShapeTextBody(restoredBlock)?.content).toEqual([]);
    expectTextBoxProjectionFixedPoint(toProseDoc(roundTripped), imported);
  });

  test("keeps a source-empty text box fixed when nested in another text box", () => {
    const innerHost = documentWithTextBoxParagraph({
      includeText: false,
      emptyTextBoxContent: true,
    }).package.document.content.at(0);
    if (innerHost?.type !== "paragraph") {
      throw new Error("Expected inner text-box host");
    }
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [
                    {
                      type: "shape",
                      shape: {
                        type: "shape",
                        shapeType: "textBox",
                        size: { width: 1_828_800, height: 914_400 },
                        textBody: {
                          content: [
                            {
                              type: "table",
                              rows: [
                                {
                                  type: "tableRow",
                                  cells: [
                                    { type: "tableCell", content: [innerHost] },
                                  ],
                                },
                              ],
                            },
                          ],
                        },
                      },
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const imported = toProseDoc(document);
    const roundTripped = fromProseDoc(imported, document, {
      stylesheetSource: { type: "package" },
    });
    const restoredHost = roundTripped.package.document.content.at(0);
    if (restoredHost?.type !== "paragraph") {
      throw new Error("Expected restored outer text-box host");
    }
    const outerBody = firstShapeTextBody(restoredHost);
    const nestedTable = outerBody?.content.at(0);
    const restoredInnerHost =
      nestedTable?.type === "table"
        ? nestedTable.rows.at(0)?.cells.at(0)?.content.at(0)
        : undefined;
    if (restoredInnerHost?.type !== "paragraph") {
      throw new Error("Expected restored inner text-box host");
    }

    expect(firstShapeTextBody(restoredInnerHost)?.content).toEqual([]);
    expectTextBoxProjectionFixedPoint(toProseDoc(roundTripped), imported);
  });

  test("keeps page breaks before inline text boxes on the source paragraph", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Before")]),
      schema.node("pageBreak"),
      schema.node("textBox", { _docxPlacement: "inlineWithPrevious" }, [
        schema.node("paragraph", null, [schema.text("Inside")]),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const block = document.package.document.content.at(0);

    expect(document.package.document.content).toHaveLength(1);
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(paragraphHasPageBreakBeforeFirstShape(block)).toBe(true);
    expect(firstShapeType(block)).toBe("textBox");
  });

  test("keeps a wrapper paragraph when text-box-only content ends a section", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      sectionProperties: { sectionStart: "continuous" },
    });
    const pmDoc = toProseDoc(document);

    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(pmDoc.childCount).toBe(2);
    expect(pmDoc.child(0).type.name).toBe("paragraph");
    expect(pmDoc.child(1).type.name).toBe("textBox");
    expect(roundTripped.package.document.content).toHaveLength(1);
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(block.sectionProperties).toEqual({ sectionStart: "continuous" });
    expect(firstShapeType(block)).toBe("textBox");
  });

  test("keeps a wrapper paragraph when text-box-only content carries bookmark boundaries", () => {
    const document = documentWithTextBoxParagraph({ includeText: false });
    const sourceBlock = document.package.document.content.at(0);

    expect(sourceBlock?.type).toBe("paragraph");
    if (sourceBlock?.type !== "paragraph") {
      return;
    }
    sourceBlock.content.unshift(
      { type: "bookmarkStart", id: 7, name: "box-boundary" },
      { type: "hyperlink", href: "https://example.test", children: [] },
    );
    sourceBlock.content.push({ type: "bookmarkEnd", id: 7 });

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(pmDoc.childCount).toBe(2);
    expect(pmDoc.child(0).type.name).toBe("paragraph");
    expect(pmDoc.child(1).type.name).toBe("textBox");
    const attrs = expectParagraphAttrs(pmDoc.child(0));
    expect(
      Array.from(
        { length: pmDoc.child(0).childCount },
        (_, index) => pmDoc.child(0).child(index).type.name,
      ),
    ).toEqual(["bookmarkBoundary", "textBoxAnchor", "bookmarkBoundary"]);
    expect(attrs._emptyHyperlinks).toHaveLength(1);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    expect(
      block.content.some((content) => content.type === "bookmarkStart"),
    ).toBe(true);
    expect(block.content.some((content) => content.type === "hyperlink")).toBe(
      true,
    );
    expect(firstShapeType(block)).toBe("textBox");
  });

  test("preserves imported column breaks", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [
                    { type: "text", text: "Left column" },
                    { type: "break", breakType: "column" },
                    { type: "text", text: "Right column" },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const hardBreak = pmDoc.firstChild?.child(1);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(hardBreak?.type.name).toBe("hardBreak");
    expect(
      hardBreak ? expectHardBreakAttrs(hardBreak).breakType : undefined,
    ).toBe("column");
    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }
    const runContents = block.content.flatMap((content) =>
      content.type === "run" ? content.content : [],
    );
    expect(runContents).toContainEqual({ type: "break", breakType: "column" });
  });

  test("reports, and keeps, imported page-break text-box-only paragraphs", () => {
    const document = documentWithTextBoxParagraph({
      includeText: false,
      includePageBreak: true,
      textBoxCount: 2,
    });
    const details: (string | undefined)[] = [];

    const pmDoc = toProseDoc(document, {
      warn: ({ code, detail }) => {
        if (code === PARSE_WARNING_CODES.pageBreakProjectionApproximated)
          details.push(detail);
      },
    });

    expect(details).toContain(
      "A text-box anchor following an explicit page-break run is hosted by the paragraph's first part",
    );
    let pageBreaks = 0;
    pmDoc.descendants((node) => {
      if (node.type.name === "pageBreakRun" || node.type.name === "pageBreak")
        pageBreaks += 1;
    });
    expect(pageBreaks).toBeGreaterThan(0);
  });

  test("keeps page breaks before grouped standalone text boxes", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node(
        "textBox",
        { _docxPlacement: "standalone", _docxGroupId: "a" },
        [schema.node("paragraph", null, [schema.text("A")])],
      ),
      schema.node("pageBreak"),
      schema.node(
        "textBox",
        { _docxPlacement: "standalone", _docxGroupId: "a" },
        [schema.node("paragraph", null, [schema.text("B")])],
      ),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const firstBlock = document.package.document.content.at(0);
    const secondBlock = document.package.document.content.at(1);

    expect(document.package.document.content).toHaveLength(2);
    expect(firstBlock?.type).toBe("paragraph");
    expect(secondBlock?.type).toBe("paragraph");
    if (firstBlock?.type !== "paragraph" || secondBlock?.type !== "paragraph") {
      return;
    }
    expect(countShapes(firstBlock)).toBe(1);
    expect(paragraphHasPageBreakBeforeFirstShape(secondBlock)).toBe(true);
    expect(countShapes(secondBlock)).toBe(1);
  });

  test("does not merge adjacent standalone text boxes from different source paragraphs", () => {
    const pmDoc = schema.node("doc", null, [
      schema.node(
        "textBox",
        { _docxPlacement: "standalone", _docxGroupId: "a" },
        [schema.node("paragraph", null, [schema.text("A")])],
      ),
      schema.node(
        "textBox",
        { _docxPlacement: "standalone", _docxGroupId: "b" },
        [schema.node("paragraph", null, [schema.text("B")])],
      ),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });

    expect(document.package.document.content).toHaveLength(2);
    for (const block of document.package.document.content) {
      expect(block.type).toBe("paragraph");
      if (block.type === "paragraph") {
        expect(countShapes(block)).toBe(1);
      }
    }
  });

  test("preserves comment ranges added to selected text", () => {
    const commentMark = schema.mark("comment", { commentId: 123 });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("before "),
        schema.text("commented", [commentMark]),
        schema.text(" after"),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = document.package.document.content[0];

    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }

    // The reference is the comment's visible mark. A mark-only ProseMirror
    // document has none, so the model is completed with one after the range.
    expect(paragraph.content.map((content) => content.type)).toEqual([
      "run",
      "commentRangeStart",
      "run",
      "commentRangeEnd",
      "commentReference",
      "run",
    ]);

    const roundTripped = toProseDoc(document);
    const markedText = roundTripped.firstChild?.child(1);
    const comment = markedText?.marks.find(
      (mark) => mark.type.name === "comment",
    );

    expect(markedText?.text).toBe("commented");
    expect(comment?.attrs["commentId"]).toBe(123);
  });

  test("keeps one comment range across an interrupting tracked-change run (eigenpal/docx-editor#927)", () => {
    const commentMark = schema.mark("comment", { commentId: 17 });
    const insertionMark = schema.mark("insertion", {
      revisionId: 1,
      author: "Reviewer",
      date: "2026-06-20T00:00:00Z",
    });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("hello", [commentMark]),
        schema.text("XXX", [insertionMark]),
        schema.text("world", [commentMark]),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const paragraph = document.package.document.content[0];

    expect(paragraph?.type).toBe("paragraph");
    if (paragraph?.type !== "paragraph") {
      return;
    }

    // A single comment id must yield exactly one range; the tracked-change run
    // that drops the comment mark sits inside it, not between two ranges.
    expect(paragraph.content.map((content) => content.type)).toEqual([
      "commentRangeStart",
      "run",
      "insertion",
      "run",
      "commentRangeEnd",
      "commentReference",
    ]);

    const starts = paragraph.content.filter(
      (content) => content.type === "commentRangeStart",
    );
    const ends = paragraph.content.filter(
      (content) => content.type === "commentRangeEnd",
    );
    expect(starts).toHaveLength(1);
    expect(ends).toHaveLength(1);
    expect(starts[0]?.id).toBe(17);
    expect(ends[0]?.id).toBe(17);
  });

  test("preserves comment ranges across multiple paragraphs", () => {
    const commentMark = schema.mark("comment", { commentId: 456 });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("first ", [commentMark]),
        schema.text("paragraph", [commentMark]),
      ]),
      schema.node("paragraph", null, [
        schema.text("second ", [commentMark]),
        schema.text("paragraph", [commentMark]),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const roundTripped = toProseDoc(document);

    const markedTexts: string[] = [];
    roundTripped.descendants((node) => {
      if (
        node.isText &&
        node.marks.some(
          (mark) =>
            mark.type.name === "comment" && mark.attrs["commentId"] === 456,
        )
      ) {
        markedTexts.push(node.text ?? "");
      }
    });

    expect(markedTexts.join("")).toBe("first paragraphsecond paragraph");
  });

  test("preserves comment ranges inside table cells", () => {
    const commentMark = schema.mark("comment", { commentId: 789 });
    const pmDoc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [
              schema.text("cell one", [commentMark]),
            ]),
          ]),
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [
              schema.text("cell two", [commentMark]),
            ]),
          ]),
        ]),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const roundTripped = toProseDoc(document);

    const markedTexts: string[] = [];
    roundTripped.descendants((node) => {
      if (
        node.isText &&
        node.marks.some(
          (mark) =>
            mark.type.name === "comment" && mark.attrs["commentId"] === 789,
        )
      ) {
        markedTexts.push(node.text ?? "");
      }
    });

    expect(markedTexts).toEqual(["cell one", "cell two"]);
  });

  test("preserves comment ranges on hyperlinks", () => {
    const commentMark = schema.mark("comment", { commentId: 321 });
    const hyperlinkMark = schema.mark("hyperlink", {
      href: "https://stella.law",
    });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("before "),
        schema.text("linked", [hyperlinkMark, commentMark]),
        schema.text(" after"),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const roundTripped = toProseDoc(document);
    const markedText = roundTripped.firstChild?.child(1);
    const comment = markedText?.marks.find(
      (mark) => mark.type.name === "comment",
    );
    const hyperlink = markedText?.marks.find(
      (mark) => mark.type.name === "hyperlink",
    );

    expect(markedText?.text).toBe("linked");
    expect(comment?.attrs["commentId"]).toBe(321);
    expect(hyperlink?.attrs["href"]).toBe("https://stella.law");
  });

  test("keeps adjacent same-target hyperlinks with distinct relationship ids separate", () => {
    const firstLink = schema.mark("hyperlink", {
      href: "mailto:reviewer@example.test",
      rId: "rId1",
    });
    const secondLink = schema.mark("hyperlink", {
      href: "mailto:reviewer@example.test",
      rId: "rId2",
    });
    const pmDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("mailto:", [firstLink]),
        schema.text("reviewer@example.test", [secondLink]),
      ]),
    ]);

    const document = fromProseDoc(pmDoc, undefined, {
      stylesheetSource: { type: "package" },
    });
    const block = document.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }

    const hyperlinks = block.content.filter(
      (content) => content.type === "hyperlink",
    );
    expect(hyperlinks).toHaveLength(2);
    expect(hyperlinks.at(0)?.type === "hyperlink" && hyperlinks.at(0).rId).toBe(
      "rId1",
    );
    expect(hyperlinks.at(1)?.type === "hyperlink" && hyperlinks.at(1).rId).toBe(
      "rId2",
    );
  });

  test("keeps adjacent imported same-target hyperlinks separate", () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "hyperlink",
                  anchor: "br6",
                  children: [
                    { type: "run", content: [{ type: "text", text: "IV.1" }] },
                  ],
                },
                {
                  type: "hyperlink",
                  anchor: "br6",
                  children: [
                    { type: "run", content: [{ type: "text", text: " " }] },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const pmDoc = toProseDoc(document);
    const roundTripped = fromProseDoc(pmDoc, document, {
      stylesheetSource: { type: "package" },
    });
    const block = roundTripped.package.document.content.at(0);

    expect(block?.type).toBe("paragraph");
    if (block?.type !== "paragraph") {
      return;
    }

    const hyperlinks = block.content.filter(
      (content) => content.type === "hyperlink",
    );
    expect(hyperlinks).toHaveLength(2);
    expect(hyperlinks.map((hyperlink) => hyperlink.anchor)).toEqual([
      "br6",
      "br6",
    ]);
  });

  test("preserves ProseMirror addMark comments spanning block boundaries", () => {
    const commentId = 999;
    const commentMark = schema.mark("comment", { commentId });
    const initialDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("before")]),
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("cell one")]),
          ]),
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("cell two")]),
          ]),
        ]),
      ]),
      schema.node("paragraph", null, [schema.text("after")]),
    ]);
    const state = EditorState.create({ doc: initialDoc, schema });
    const docWithMark = state.tr.addMark(
      1,
      state.doc.content.size - 1,
      commentMark,
    ).doc;

    const document = fromProseDoc(docWithMark, undefined, {
      stylesheetSource: { type: "package" },
    });
    const roundTripped = toProseDoc(document);

    const markedTexts: string[] = [];
    roundTripped.descendants((node) => {
      if (
        node.isText &&
        node.marks.some(
          (mark) =>
            mark.type.name === "comment" &&
            mark.attrs["commentId"] === commentId,
        )
      ) {
        markedTexts.push(node.text ?? "");
      }
    });

    expect(markedTexts).toEqual(["before", "cell one", "cell two", "after"]);
  });
});

function paragraphStartsWithPageBreak(paragraph: Paragraph): boolean {
  const firstContent = paragraph.content.at(0);
  const firstRunContent =
    firstContent?.type === "run" ? firstContent.content.at(0) : undefined;
  return (
    firstRunContent?.type === "break" && firstRunContent.breakType === "page"
  );
}

function paragraphEndsWithPageBreak(paragraph: Paragraph): boolean {
  const lastContent = paragraph.content.at(-1);
  const lastRunContent =
    lastContent?.type === "run" ? lastContent.content.at(-1) : undefined;
  return (
    lastRunContent?.type === "break" && lastRunContent.breakType === "page"
  );
}

function paragraphHasPageBreakBeforeFirstShape(paragraph: Paragraph): boolean {
  let sawPageBreak = false;
  for (const content of paragraph.content) {
    if (content.type !== "run") {
      continue;
    }
    for (const runContent of content.content) {
      if (runContent.type === "break" && runContent.breakType === "page") {
        sawPageBreak = true;
      }
      if (runContent.type === "shape") {
        return sawPageBreak;
      }
    }
  }
  return false;
}

function paragraphText(block: Paragraph | Table | undefined): string {
  if (!block || block.type !== "paragraph") {
    return "";
  }
  return block.content
    .flatMap((content) =>
      content.type === "run"
        ? content.content.flatMap((runContent) =>
            runContent.type === "text" ? [runContent.text] : [],
          )
        : [],
    )
    .join("");
}

function paragraphInlineOrder(paragraph: Paragraph): string[] {
  return inlineContentOrder(paragraph.content);
}

function inlineContentOrder(content: readonly ParagraphContent[]): string[] {
  return content.flatMap((item) => {
    if (item.type === "inlineSdt") {
      return inlineContentOrder(item.content);
    }
    if (
      item.type === "insertion" ||
      item.type === "deletion" ||
      item.type === "moveFrom" ||
      item.type === "moveTo"
    ) {
      return inlineContentOrder(item.content);
    }
    if (item.type === "hyperlink") {
      return inlineContentOrder(item.children);
    }
    if (item.type === "inlineWrapper") {
      return inlineContentOrder(item.content);
    }
    if (item.type !== "run") {
      return [];
    }
    return item.content.flatMap((runContent) => {
      if (runContent.type === "text") {
        return [runContent.text];
      }
      if (
        runContent.type === "shape" &&
        runContent.shape.shapeType === "textBox"
      ) {
        return ["textBox"];
      }
      return [];
    });
  });
}

function findNodePosition(doc: PMNode, nodeType: string): number | undefined {
  let position: number | undefined;
  doc.descendants((node, nodePosition) => {
    if (node.type.name !== nodeType) {
      return true;
    }
    position = nodePosition;
    return false;
  });
  return position;
}

function expectTextBoxProjectionFixedPoint(
  actual: PMNode,
  expected: PMNode,
): void {
  expect(stableProjectionIdentity(actual)).toBe(
    stableProjectionIdentity(expected),
  );
}

function documentWithTextBoxParagraph({
  includeText,
  includePageBreak = false,
  textBoxCount = 1,
  emptyTextBoxContent = false,
  sectionProperties,
}: {
  includeText: boolean;
  includePageBreak?: boolean;
  textBoxCount?: number;
  emptyTextBoxContent?: boolean;
  sectionProperties?: Paragraph["sectionProperties"];
}): Document {
  const content: Paragraph["content"] = [];
  if (includePageBreak) {
    content.push({
      type: "run",
      content: [{ type: "break", breakType: "page" }],
    });
  }
  if (includeText) {
    content.push({
      type: "run",
      content: [{ type: "text", text: "Before" }],
    });
  }
  for (let index = 0; index < textBoxCount; index += 1) {
    content.push({
      type: "run",
      content: [
        {
          type: "shape",
          shape: {
            type: "shape",
            shapeType: "textBox",
            size: { width: 914_400, height: 457_200 },
            textBody: {
              content: emptyTextBoxContent
                ? []
                : [
                    {
                      type: "paragraph",
                      content: [
                        {
                          type: "run",
                          content: [{ type: "text", text: `Inside ${index}` }],
                        },
                      ],
                    },
                  ],
            },
          },
        },
      ],
    });
  }

  return {
    package: {
      document: {
        content: [{ type: "paragraph", content, sectionProperties }],
      },
    },
  };
}

function trackedRunWrapper(
  type: TrackedRunChange["type"],
  info: TrackedChangeInfo,
  content: TrackedRunChange["content"][number],
): TrackedRunChange {
  if (type === "insertion") {
    return { type, info, content: [content] };
  }
  if (type === "deletion") {
    return { type, info, content: [content] };
  }
  if (type === "moveFrom") {
    return { type, info, content: [content] };
  }
  return { type, info, content: [content] };
}

function cellWithText(text: string): TableCell {
  return {
    type: "tableCell",
    content: [
      {
        type: "paragraph",
        content: [{ type: "run", content: [{ type: "text", text }] }],
      },
    ],
  };
}

function firstShapeType(paragraph: Paragraph): string | undefined {
  return firstShapeContent(paragraph)?.shape.shapeType;
}

function firstShapeTextBody(paragraph: Paragraph) {
  return firstShapeContent(paragraph)?.shape.textBody;
}

function firstShapeContent(paragraph: Paragraph) {
  for (const content of paragraph.content) {
    if (content.type !== "run") {
      continue;
    }
    for (const runContent of content.content) {
      if (runContent.type === "shape") {
        return runContent;
      }
    }
  }
  return undefined;
}

function countShapes(paragraph: Paragraph): number {
  let count = 0;
  for (const content of paragraph.content) {
    if (content.type !== "run") {
      continue;
    }
    for (const runContent of content.content) {
      if (runContent.type === "shape") {
        count += 1;
      }
    }
  }
  return count;
}

function firstDescendant(node: PMNode, typeName: string): PMNode | undefined {
  let found: PMNode | undefined;
  node.descendants((child) => {
    if (child.type.name !== typeName) {
      return true;
    }
    found = child;
    return false;
  });
  return found;
}

function countDescendants(node: PMNode, typeName: string): number {
  let count = 0;
  node.descendants((child) => {
    if (child.type.name === typeName) {
      count += 1;
    }
  });
  return count;
}
