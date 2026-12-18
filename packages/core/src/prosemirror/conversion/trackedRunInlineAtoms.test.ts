import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  requireMarkType,
  requireNodeType,
} from "../../../../../test/schemaTypes";
import { FolioDocxReviewer } from "../../ai-edits/headless";
import { createDocx } from "../../docx/rezip";
import type {
  Document,
  RunContent,
  SimpleField,
  TextFormatting,
  TrackedRunChange,
} from "../../types/document";
import { createEmptyDocument } from "../../utils/createDocument";
import { schema } from "../schema";
import { TRACKED_RUN_INLINE_ATOM_DISPOSITIONS } from "../trackedRunInlineAtoms";
import { fromProseDoc } from "./fromProseDoc";
import { toProseDoc } from "./toProseDoc";

const REVISION_INFO = {
  id: 91,
  author: "Reviewer",
  date: "2026-09-09T00:00:00.000Z",
} as const;

const FORMATTED_RUN = {
  underline: { style: "single" },
} as const satisfies TextFormatting;

type AtomFixture = {
  name: string;
  content: RunContent;
  xmlTag: "br" | "tab";
  xmlAttribute?: string;
};

const ATOM_FIXTURES = [
  {
    name: "hard break",
    content: { type: "break", breakType: "textWrapping" },
    xmlTag: "br",
  },
  {
    name: "page break",
    content: { type: "break", breakType: "page" },
    xmlTag: "br",
    xmlAttribute: 'w:type="page"',
  },
  {
    name: "tab",
    content: { type: "tab" },
    xmlTag: "tab",
  },
] as const satisfies readonly AtomFixture[];

const withMainContent = (
  content: Document["package"]["document"]["content"],
): Document => {
  const document = createEmptyDocument();
  return {
    ...document,
    package: {
      ...document.package,
      document: {
        ...document.package.document,
        content,
      },
    },
  };
};

const reviewedAtomDocument = (
  atom: RunContent,
  type: "insertion" | "deletion",
): Document => {
  const change: TrackedRunChange = {
    type,
    info: REVISION_INFO,
    content: [{ type: "run", formatting: FORMATTED_RUN, content: [atom] }],
  };
  return withMainContent([{ type: "paragraph", content: [change] }]);
};

const unreviewedAtomDocument = (
  atom: RunContent,
  formatting?: TextFormatting,
): Document =>
  withMainContent([
    {
      type: "paragraph",
      content: [
        {
          type: "run",
          ...(formatting ? { formatting } : {}),
          content: [atom],
        },
      ],
    },
  ]);

const reviewedFieldDocument = (
  field: SimpleField,
  type: "insertion" | "deletion",
): Document =>
  withMainContent([
    {
      type: "paragraph",
      content: [
        {
          type,
          info: REVISION_INFO,
          content: [field],
        },
      ],
    },
  ]);

const documentXml = async (buffer: ArrayBuffer): Promise<string> => {
  const zip = await ZipArchive.read(buffer);
  const part = zip.entry("word/document.xml");
  if (!part) {
    throw new Error("missing word/document.xml");
  }
  return part.text();
};

const elementCount = (xml: string, tag: AtomFixture["xmlTag"]): number =>
  xml.match(new RegExp(`<w:${tag}(?:[\\s/>])`, "gu"))?.length ?? 0;

const fieldBeginCount = (xml: string): number =>
  xml.match(/<w:fldChar w:fldCharType="begin"(?:\s[^>]*)?\/>/gu)?.length ?? 0;

const hasUnderline = (xml: string): boolean => /<w:u(?:[\s/>])/u.test(xml);

const roundTripThroughEditorModel = (
  document: Document,
): Promise<ArrayBuffer> =>
  createDocx(
    fromProseDoc(toProseDoc(document), document, {
      stylesheetSource: { type: "package" },
    }),
  );

const resolveAll = async (
  buffer: ArrayBuffer,
  {
    decision,
    type,
    text = "",
  }: {
    decision: "accept" | "reject";
    type: "insertion" | "deletion";
    text?: string;
  },
): Promise<ArrayBuffer> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
  expect(reviewer.getChanges()).toEqual([
    expect.objectContaining({
      id: REVISION_INFO.id,
      type,
      text,
    }),
  ]);
  expect(
    (decision === "accept" ? reviewer.acceptAll() : reviewer.rejectAll())
      .resolved,
  ).toBe(1);
  const resolved = await reviewer.toBuffer();
  const reopened = await FolioDocxReviewer.fromBuffer(resolved);
  expect(reopened.getChanges()).toHaveLength(0);
  return resolved;
};

describe("tracked run inline atom ownership", () => {
  // The previous atom generator covered visible breaks/tabs only. Cached
  // pagination marks also occupy a source run and must retain every revision
  // kind through the editor-model fixed point.
  test.each(["insertion", "deletion", "moveFrom", "moveTo"] as const)(
    "retains %s ownership of a zero-text cached pagination mark",
    async (type) => {
      const source = withMainContent([
        {
          type: "paragraph",
          content: [
            { type: "run", content: [{ type: "text", text: "A" }] },
            {
              type,
              info: REVISION_INFO,
              content: [
                { type: "run", content: [{ type: "renderedPageBreak" }] },
              ],
            },
            { type: "run", content: [{ type: "text", text: "B" }] },
          ],
        },
      ]);
      const projected = toProseDoc(source);
      const marks: string[] = [];
      projected.descendants((node) => {
        if (node.type.name === "renderedPageBreak") {
          for (const mark of node.marks) marks.push(mark.type.name);
        }
      });
      const markNames = {
        insertion: "insertion",
        deletion: "deletion",
        moveFrom: "deletion",
        moveTo: "insertion",
      } as const satisfies Record<TrackedRunChange["type"], string>;
      expect(marks).toContain(markNames[type]);
      const roundTrip = fromProseDoc(projected, source, {
        stylesheetSource: { type: "package" },
      });
      const paragraph = roundTrip.package.document.content.at(0);
      expect(paragraph?.type).toBe("paragraph");
      if (paragraph?.type !== "paragraph")
        throw new TypeError("Paragraph projection is missing");
      expect(paragraph.content).toContainEqual({
        type,
        info: REVISION_INFO,
        content: [{ type: "run", content: [{ type: "renderedPageBreak" }] }],
      });
      const xml = await documentXml(await createDocx(roundTrip));
      const tags = {
        insertion: "ins",
        deletion: "del",
        moveFrom: "moveFrom",
        moveTo: "moveTo",
      } as const satisfies Record<TrackedRunChange["type"], string>;
      const tag = tags[type];
      expect(xml).toMatch(
        new RegExp(
          `<w:${tag}\\b[^>]*>[\\s\\S]*?<w:lastRenderedPageBreak\\s*/>[\\s\\S]*?</w:${tag}>`,
          "u",
        ),
      );
    },
  );
  test("classifies every inline atom exposed by the editor schema", () => {
    const schemaAtoms = Object.values(schema.nodes)
      .filter((node) => node.isInline && node.isAtom)
      .map(({ name }) => name)
      .toSorted();

    expect(
      Object.keys(TRACKED_RUN_INLINE_ATOM_DISPOSITIONS).toSorted(),
    ).toEqual(schemaAtoms);

    expect(
      schema.nodes["paragraph"]!.allowsMarkType(schema.marks["insertion"]!),
    ).toBe(true);
    expect(
      schema.nodes["paragraph"]!.allowsMarkType(schema.marks["deletion"]!),
    ).toBe(true);
    // A leaf's mark set governs its nonexistent child content, not marks on the
    // inline leaf itself. The enclosing paragraph owns that validity decision.
    for (const name of ["hardBreak", "tab"] as const) {
      expect(
        requireNodeType(schema, name).allowsMarkType(
          requireMarkType(schema, "insertion"),
        ),
      ).toBe(false);
      expect(
        requireNodeType(schema, name).allowsMarkType(
          requireMarkType(schema, "deletion"),
        ),
      ).toBe(false);
    }
    expect(TRACKED_RUN_INLINE_ATOM_DISPOSITIONS.field).toBe("field-carrier");
    expect(TRACKED_RUN_INLINE_ATOM_DISPOSITIONS.pageBreakRun).toBe(
      "page-break-carrier",
    );
    expect(
      schema.nodes["field"]!.allowsMarkType(schema.marks["insertion"]!),
    ).toBe(false);
    expect(
      schema.nodes["field"]!.allowsMarkType(schema.marks["deletion"]!),
    ).toBe(false);
  });

  for (const { name, content, xmlTag, xmlAttribute } of ATOM_FIXTURES) {
    test(`accepts and rejects a formatted tracked ${name} after serialize and reopen`, async () => {
      for (const type of ["insertion", "deletion"] as const) {
        const pending = await createDocx(reviewedAtomDocument(content, type));
        const pendingXml = await documentXml(pending);
        expect(elementCount(pendingXml, xmlTag)).toBe(1);
        if (xmlAttribute) {
          expect(pendingXml).toContain(xmlAttribute);
        }
        expect(pendingXml).toContain(
          `<w:${type === "insertion" ? "ins" : "del"} `,
        );
        expect(hasUnderline(pendingXml)).toBe(true);

        const acceptedXml = await documentXml(
          await resolveAll(pending, { decision: "accept", type }),
        );
        const rejectedXml = await documentXml(
          await resolveAll(pending, { decision: "reject", type }),
        );
        expect(elementCount(acceptedXml, xmlTag)).toBe(
          type === "insertion" ? 1 : 0,
        );
        expect(elementCount(rejectedXml, xmlTag)).toBe(
          type === "deletion" ? 1 : 0,
        );
      }
    });

    test(`keeps an unresolved tracked ${name} through the editor model`, async () => {
      for (const type of ["insertion", "deletion"] as const) {
        const pending = await roundTripThroughEditorModel(
          reviewedAtomDocument(content, type),
        );
        const pendingXml = await documentXml(pending);

        expect(elementCount(pendingXml, xmlTag)).toBe(1);
        if (xmlAttribute) {
          expect(pendingXml).toContain(xmlAttribute);
        }
        expect(pendingXml).toContain(
          `<w:${type === "insertion" ? "ins" : "del"} `,
        );

        const reopened = await FolioDocxReviewer.fromBuffer(pending);
        expect(reopened.getChanges()).toEqual([
          expect.objectContaining({ id: REVISION_INFO.id, type, text: "" }),
        ]);
      }
    });

    test(`keeps unmarked and formatted ${name} runs through a no-edit save`, async () => {
      for (const formatting of [undefined, FORMATTED_RUN]) {
        const original = await createDocx(
          unreviewedAtomDocument(content, formatting),
        );
        const reviewer = await FolioDocxReviewer.fromBuffer(original);
        expect(reviewer.getChanges()).toHaveLength(0);
        const savedXml = await documentXml(await reviewer.toBuffer());
        expect(elementCount(savedXml, xmlTag)).toBe(1);
        if (xmlAttribute) {
          expect(savedXml).toContain(xmlAttribute);
        }
        expect(hasUnderline(savedXml)).toBe(formatting !== undefined);
        expect(savedXml).not.toMatch(/<w:(?:ins|del)\b/u);
      }
    });
  }

  test("resolves the leaf-field carrier exception after serialize and reopen", async () => {
    const pending = await createDocx(
      reviewedFieldDocument(
        {
          type: "simpleField",
          instruction: " PAGE ",
          fieldType: "PAGE",
          content: [{ type: "run", content: [{ type: "text", text: "1" }] }],
        },
        "deletion",
      ),
    );

    const pendingXml = await documentXml(pending);
    expect(pendingXml).not.toContain("<w:fldSimple");
    expect(fieldBeginCount(pendingXml)).toBe(1);
    expect(
      fieldBeginCount(
        await documentXml(
          await resolveAll(pending, {
            decision: "accept",
            type: "deletion",
            text: "1",
          }),
        ),
      ),
    ).toBe(0);
    expect(
      fieldBeginCount(
        await documentXml(
          await resolveAll(pending, {
            decision: "reject",
            type: "deletion",
            text: "1",
          }),
        ),
      ),
    ).toBe(1);
  });

  test("resolves tracked display math after an editor-model round trip", async () => {
    const mathXml =
      "<m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>";
    const document = withMainContent([
      {
        type: "paragraph",
        content: [
          {
            type: "deletion",
            info: REVISION_INFO,
            content: [
              {
                type: "mathEquation",
                display: "block",
                ommlXml: mathXml,
                plainText: "x",
              },
            ],
          },
        ],
      },
    ]);

    const pending = await roundTripThroughEditorModel(document);
    const pendingXml = await documentXml(pending);
    expect(pendingXml).toContain(`<w:del `);
    expect(pendingXml).toContain(mathXml);

    const acceptedXml = await documentXml(
      await resolveAll(pending, { decision: "accept", type: "deletion" }),
    );
    expect(acceptedXml).not.toContain("<m:oMathPara");

    const rejectedXml = await documentXml(
      await resolveAll(pending, { decision: "reject", type: "deletion" }),
    );
    expect(rejectedXml).toContain(mathXml);
  });

  test("preserves tracked and untracked hyperlink field results", async () => {
    const field: SimpleField = {
      type: "simpleField",
      instruction: " REF field-link \\h ",
      fieldType: "REF",
      content: [
        {
          type: "hyperlink",
          anchor: "field-link",
          children: [
            { type: "run", content: [{ type: "text", text: "Field value" }] },
          ],
        },
      ],
    };

    const tracked = await createDocx(reviewedFieldDocument(field, "insertion"));
    const trackedXml = await documentXml(tracked);
    expect(trackedXml).not.toContain("<w:fldSimple");
    expect(trackedXml).toContain('<w:hyperlink w:anchor="field-link"><w:ins ');
    const pending = await roundTripThroughEditorModel(
      reviewedFieldDocument(field, "insertion"),
    );
    expect(await documentXml(pending)).toContain("Field value");

    const untracked = await createDocx(
      withMainContent([{ type: "paragraph", content: [field] }]),
    );
    const reviewer = await FolioDocxReviewer.fromBuffer(untracked);
    expect(reviewer.getChanges()).toHaveLength(0);
    const savedXml = await documentXml(await reviewer.toBuffer());
    expect(savedXml).toContain('<w:fldSimple w:instr=" REF field-link \\h ">');
    expect(savedXml).toContain('<w:hyperlink w:anchor="field-link">');
  });
});
