/**
 * Removing a section break joins its section into the next one, and the next
 * one keeps the headers and footers it showed: each `w:headerReference` and
 * `w:footerReference` type it took from the removed section moves to its own
 * `w:sectPr`, and a type it states stays its own.
 */
import { describe, expect, test } from "bun:test";

import type {
  BlockContent,
  Document,
  DocumentBody,
  Paragraph,
  SectionProperties,
} from "../../model/document";
import { applyDocumentOps } from "../apply";
import { compileEditorIntent } from "../editorIntent";
import { sectionReferenceCarry } from "../sectionReferenceCarry";
import { OP_STORIES } from "../types";

const paragraph = (
  paraId: string,
  text: string,
  sectionProperties?: SectionProperties,
): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
  ...(sectionProperties === undefined ? {} : { sectionProperties }),
});

const header = (type: "default" | "first" | "even", rId: string) => ({
  type,
  rId,
});

const documentOf = (
  content: BlockContent[],
  finalSectionProperties?: SectionProperties,
): Document => ({
  package: {
    document: {
      content,
      ...(finalSectionProperties === undefined
        ? {}
        : { finalSectionProperties }),
    },
  },
});

/** Delete at the end of `blockId`: its mark, and the break it ends, go. */
const joinAt = (
  document: Document,
  blockId: string,
  nextBlockId: string,
  survivor?: "first",
) => {
  const compiled = compileEditorIntent(document, {
    intent: {
      type: "joinParagraphs",
      story: OP_STORIES.MAIN,
      blockId,
      nextBlockId,
      ...(survivor === undefined ? {} : { survivor }),
    },
    mode: { type: "editing" },
  });
  if (compiled.isErr()) throw compiled.error;
  const applied = applyDocumentOps(document, compiled.value.ops);
  if (applied.isErr()) throw applied.error;
  const undone = applyDocumentOps(
    applied.value.document,
    applied.value.inverse,
  );
  if (undone.isErr()) throw undone.error;
  return { after: applied.value.document, undone: undone.value.document };
};

/** Each section's properties, paragraph endpoints first, the final last. */
const sections = ({ package: { document: body } }: Document) => [
  ...body.content.flatMap((block) =>
    block.type === "paragraph" && block.sectionProperties !== undefined
      ? [block.sectionProperties]
      : [],
  ),
  body.finalSectionProperties,
];

const PAGE = { pageWidth: 12240, pageHeight: 15840 } as const;

describe("removing a section break by joining across it", () => {
  test("the final section takes the references it took from the removed section", () => {
    const document = documentOf(
      [
        paragraph("00000001", "First", {
          sectionStart: "nextPage",
          headerReferences: [header("default", "rIdHeader1")],
          footerReferences: [header("default", "rIdFooter1")],
        }),
        paragraph("00000002", "Second"),
      ],
      PAGE,
    );
    const { after, undone } = joinAt(document, "00000001", "00000002");
    expect(sections(after)).toEqual([
      {
        ...PAGE,
        headerReferences: [header("default", "rIdHeader1")],
        footerReferences: [header("default", "rIdFooter1")],
      },
    ]);
    expect(undone).toEqual(document);
  });

  test("a type the following section states stays its own; the others move", () => {
    const following: SectionProperties = {
      sectionStart: "continuous",
      headerReferences: [header("default", "rIdHeader2")],
    };
    const document = documentOf(
      [
        paragraph("00000001", "First", {
          headerReferences: [
            header("default", "rIdHeader1"),
            header("first", "rIdFirst1"),
          ],
          footerReferences: [header("default", "rIdFooter1")],
        }),
        paragraph("00000002", "Second", following),
        paragraph("00000003", "Third"),
      ],
      PAGE,
    );
    const { after, undone } = joinAt(document, "00000001", "00000002");
    expect(sections(after)).toEqual([
      {
        ...following,
        headerReferences: [
          header("default", "rIdHeader2"),
          header("first", "rIdFirst1"),
        ],
        footerReferences: [header("default", "rIdFooter1")],
      },
      PAGE,
    ]);
    expect(undone).toEqual(document);
  });

  test("a join that keeps the first paragraph keeps the references too", () => {
    const following: SectionProperties = {
      sectionStart: "continuous",
      headerReferences: [header("default", "rIdHeader2")],
    };
    const document = documentOf(
      [
        paragraph("00000001", "First", {
          footerReferences: [header("default", "rIdFooter1")],
        }),
        paragraph("00000002", "Second", following),
        paragraph("00000003", "Third"),
      ],
      PAGE,
    );
    const { after, undone } = joinAt(document, "00000001", "00000002", "first");
    expect(sections(after)).toEqual([
      { ...following, footerReferences: [header("default", "rIdFooter1")] },
      PAGE,
    ]);
    expect(undone).toEqual(document);
  });

  test("a following section that states every type is left as it is", () => {
    const final: SectionProperties = {
      ...PAGE,
      headerReferences: [header("default", "rIdHeader2")],
      footerReferences: [header("default", "rIdFooter2")],
    };
    const document = documentOf(
      [
        paragraph("00000001", "First", {
          headerReferences: [header("default", "rIdHeader1")],
          footerReferences: [header("default", "rIdFooter1")],
        }),
        paragraph("00000002", "Second"),
      ],
      final,
    );
    expect(sections(joinAt(document, "00000001", "00000002").after)).toEqual([
      final,
    ]);
  });

  test("a body without its own final properties gains one holding the references", () => {
    const document = documentOf([
      paragraph("00000001", "First", {
        headerReferences: [header("even", "rIdEven1")],
      }),
      paragraph("00000002", "Second"),
    ]);
    const { after, undone } = joinAt(document, "00000001", "00000002");
    expect(sections(after)).toEqual([
      { headerReferences: [header("even", "rIdEven1")] },
    ]);
    expect(undone).toEqual(document);
  });
});

test("deleting a range across a section break carries the references too", () => {
  const document = documentOf(
    [
      paragraph("00000001", "First", {
        headerReferences: [header("default", "rIdHeader1")],
      }),
      paragraph("00000002", "Second"),
    ],
    PAGE,
  );
  const compiled = compileEditorIntent(document, {
    intent: {
      type: "replaceText",
      from: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 2 },
      to: { story: OP_STORIES.MAIN, blockId: "00000002", offset: 3 },
      text: "",
    },
    mode: { type: "editing" },
  });
  if (compiled.isErr()) throw compiled.error;
  const applied = applyDocumentOps(document, compiled.value.ops);
  if (applied.isErr()) throw applied.error;
  expect(sections(applied.value.document)).toEqual([
    { ...PAGE, headerReferences: [header("default", "rIdHeader1")] },
  ]);
});

test("deleting the paragraph that ends a section carries the references too", () => {
  const document = documentOf(
    [
      paragraph("00000001", "First"),
      paragraph("00000002", "Second", {
        headerReferences: [header("default", "rIdHeader1")],
        footerReferences: [header("first", "rIdFooter1")],
      }),
      paragraph("00000003", "Third"),
    ],
    { ...PAGE, headerReferences: [header("default", "rIdHeader3")] },
  );
  const compiled = compileEditorIntent(document, {
    intent: {
      type: "deleteParagraphs",
      story: OP_STORIES.MAIN,
      blockIds: ["00000002"],
    },
    mode: { type: "editing" },
  });
  if (compiled.isErr()) throw compiled.error;
  const applied = applyDocumentOps(document, compiled.value.ops);
  if (applied.isErr()) throw applied.error;
  expect(sections(applied.value.document)).toEqual([
    {
      ...PAGE,
      headerReferences: [header("default", "rIdHeader3")],
      footerReferences: [header("first", "rIdFooter1")],
    },
  ]);
  const undone = applyDocumentOps(
    applied.value.document,
    applied.value.inverse,
  );
  if (undone.isErr()) throw undone.error;
  expect(undone.value.document).toEqual(document);
});

describe("sectionReferenceCarry", () => {
  const bodyOf = (
    content: BlockContent[],
    finalSectionProperties?: SectionProperties,
  ): DocumentBody =>
    documentOf(content, finalSectionProperties).package.document;

  test("breaks removed in a row pass the nearest stated reference on", () => {
    const before = bodyOf(
      [
        paragraph("00000001", "A", {
          headerReferences: [
            header("default", "rIdHeaderA"),
            header("first", "rIdFirstA"),
          ],
        }),
        paragraph("00000002", "B", {
          headerReferences: [header("default", "rIdHeaderB")],
        }),
        paragraph("00000003", "C"),
      ],
      PAGE,
    );
    const after = bodyOf([paragraph("00000003", "ABC")], PAGE);
    expect(sectionReferenceCarry({ before, after })).toEqual([
      {
        type: "setSectionEndpoint",
        endpoint: { type: "final" },
        expected: { type: "present", value: PAGE },
        properties: {
          type: "present",
          value: {
            ...PAGE,
            headerReferences: [
              header("default", "rIdHeaderB"),
              header("first", "rIdFirstA"),
            ],
          },
        },
      },
    ]);
  });

  test("an edit that changes a remaining section carries nothing", () => {
    const before = bodyOf(
      [
        paragraph("00000001", "A", {
          headerReferences: [header("default", "rIdHeaderA")],
        }),
        paragraph("00000002", "B"),
      ],
      PAGE,
    );
    const after = bodyOf([paragraph("00000002", "AB")], {
      ...PAGE,
      sectionStart: "continuous",
    });
    expect(sectionReferenceCarry({ before, after })).toEqual([]);
  });

  test("a removal is read on the paragraphs that ended the sections", () => {
    const plain: SectionProperties = { sectionStart: "nextPage" };
    const before = bodyOf(
      [
        paragraph("00000001", "A", plain),
        paragraph("00000002", "B", {
          ...plain,
          footerReferences: [header("default", "rIdFooterB")],
        }),
        paragraph("00000003", "C", plain),
        paragraph("00000004", "D"),
      ],
      PAGE,
    );
    const after = bodyOf(
      [paragraph("00000003", "ABC", plain), paragraph("00000004", "D")],
      PAGE,
    );
    expect(sectionReferenceCarry({ before, after })).toEqual([
      {
        type: "setSectionEndpoint",
        endpoint: { type: "paragraph", blockId: "00000003" },
        expected: { type: "present", value: plain },
        properties: {
          type: "present",
          value: {
            ...plain,
            footerReferences: [header("default", "rIdFooterB")],
          },
        },
      },
    ]);
  });

  test("an edit that removes no section carries nothing", () => {
    const before = bodyOf(
      [
        paragraph("00000001", "A", {
          headerReferences: [header("default", "rIdHeaderA")],
        }),
        paragraph("00000002", "B"),
      ],
      PAGE,
    );
    expect(sectionReferenceCarry({ before, after: before })).toEqual([]);
  });
});
