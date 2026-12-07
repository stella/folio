/**
 * A tracked join or deletion across a section break keeps the break until it
 * is accepted. Accepting it removes the break as the same edit made directly
 * does, so the section after it keeps the headers and footers it showed;
 * rejecting it gives the document back as it was.
 */
import { describe, expect, test } from "bun:test";

import type {
  BlockContent,
  Document,
  Paragraph,
  SectionProperties,
} from "../../model/document";
import { applyDocumentOps } from "../apply";
import { compileEditorIntent, type EditorIntent } from "../editorIntent";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const STAMP = { id: 100, author: "Reviewer", date: "2026-02-03T04:05:06Z" };
const NEW_IDS = {
  revision: Array.from({ length: 24 }, (_, index) => 101 + index),
};
const EVERY_REVISION = [STAMP.id, ...NEW_IDS.revision];

const PAGE = { pageWidth: 12240, pageHeight: 15840 } as const;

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

const reference = (type: "default" | "first" | "even", rId: string) => ({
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

/** Each section's properties, paragraph endpoints first, the final last. */
const sections = ({ package: { document: body } }: Document) => [
  ...body.content.flatMap((block) =>
    block.type === "paragraph" && block.sectionProperties !== undefined
      ? [block.sectionProperties]
      : [],
  ),
  body.finalSectionProperties,
];

const apply = (
  document: Document,
  ops: Parameters<typeof applyDocumentOps>[1],
) => {
  const applied = applyDocumentOps(document, ops);
  if (applied.isErr()) throw applied.error;
  return applied.value;
};

const direct = (document: Document, intent: EditorIntent) => {
  const compiled = compileEditorIntent(document, {
    intent,
    mode: { type: "editing" },
  });
  if (compiled.isErr()) throw compiled.error;
  return apply(document, compiled.value.ops).document;
};

const tracked = (document: Document, intent: EditorIntent) => {
  const compiled = compileEditorIntent(document, {
    intent,
    mode: { type: "suggesting", revision: STAMP, newIds: NEW_IDS },
  });
  if (compiled.isErr()) throw compiled.error;
  return apply(document, compiled.value.ops).document;
};

const resolve = (document: Document, decision: RevisionDecision) =>
  apply(document, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: EVERY_REVISION,
      decision,
    },
  ]);

const join = (survivor?: "first"): EditorIntent => ({
  type: "joinParagraphs",
  story: OP_STORIES.MAIN,
  blockId: "00000001",
  nextBlockId: "00000002",
  ...(survivor === undefined ? {} : { survivor }),
});

const FOLLOWING: SectionProperties = {
  sectionStart: "continuous",
  headerReferences: [reference("default", "rIdHeader2")],
};

const cases: {
  name: string;
  document: Document;
  intent: EditorIntent;
  expected: (SectionProperties | undefined)[];
}[] = [
  {
    name: "a join before the final section",
    document: documentOf(
      [
        paragraph("00000001", "First", {
          sectionStart: "nextPage",
          headerReferences: [reference("default", "rIdHeader1")],
          footerReferences: [reference("default", "rIdFooter1")],
        }),
        paragraph("00000002", "Second"),
      ],
      PAGE,
    ),
    intent: join(),
    expected: [
      {
        ...PAGE,
        headerReferences: [reference("default", "rIdHeader1")],
        footerReferences: [reference("default", "rIdFooter1")],
      },
    ],
  },
  {
    name: "a join before a section that states a type of its own",
    document: documentOf(
      [
        paragraph("00000001", "First", {
          headerReferences: [
            reference("default", "rIdHeader1"),
            reference("first", "rIdFirst1"),
          ],
        }),
        paragraph("00000002", "Second", FOLLOWING),
        paragraph("00000003", "Third"),
      ],
      PAGE,
    ),
    intent: join(),
    expected: [
      {
        ...FOLLOWING,
        headerReferences: [
          reference("default", "rIdHeader2"),
          reference("first", "rIdFirst1"),
        ],
      },
      PAGE,
    ],
  },
  {
    name: "a join that keeps the first paragraph",
    document: documentOf(
      [
        paragraph("00000001", "First", {
          footerReferences: [reference("default", "rIdFooter1")],
        }),
        paragraph("00000002", "Second", FOLLOWING),
        paragraph("00000003", "Third"),
      ],
      PAGE,
    ),
    intent: join("first"),
    expected: [
      { ...FOLLOWING, footerReferences: [reference("default", "rIdFooter1")] },
      PAGE,
    ],
  },
  {
    name: "a range deleted across the break",
    document: documentOf(
      [
        paragraph("00000001", "First", {
          headerReferences: [reference("even", "rIdEven1")],
        }),
        paragraph("00000002", "Second"),
      ],
      PAGE,
    ),
    intent: {
      type: "replaceText",
      from: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 2 },
      to: { story: OP_STORIES.MAIN, blockId: "00000002", offset: 3 },
      text: "",
    },
    expected: [{ ...PAGE, headerReferences: [reference("even", "rIdEven1")] }],
  },
];

describe.each(cases)("$name, made as a tracked change", (example) => {
  test("keeps the break and its references until a decision", () => {
    expect(sections(tracked(example.document, example.intent))).toEqual(
      sections(example.document),
    );
  });

  test("accepted, carries the references as the direct edit does", () => {
    const suggested = tracked(example.document, example.intent);
    const accepted = resolve(suggested, REVISION_DECISIONS.ACCEPT);
    expect(sections(accepted.document)).toEqual(example.expected);
    expect(sections(accepted.document)).toEqual(
      sections(direct(example.document, example.intent)),
    );
    // Undoing the acceptance gives the tracked change back exactly.
    expect(apply(accepted.document, accepted.inverse).document).toEqual(
      suggested,
    );
  });

  test("rejected, leaves every section as it was", () => {
    const rejected = resolve(
      tracked(example.document, example.intent),
      REVISION_DECISIONS.REJECT,
    );
    expect(sections(rejected.document)).toEqual(sections(example.document));
  });
});
