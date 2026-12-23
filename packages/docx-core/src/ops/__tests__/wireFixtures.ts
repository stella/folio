import { panic } from "better-result";
/** Pure wire-fixture construction, shared by snapshot tests and generation. */
import path from "node:path";

import { fixtureRelationshipId } from "../../../../../test/relationshipId";
import type {
  BlockContent,
  Document,
  Image,
  Paragraph,
  SdtProperties,
  Table,
  TableRow,
} from "../../model/document";
import { type AppliedDocumentOp, applyDocumentOp } from "../apply";
import {
  captureSectionView,
  captureSectionViewState,
  storyParagraphs,
} from "../blocks";
import {
  compileEditorIntent,
  createEditorIntentIdAllocator,
} from "../editorIntent";
import type { EditorIntent } from "../editorIntent";
import { cloneModel } from "../modelClone";
import { packageResourcesOpOf } from "../packageResources";
import { captureStoryParts } from "../storyLifecycle";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type DocumentOpEnvelope,
  OP_STORIES,
  PROPERTY_REVIEW_POLICIES,
  REVISION_DECISIONS,
  SECTION_BOUNDARY_POLICIES,
  type StoryParts,
  toOpEnvelope,
} from "../types";

export const wireFixturePath = path.join(
  import.meta.dir,
  "__fixtures__",
  `ops-v${DOCUMENT_OP_SCHEMA_VERSION}.json`,
);

const stamp = (id: number) => ({
  id,
  author: "Reviewer",
  date: "2026-02-03T04:05:06Z",
  initials: "R",
});

const at = (blockId: string, offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId,
  offset,
});

const first: Paragraph = {
  type: "paragraph",
  paraId: "00000001",
  formatting: { alignment: "center" },
  preservedAttributes: [{ name: "rsidR", value: "00A1B2C3" }],
  content: [
    {
      type: "run",
      formatting: { bold: true },
      content: [{ type: "text", text: "Alpha " }],
    },
    { type: "bookmarkStart", id: 1, name: "_Ref1" },
    {
      type: "insertion",
      info: { id: 5, author: "A", date: "2026-01-02T03:04:05Z" },
      content: [{ type: "run", content: [{ type: "text", text: "beta" }] }],
    },
    { type: "bookmarkEnd", id: 1 },
    {
      type: "run",
      content: [{ type: "text", text: " gamma" }, { type: "tab" }],
    },
  ],
};

const second: Paragraph = {
  type: "paragraph",
  paraId: "00000002",
  content: [{ type: "run", content: [{ type: "text", text: "Delta" }] }],
};

const document: Document = {
  package: { document: { content: [first, second] } },
};

/** Each operation, applied in turn to what the previous one produced. */
const OPS: readonly DocumentOp[] = [
  packageResourcesOpOf({
    before: document,
    after: {
      ...document,
      package: {
        ...document.package,
        media: new Map([
          [
            "word/media/clipboard.png",
            {
              path: "word/media/clipboard.png",
              mimeType: "image/png",
              data: Uint8Array.from([137, 80, 78, 71]).buffer,
            },
          ],
        ]),
      },
    },
  }),
  {
    type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
    comment: {
      id: 400,
      author: "Reviewer",
      initials: undefined,
      content: [
        {
          type: "paragraph",
          paraId: "00001000",
          content: [
            { type: "run", content: [{ type: "text", text: "Comment" }] },
          ],
        },
      ],
    },
    anchor: { kind: "point", at: at("00000001", 0) },
  },
  {
    type: DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT,
    id: 400,
    content: [
      {
        type: "paragraph",
        paraId: "00001000",
        content: [{ type: "run", content: [{ type: "text", text: "Edited" }] }],
      },
    ],
    patch: { date: "2026-02-03T04:05:06Z" },
  },
  {
    type: DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION,
    id: 400,
    status: "resolved",
  },
  { type: DOCUMENT_OP_TYPES.DELETE_COMMENT, id: 400, scope: "thread" },
  {
    type: DOCUMENT_OP_TYPES.CREATE_NUMBERING_INSTANCE,
    abstractNum: {
      abstractNumId: 7,
      levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "%1." }],
    },
    num: { numId: 7, abstractNumId: 7 },
  },
  {
    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
    story: OP_STORIES.MAIN,
    at: { type: "before", blockId: "00000001" },
    blocks: [{ type: "paragraph", paraId: "0000000D", content: [] }],
  },
  {
    type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
    story: OP_STORIES.MAIN,
    blockIds: ["0000000D"],
    revision: stamp(81),
  },
  {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [81],
    decision: REVISION_DECISIONS.ACCEPT,
  },
  {
    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
    story: OP_STORIES.MAIN,
    at: { type: "before", blockId: "00000001" },
    blocks: [{ type: "paragraph", paraId: "0000000C", content: [] }],
    revision: stamp(80),
  },
  {
    type: DOCUMENT_OP_TYPES.SET_REVISION_INFO,
    story: OP_STORIES.MAIN,
    infos: [{ id: 80, author: "Adopter", date: "2026-02-02T00:00:00Z" }],
  },
  {
    type: DOCUMENT_OP_TYPES.INSERT_TEXT,
    at: at("00000001", 3),
    text: "X",
    runProps: { italic: true },
  },
  {
    type: DOCUMENT_OP_TYPES.DELETE_RANGE,
    from: at("00000001", 5),
    to: at("00000001", 9),
  },
  { type: DOCUMENT_OP_TYPES.SPLIT_INLINE, at: at("00000002", 2), depth: 2 },
  { type: DOCUMENT_OP_TYPES.JOIN_INLINE, at: at("00000002", 2), depth: 2 },
  {
    type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
    from: at("00000002", 1),
    to: at("00000002", 3),
    patch: { bold: true, italic: null },
  },
  {
    type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
    story: OP_STORIES.MAIN,
    blockId: "00000002",
    patch: { alignment: "end" },
  },
  {
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: at("00000001", 6),
    newBlockId: "0000000A",
    newIds: { revision: [50] },
  },
  {
    type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    nextBlockId: "00000002",
  },
  {
    type: DOCUMENT_OP_TYPES.INSERT_TEXT,
    at: at("0000000A", 1),
    text: "Y",
    runProps: "inherit",
    newIds: { revision: [61] },
    revision: stamp(60),
  },
  {
    type: DOCUMENT_OP_TYPES.DELETE_RANGE,
    from: at("0000000A", 3),
    to: at("0000000A", 5),
    newIds: { revision: [63, 64] },
    revision: stamp(62),
  },
  {
    type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
    from: at("00000002", 0),
    to: at("00000002", 2),
    patch: { underline: { style: "single" } },
    newIds: { revision: [66, 67] },
    revision: stamp(65),
  },
  {
    type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
    story: OP_STORIES.MAIN,
    blockId: "00000002",
    patch: { keepNext: true },
    revision: stamp(68),
  },
  {
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: at("0000000A", 2),
    newBlockId: "0000000B",
    newIds: { revision: [70, 71] },
    revision: stamp(69),
  },
  {
    type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
    story: OP_STORIES.MAIN,
    blockId: "0000000A",
    nextBlockId: "00000002",
    newIds: { revision: [73] },
    revision: stamp(72),
  },
  {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [60, 62, 65, 68],
    decision: REVISION_DECISIONS.ACCEPT,
  },
  {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [69, 72],
    decision: REVISION_DECISIONS.REJECT,
  },
  {
    type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
    endpoint: { type: "paragraph", blockId: "00000002" },
    properties: { type: "present", value: { pageWidth: 12_240 } },
  },
];

type LifecycleWireCase = {
  op: DocumentOp;
  before: Document;
  edit: AppliedDocumentOp;
  wireInverse: readonly DocumentOp[];
};
type NoteRemovalWireRestoreOptions = { before: Document; after: Document };
/** The schema-14 specimen keeps its combined body/note shape independently of producer decomposition. */
const noteRemovalWireRestore = ({
  before,
  after,
}: NoteRemovalWireRestoreOptions) => {
  const owned = {
    body: { content: null },
    footnotes: null,
  } as const satisfies StoryParts;
  return {
    type: DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS,
    expected: captureStoryParts(after, owned),
    parts: captureStoryParts(before, owned),
  } as const satisfies DocumentOp;
};

export const lifecycleWireCases = () => {
  const lifecycleOps = [
    {
      type: DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER,
      sectionIndex: 0,
      story: { kind: "footer", rId: "rIdFooter" },
      referenceType: "first",
      content: [{ type: "paragraph", paraId: "000000A1", content: [] }],
    },
    {
      type: DOCUMENT_OP_TYPES.SET_SECTION_PROPS,
      sectionIndex: 0,
      patch: { footnotePr: { numStart: 2 } },
    },
    {
      type: DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER,
      sectionIndex: 0,
      story: { kind: "footer", rId: "rIdFooter" },
      referenceType: "first",
    },
    {
      type: DOCUMENT_OP_TYPES.ADD_NOTE,
      at: at("00000002", 0),
      note: {
        type: "footnote",
        id: 1,
        content: [{ type: "paragraph", paraId: "000000A2", content: [] }],
      },
    },
    {
      type: DOCUMENT_OP_TYPES.REMOVE_NOTE,
      at: at("00000002", 0),
      story: { kind: "footnote", id: 1 },
    },
  ] as const satisfies readonly DocumentOp[];
  let current: Document = { package: { document: { content: [second] } } };
  const cases: LifecycleWireCase[] = [];
  for (const op of lifecycleOps) {
    const edit = applyDocumentOp(current, op).unwrap();
    const wireInverse =
      op.type === DOCUMENT_OP_TYPES.REMOVE_NOTE
        ? [noteRemovalWireRestore({ before: current, after: edit.document })]
        : edit.inverse;
    cases.push({ op, before: current, edit, wireInverse });
    current = edit.document;
  }
  return cases;
};

/** A block content control the source leaves empty, as the first block. */
const emptyControlFirst = {
  package: {
    document: {
      content: [
        { type: "blockSdt", properties: { sdtType: "richText" }, content: [] },
        second,
      ],
    },
  },
} satisfies Document;

/**
 * Actual table-side and list-start compiler output and its exact
 * empty-replacement inverse.
 */
export const tableBoundaryWireCases = () =>
  (["beforeTable", "afterTable", "containerStart"] as const).flatMap((side) =>
    (["editing", "suggesting"] as const).map((mode) => {
      const blockId = side === "containerStart" ? "00000002" : "00000031";
      const before =
        side === "containerStart"
          ? emptyControlFirst
          : ({
              package: {
                document: {
                  content: [
                    first,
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
                                  paraId: "00000031",
                                  content: [],
                                },
                              ],
                            },
                          ],
                        },
                      ],
                    },
                    second,
                  ],
                },
              },
            } satisfies Document);
      const intent = {
        type: "insertParagraphs",
        story: OP_STORIES.MAIN,
        at: { type: side, blockId },
        paragraphs: [
          {
            type: "paragraph",
            content: [
              {
                type: "run",
                content: [{ type: "text", text: "Table-side paragraph" }],
              },
            ],
          },
        ],
      } as const satisfies EditorIntent;
      const ids = createEditorIntentIdAllocator()(before, intent).unwrap();
      const compiled = compileEditorIntent(before, {
        intent,
        mode:
          mode === "editing"
            ? { type: "editing", newIds: ids.newIds }
            : { type: "suggesting", revision: stamp(1000), newIds: ids.newIds },
      }).unwrap();
      const op = compiled.ops.at(0);
      if (
        op?.type !== DOCUMENT_OP_TYPES.INSERT_BLOCKS ||
        compiled.ops.length !== 1
      )
        panic(
          "A table-side fixture must be one compiler-owned block insertion.",
        );
      const edit = applyDocumentOp(before, op).unwrap();
      return { before, op, edit };
    }),
  );

/** The paragraph an operation of `OPS` puts in or deletes right before the first one. */
const paragraphBeforeFirst = (op: DocumentOp): string | undefined => {
  if (op.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS && op.at.type === "before")
    return op.blocks.at(0)?.paraId;
  return op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS
    ? op.blockIds.at(0)
    : undefined;
};

type WithFollowingOptions = {
  before: Document;
  after: Document;
  blockId: string;
};
/**
 * The schema-19 specimens name the paragraph after the changed one too,
 * unchanged, independently of what the producer names today.
 */
const replacementWithFollowing = ({
  before,
  after,
  blockId,
}: WithFollowingOptions) => {
  const named = new Set([blockId, first.paraId]);
  const paragraphsOf = ({ package: { document: body } }: Document) =>
    storyParagraphs(body).flatMap(({ paragraph }) =>
      named.has(paragraph.paraId) ? [paragraph] : [],
    );
  return {
    type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
    story: OP_STORIES.MAIN,
    expected: paragraphsOf(after),
    blocks: paragraphsOf(before),
  } as const satisfies DocumentOp;
};

/** `OPS` applied in turn, each with the inverse its fixture records. */
export const sequenceWireCases = (): LifecycleWireCase[] => {
  const cases: LifecycleWireCase[] = [];
  let current = cloneModel(document);
  for (const op of cloneModel(OPS)) {
    const edit = applyDocumentOp(current, op).unwrap();
    const blockId = paragraphBeforeFirst(op);
    const wireInverse =
      blockId === undefined
        ? edit.inverse
        : [
            replacementWithFollowing({
              before: current,
              after: edit.document,
              blockId,
            }),
          ];
    cases.push({ op, before: current, edit, wireInverse });
    current = edit.document;
  }
  return cases;
};

export const envelopes = (): DocumentOpEnvelope[] => {
  const out: DocumentOpEnvelope[] = [];
  let current = cloneModel(document);
  for (const { op, edit, wireInverse } of sequenceWireCases()) {
    out.push(toOpEnvelope(op));
    for (const inverse of wireInverse) out.push(toOpEnvelope(inverse));
    current = edit.document;
  }
  const [paragraph] = current.package.document.content;
  if (paragraph?.type === "paragraph") {
    const replacement: Paragraph = { ...paragraph, content: [] };
    const result = applyDocumentOp(current, {
      type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
      story: OP_STORIES.MAIN,
      expected: [paragraph],
      blocks: [replacement],
    });
    if (result.isErr()) throw result.error;
    out.push(
      toOpEnvelope({
        type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
        story: OP_STORIES.MAIN,
        expected: [paragraph],
        blocks: [replacement],
      }),
    );
    for (const inverse of result.value.inverse) out.push(toOpEnvelope(inverse));
  }
  const row = (paraId: string): TableRow => ({
    type: "tableRow",
    cells: [
      {
        type: "tableCell",
        content: [
          {
            type: "paragraph",
            paraId,
            content: [
              { type: "run", content: [{ type: "text", text: "Cell" }] },
            ],
          },
        ],
      },
    ],
  });
  let rowDocument: Document = {
    package: {
      document: {
        content: [
          { type: "table", rows: [row("00000020"), row("00000021")] },
          { type: "paragraph", paraId: "00000022", content: [] },
        ],
      },
    },
  };
  const rowOps = [
    {
      type: DOCUMENT_OP_TYPES.INSERT_ROW,
      story: OP_STORIES.MAIN,
      blockId: "00000020",
      at: 1,
      row: row("00000023"),
      revision: stamp(200),
      newIds: { revision: [201, 204] },
    },
    {
      type: DOCUMENT_OP_TYPES.DELETE_ROW,
      story: OP_STORIES.MAIN,
      blockId: "00000021",
      revision: stamp(202),
      newIds: { revision: [203, 205] },
    },
  ] as const satisfies readonly DocumentOp[];
  for (const op of rowOps) {
    const result = applyDocumentOp(rowDocument, op);
    if (result.isErr()) throw result.error;
    out.push(toOpEnvelope(op));
    for (const inverse of result.value.inverse) out.push(toOpEnvelope(inverse));
    rowDocument = result.value.document;
  }
  const table: Table = { type: "table", rows: [row("00000031")] };
  let tableDocument: Document = {
    package: {
      document: {
        content: [
          { type: "paragraph", paraId: "00000030", content: [] },
          table,
          { type: "paragraph", paraId: "00000032", content: [] },
        ],
      },
    },
  };
  const tableOps = [
    {
      type: DOCUMENT_OP_TYPES.INSERT_TABLE,
      story: OP_STORIES.MAIN,
      at: { type: "before", blockId: "00000030" },
      table: { type: "table", rows: [row("00000033")] },
    },
    {
      type: DOCUMENT_OP_TYPES.DELETE_TABLE,
      story: OP_STORIES.MAIN,
      blockId: "00000031",
      expected: table,
    },
  ] as const satisfies readonly DocumentOp[];
  for (const op of tableOps) {
    const result = applyDocumentOp(tableDocument, op);
    if (result.isErr()) throw result.error;
    out.push(toOpEnvelope(op));
    for (const inverse of result.value.inverse) out.push(toOpEnvelope(inverse));
    tableDocument = result.value.document;
  }
  const trackedTableCases = [
    {
      document,
      op: {
        type: DOCUMENT_OP_TYPES.INSERT_TABLE,
        story: OP_STORIES.MAIN,
        at: { type: "before", blockId: "00000002" },
        table: { type: "table", rows: [row("00000040"), row("00000041")] },
        revision: stamp(220),
        newIds: { revision: [221, 222, 223, 224, 225] },
      },
    },
    {
      document: {
        package: {
          document: {
            content: [
              { type: "table", rows: [row("00000042"), row("00000043")] },
              second,
            ],
          },
        },
      },
      op: {
        type: DOCUMENT_OP_TYPES.DELETE_TABLE,
        story: OP_STORIES.MAIN,
        blockId: "00000042",
        revision: stamp(230),
        newIds: { revision: [231, 232, 233, 234, 235] },
      },
    },
    {
      document: { package: { document: { content: [second] } } },
      op: {
        type: DOCUMENT_OP_TYPES.INSERT_TABLE,
        story: OP_STORIES.MAIN,
        at: { type: "after", blockId: "00000002" },
        table: { type: "table", rows: [row("00000044")] },
        terminal: { beforeBlockId: "00000045" },
        revision: stamp(240),
        newIds: { revision: [241, 242, 243] },
      },
    },
  ] as const satisfies readonly { document: Document; op: DocumentOp }[];
  for (const { document: trackedTableDocument, op } of trackedTableCases) {
    const result = applyDocumentOp(trackedTableDocument, op);
    if (result.isErr()) throw result.error;
    out.push(toOpEnvelope(op));
    for (const inverse of result.value.inverse) out.push(toOpEnvelope(inverse));
    // Persist the physical ids minted for every row, cell mark and inline wrapper.
    for (const decision of Object.values(REVISION_DECISIONS)) {
      const resolution = {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: result.value.revisions,
        decision,
      } as const satisfies DocumentOp;
      const resolved = applyDocumentOp(result.value.document, resolution);
      if (resolved.isErr()) throw resolved.error;
      out.push(toOpEnvelope(resolution));
      for (const inverse of resolved.value.inverse)
        out.push(toOpEnvelope(inverse));
    }
  }
  const terminalOp = {
    type: DOCUMENT_OP_TYPES.INSERT_TABLE,
    story: OP_STORIES.MAIN,
    at: { type: "after", blockId: "00000002" },
    table: { type: "table", rows: [row("00000046")] },
    terminal: { beforeBlockId: "00000047" },
  } as const satisfies DocumentOp;
  const terminalResult = applyDocumentOp(
    { package: { document: { content: [second] } } },
    terminalOp,
  );
  if (terminalResult.isErr()) throw terminalResult.error;
  out.push(toOpEnvelope(terminalOp));
  for (const inverse of terminalResult.value.inverse)
    out.push(toOpEnvelope(inverse));
  const sectionBoundary: Paragraph = {
    ...second,
    paraId: "00000051",
    sectionProperties: { pageWidth: 10_000 },
  };
  const sectionFinal: Paragraph = { ...second, paraId: "00000052" };
  const sectionDocument: Document = {
    package: {
      document: {
        content: [sectionBoundary, sectionFinal],
        finalSectionProperties: { pageHeight: 12_000 },
        sections: [
          {
            properties: sectionBoundary.sectionProperties ?? {},
            content: [sectionBoundary],
            headers: undefined,
            footers: new Map(),
          },
          { properties: { pageHeight: 12_000 }, content: [sectionFinal] },
        ],
      },
    },
  };
  const snapshot = captureSectionView(
    sectionDocument.package.document.sections ?? [],
  );
  const sectionOps = [
    {
      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
      story: OP_STORIES.MAIN,
      blockId: "00000051",
      nextBlockId: "00000052",
      sectionBoundary: SECTION_BOUNDARY_POLICIES.REMOVE,
    },
    {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at("00000051", 1),
      newBlockId: "00000053",
      firstSectionProperties: { pageWidth: 7_000 },
    },
    {
      type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
      story: OP_STORIES.MAIN,
      expected: [sectionBoundary],
      blocks: [
        { ...sectionBoundary, sectionProperties: { pageWidth: 11_000 } },
      ],
      sectionBoundaries: SECTION_BOUNDARY_POLICIES.REPLACE,
    },
    {
      type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
      story: OP_STORIES.MAIN,
      expected: [sectionBoundary],
      blocks: [{ ...sectionBoundary, formatting: { alignment: "end" } }],
      sectionView: { expected: snapshot, restore: snapshot },
    },
    {
      type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
      endpoint: { type: "final" },
      properties: { type: "present", value: { pageHeight: 12_000 } },
      expectedSectionMetadata: captureSectionViewState(
        sectionDocument.package.document,
      ),
      sectionMetadata: {
        type: "sections",
        value: snapshot.map(({ properties, headers }) => ({
          properties,
          headers,
          footers: { type: "undefined" as const },
        })),
      },
    },
    {
      type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
      from: at("00000051", 0),
      to: at("00000051", 1),
      patch: { bold: true },
      revision: stamp(251),
      propertyReview: PROPERTY_REVIEW_POLICIES.APPEND,
    },
    {
      type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
      story: OP_STORIES.MAIN,
      blockId: "00000051",
      patch: { alignment: "center" },
      revision: stamp(252),
      propertyReview: PROPERTY_REVIEW_POLICIES.APPEND,
    },
  ] as const satisfies readonly DocumentOp[];
  for (const op of sectionOps) {
    const applied = applyDocumentOp(sectionDocument, op);
    if (applied.isErr()) throw applied.error;
    out.push(toOpEnvelope(op));
    for (const inverse of applied.value.inverse)
      out.push(toOpEnvelope(inverse));
  }
  for (const endpoint of [
    { type: "paragraph", blockId: "00000002" },
    { type: "final" },
  ] as const) {
    const input: Document = {
      package: {
        document: {
          content: [{ ...second, sectionProperties: undefined }],
          finalSectionProperties: undefined,
        },
      },
    };
    const op = {
      type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
      endpoint,
      expected: { type: "undefined" },
      properties: { type: "present", value: { pageWidth: 10_000 } },
    } as const satisfies DocumentOp;
    const applied = applyDocumentOp(input, op).unwrap();
    out.push(toOpEnvelope(op));
    for (const inverse of applied.inverse) out.push(toOpEnvelope(inverse));
  }
  const presenceInput: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "00000001",
            formatting: { numPr: undefined },
            content: [],
          },
        ],
      },
    },
  };
  const presenceOp = {
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
    newBlockId: "00000002",
    newParagraph: { formatting: { numPr: undefined } },
  } as const satisfies DocumentOp;
  const presenceEdit = applyDocumentOp(presenceInput, presenceOp).unwrap();
  out.push(toOpEnvelope(presenceOp));
  for (const inverse of presenceEdit.inverse) out.push(toOpEnvelope(inverse));
  const presencePatch = {
    type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    patch: { numPr: undefined },
    expected: { numPr: null },
  } as const satisfies DocumentOp;
  const patchInput: Document = {
    package: {
      document: {
        content: [{ type: "paragraph", paraId: "00000001", content: [] }],
      },
    },
  };
  const patchEdit = applyDocumentOp(patchInput, presencePatch).unwrap();
  out.push(toOpEnvelope(presencePatch));
  for (const inverse of patchEdit.inverse) out.push(toOpEnvelope(inverse));
  for (const { op, wireInverse } of lifecycleWireCases()) {
    out.push(toOpEnvelope(op));
    for (const inverse of wireInverse) out.push(toOpEnvelope(inverse));
  }
  // Persist the producer's own-undefined lifecycle presence across every target.
  const undefinedLifecycle = {
    package: {
      document: {
        content: [second],
        background: undefined,
        finalSectionProperties: undefined,
        comments: undefined,
        sections: [
          {
            content: [second],
            properties: {},
            headers: undefined,
            footers: undefined,
          },
        ],
      },
      headers: undefined,
      footers: undefined,
      footnotes: undefined,
      endnotes: undefined,
      settings: undefined,
    },
  } satisfies Document;
  const undefinedParts = captureStoryParts(undefinedLifecycle, {
    body: { background: null, finalSectionProperties: null, comments: null },
    headers: null,
    footers: null,
    footnotes: null,
    endnotes: null,
    settings: null,
    sections: [{ index: 0, properties: {}, headers: null, footers: null }],
  });
  out.push(
    toOpEnvelope({
      type: DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS,
      expected: undefinedParts,
      parts: undefinedParts,
    }),
  );
  for (const sectionView of [
    { type: "omitted" },
    { type: "undefined" },
    captureSectionViewState(undefinedLifecycle.package.document),
  ] as const) {
    out.push(
      toOpEnvelope({
        type: DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS,
        expected: { sectionView },
        parts: { sectionView },
      }),
    );
  }
  for (const { op, edit } of tableBoundaryWireCases()) {
    out.push(toOpEnvelope(op));
    for (const inverse of edit.inverse) out.push(toOpEnvelope(inverse));
  }
  // Semantic table fixtures are independent: no earlier review or geometry constrains a later case.
  const editTable: Table = {
    type: "table",
    // One column states no width, so the grid changes these edits record
    // carry an unstated snapshot column across the wire.
    columnWidths: [1200, 0],
    omittedColumnWidthIndices: [1],
    formatting: { justification: "center", layout: "fixed", styleId: "Old" },
    rows: [0, 1].map((index) => ({
      type: "tableRow",
      formatting: { header: index === 0, cantSplit: true },
      cells: [0, 1].map((column) => ({
        type: "tableCell",
        formatting: { verticalAlign: "center", noWrap: true },
        content: [
          { type: "paragraph", paraId: `000001${index}${column}`, content: [] },
        ],
      })),
    })),
  };
  const editDocument: Document = {
    package: { document: { content: [editTable, second] } },
  };
  const editTarget = {
    story: OP_STORIES.MAIN,
    blockId: "00000100",
    newIds: { revision: [700, 701, 702], control: [703] },
  };
  const editOps = [
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
      column: 1,
      width: 1500,
      newBlockIds: ["00000200", "00000201"],
    },
    { ...editTarget, type: DOCUMENT_OP_TYPES.DELETE_COLUMN, column: 1 },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      top: 0,
      bottom: 2,
      left: 0,
      right: 2,
      newBlockIds: ["00000202"],
    },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
      columnWidths: [1600, 2200],
    },
    {
      type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
      story: editTarget.story,
      newIds: editTarget.newIds,
      cells: [
        {
          blockId: editTarget.blockId,
          patch: {
            verticalAlign: "bottom",
            noWrap: null,
            fitText: true,
            width: { type: "dxa", value: 1500 },
          },
        },
      ],
    },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
      patch: {
        header: null,
        cantSplit: false,
        heightRule: "exact",
        height: { type: "dxa", value: 300 },
      },
    },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
      patch: {
        justification: "right",
        layout: "autofit",
        styleId: null,
        bidi: true,
      },
    },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
      column: 2,
      width: 1300,
      newBlockIds: ["00000203", "00000204"],
      revision: stamp(500),
      newIds: { revision: [501, 502, 503] },
    },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
      column: 1,
      revision: stamp(510),
      newIds: { revision: [511, 512, 513] },
    },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
      columnWidths: [1300, 1900],
      revision: stamp(520),
      newIds: { revision: [521] },
    },
    {
      type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
      story: editTarget.story,
      newIds: editTarget.newIds,
      cells: [{ blockId: editTarget.blockId, patch: { fitText: true } }],
      revision: stamp(530),
    },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
      patch: { hidden: true },
      revision: stamp(540),
    },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
      patch: { bidi: true },
      revision: stamp(550),
    },
    {
      ...editTarget,
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      top: 0,
      bottom: 2,
      left: 0,
      right: 1,
      newBlockIds: [],
      revision: stamp(560),
      newIds: { revision: [561, 562, 563, 564, 565] },
    },
  ] as const satisfies readonly DocumentOp[];
  for (const op of editOps) {
    const result = applyDocumentOp(editDocument, op);
    if (result.isErr()) throw result.error;
    out.push(toOpEnvelope(op));
    for (const inverse of result.value.inverse) out.push(toOpEnvelope(inverse));
  }
  const splitTable: Table = {
    ...editTable,
    rows: editTable.rows.map((sourceRow, index) =>
      Object.assign({}, sourceRow, {
        cells: [
          {
            type: "tableCell",
            formatting: { gridSpan: 2 },
            content: [
              { type: "paragraph", paraId: `0000030${index}`, content: [] },
            ],
          },
        ],
      }),
    ),
  };
  const splitOp = {
    story: OP_STORIES.MAIN,
    blockId: "00000300",
    type: DOCUMENT_OP_TYPES.SPLIT_CELL,
    newBlockIds: ["00000302"],
    newIds: { revision: [710, 711] },
  } as const satisfies DocumentOp;
  const splitResult = applyDocumentOp(
    { package: { document: { content: [splitTable, second] } } },
    splitOp,
  );
  if (splitResult.isErr()) throw splitResult.error;
  out.push(toOpEnvelope(splitOp));
  for (const inverse of splitResult.value.inverse)
    out.push(toOpEnvelope(inverse));
  const trackedSplitOp = {
    ...splitOp,
    revision: stamp(570),
    newIds: { revision: [571] },
  };
  const trackedSplitResult = applyDocumentOp(
    { package: { document: { content: [splitTable, second] } } },
    trackedSplitOp,
  );
  if (trackedSplitResult.isErr()) throw trackedSplitResult.error;
  out.push(toOpEnvelope(trackedSplitOp));
  for (const inverse of trackedSplitResult.value.inverse)
    out.push(toOpEnvelope(inverse));

  // A block-level dropdown and an inline checkbox, each set by its id.
  const dropdown: SdtProperties = {
    sdtType: "dropdown",
    id: 801,
    tag: "state",
    listItems: [
      { displayText: "California", value: "ca" },
      { displayText: "New York", value: "ny" },
    ],
    dropdownLastValue: "ca",
  };
  const checkbox: SdtProperties = {
    sdtType: "checkbox",
    id: 802,
    checked: false,
  };
  let controls: Document = {
    package: {
      document: {
        content: [
          {
            type: "blockSdt",
            properties: dropdown,
            content: [
              {
                type: "paragraph",
                paraId: "00000801",
                content: [
                  {
                    type: "run",
                    content: [{ type: "text", text: "California" }],
                  },
                ],
              },
            ],
          },
          {
            type: "paragraph",
            paraId: "00000802",
            content: [
              {
                type: "inlineSdt",
                properties: checkbox,
                content: [
                  { type: "run", content: [{ type: "text", text: "\u2610" }] },
                ],
              },
            ],
          },
        ],
      },
    },
  };
  const controlOps: DocumentOp[] = [
    {
      type: DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL,
      story: OP_STORIES.MAIN,
      controlId: 801,
      blockIds: ["00000801"],
      expected: dropdown,
      properties: { ...dropdown, dropdownLastValue: "ny" },
    },
    {
      type: DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL,
      story: OP_STORIES.MAIN,
      controlId: 802,
      blockIds: ["00000802"],
      expected: checkbox,
      properties: { ...checkbox, checked: true },
    },
  ];
  for (const op of controlOps) {
    const result = applyDocumentOp(controls, op);
    if (result.isErr()) throw result.error;
    out.push(toOpEnvelope(op));
    for (const inverse of result.value.inverse) out.push(toOpEnvelope(inverse));
    controls = result.value.document;
  }

  // An inline picture after a word and an anchored one at a paragraph's
  // start, each resized, renamed or moved through its unit (`setDrawing`).
  const inlinePicture: Image = {
    type: "image",
    rId: fixtureRelationshipId("rId7"),
    size: { width: 914_400, height: 457_200 },
    wrap: { type: "inline" },
    docPrName: "Picture 1",
  };
  const anchoredPicture: Image = {
    type: "image",
    rId: fixtureRelationshipId("rId8"),
    size: { width: 1_828_800, height: 914_400 },
    wrap: { type: "square", wrapText: "bothSides" },
    position: {
      horizontal: { relativeTo: "column", posOffset: 0 },
      vertical: { relativeTo: "paragraph", posOffset: 0 },
    },
  };
  let pictures: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "00000A01",
            content: [
              { type: "run", content: [{ type: "text", text: "Logo " }] },
              {
                type: "run",
                content: [{ type: "drawing", image: inlinePicture }],
              },
            ],
          },
          {
            type: "paragraph",
            paraId: "00000A02",
            content: [
              {
                type: "run",
                content: [{ type: "drawing", image: anchoredPicture }],
              },
            ],
          },
        ],
      },
    },
  };
  const drawingOps: DocumentOp[] = [
    {
      type: DOCUMENT_OP_TYPES.SET_DRAWING,
      at: { story: OP_STORIES.MAIN, blockId: "00000A01", offset: 5 },
      expected: inlinePicture,
      image: {
        ...inlinePicture,
        size: { width: 457_200, height: 228_600 },
        alt: "Company logo",
      },
    },
    {
      type: DOCUMENT_OP_TYPES.SET_DRAWING,
      at: { story: OP_STORIES.MAIN, blockId: "00000A02", offset: 0 },
      expected: anchoredPicture,
      image: {
        ...anchoredPicture,
        position: {
          horizontal: { relativeTo: "page", alignment: "center" },
          vertical: { relativeTo: "paragraph", posOffset: 91_440 },
        },
      },
    },
  ];
  for (const op of drawingOps) {
    const result = applyDocumentOp(pictures, op);
    if (result.isErr()) throw result.error;
    out.push(toOpEnvelope(op));
    for (const inverse of result.value.inverse) out.push(toOpEnvelope(inverse));
    pictures = result.value.document;
  }

  // A custom XML element put around a paragraph with the insertion of its
  // tags recorded on it, and that paragraph's break recorded as deleted
  // beside it (`setCustomXmlMarkup`, a stamped `setParagraphReview`).
  const tagged: BlockContent[] = [
    { type: "paragraph", paraId: "00000901", content: [] },
    { type: "paragraph", paraId: "00000902", content: [] },
  ];
  const tagStamp = {
    id: 901,
    author: "Reviewer",
    date: "2026-01-02T00:00:00Z",
  };
  const markupOps: DocumentOp[] = [
    {
      type: DOCUMENT_OP_TYPES.SET_CUSTOM_XML_MARKUP,
      story: OP_STORIES.MAIN,
      blockId: "00000901",
      expected: tagged,
      blocks: [
        {
          type: "blockCustomXml",
          openingXml: '<w:customXml w:element="clause">',
          closingXml: "</w:customXml>",
          content: [tagged[0] ?? panic("A tagged paragraph is listed.")],
          insertion: { info: tagStamp },
        },
        tagged[1] ?? panic("A tagged paragraph is listed."),
      ],
      revision: tagStamp,
    },
    {
      type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
      story: OP_STORIES.MAIN,
      blockId: "00000901",
      expected: {},
      review: {
        pPrMark: { kind: "del", info: { ...tagStamp, id: 902 } },
      },
      revision: { ...tagStamp, id: 902 },
    },
  ];
  let markup: Document = {
    package: { document: { content: cloneModel(tagged) } },
  };
  for (const op of markupOps) {
    const result = applyDocumentOp(markup, op);
    if (result.isErr()) throw result.error;
    out.push(toOpEnvelope(op));
    for (const inverse of result.value.inverse) out.push(toOpEnvelope(inverse));
    markup = result.value.document;
  }

  // A comment's undo rebased over a later comment in another paragraph keeps
  // it (`createdSince`).
  const commentAt = (id: number, blockId: string): DocumentOp => ({
    type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
    comment: {
      id,
      author: "Reviewer",
      content: [
        { type: "paragraph", paraId: `0000200${id % 10}`, content: [] },
      ],
    },
    anchor: { kind: "point", at: at(blockId, 0) },
  });
  const commented = applyDocumentOp(
    cloneModel(document),
    commentAt(501, "00000001"),
  ).unwrap();
  const later = applyDocumentOp(
    commented.document,
    commentAt(502, "00000002"),
  ).unwrap();
  for (const undo of commented.inverse) {
    if (undo.type !== DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE) continue;
    const kept = { ...undo, createdSince: [502] };
    const result = applyDocumentOp(later.document, kept).unwrap();
    out.push(toOpEnvelope(kept));
    for (const inverse of result.inverse) out.push(toOpEnvelope(inverse));
  }

  // A pasted copy of a commented point carries the thread; its anchor takes
  // a fresh comment id (`comments`, `newCommentIds`).
  const pastedCopy: DocumentOp = {
    type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
    at: at("00000002", 0),
    slice: {
      content: [{ type: "commentReference", id: 501 }],
      openStart: 0,
      openEnd: 0,
    },
    comments: [
      {
        id: 501,
        author: "Reviewer",
        anchorKind: "point",
        content: [{ type: "paragraph", paraId: "00002101", content: [] }],
      },
    ],
    newCommentIds: [503],
  };
  const pasted = applyDocumentOp(commented.document, pastedCopy).unwrap();
  out.push(toOpEnvelope(pastedCopy));
  for (const inverse of pasted.inverse) out.push(toOpEnvelope(inverse));

  return out;
};

if (import.meta.main) {
  await Bun.write(wireFixturePath, `${JSON.stringify(envelopes(), null, 2)}\n`);
}
