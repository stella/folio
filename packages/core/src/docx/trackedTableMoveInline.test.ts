import { expect, test } from "bun:test";

import { escapeXmlAttribute } from "@stll/docx-core";
import {
  applyDocumentOp,
  applyDocumentOpEnvelope,
  applyDocumentOps,
  compileEditorIntent,
  createEditorIntentIdAllocator,
  DOCUMENT_OP_REFUSAL_REASONS,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
  toOpEnvelope,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";
import { base64ToBytes } from "@stll/utf8-boundaries";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import type { BlockContent, Document, Table } from "../types/document";
import { RELATIONSHIP_TYPES } from "./relsParser";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { serializeKeptCut } from "./reviewResolutionProvenance";
import { createEmptyDocx } from "./rezip";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import { serializeTable } from "./serializer/tableSerializer";
import { parseTable } from "./tableParser";
import { parseXmlDocument } from "./xmlParser";

const ownerId = "00000001";
const sourceId = "00000002";
const plain = "<w:r><w:t>Owner</w:t></w:r>";
const direction = '<w:dir w:val="rtl">';
const link = '<w:hyperlink w:anchor="Target">';
const atoms =
  '<w:r><w:t>Linked</w:t><w:tab/><w:br/><w:sym w:font="Symbol" w:char="F020"/><w:softHyphen/><w:noBreakHyphen/></w:r>';
const inlinePicture =
  '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="27" name="Inline logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const PNG =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

const readTable = (xml: string): Table => {
  const element = parseXmlDocument(
    xml.replace(
      "<w:tbl",
      `<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"`,
    ),
  );
  if (element === null) throw new TypeError("Expected well-formed XML.");
  const table = parseTable(element, new Map(), null, null, null, null);
  if (table === undefined) throw new TypeError("Expected a table.");
  return table;
};

const tableOf = (document: Document): Table => {
  const table = document.package.document.content.at(0);
  if (table?.type !== "table") throw new TypeError("Expected a table.");
  return table;
};

const savedContentOf = (block: BlockContent): BlockContent => {
  if (block.type === "blockCustomXml")
    return { ...block, content: block.content.map(savedContentOf) };
  if (block.type !== "paragraph") return block;
  const { paraId, content } = block;
  return {
    type: "paragraph",
    ...(paraId === undefined ? {} : { paraId }),
    content,
  };
};
const inlineContentOf = (table: Table) =>
  table.rows.map(({ cells }) =>
    cells.map(({ content }) => content.map(savedContentOf)),
  );

type SourceWithOptions = {
  content: string;
  owner?: string;
  adjacent?: string;
  wrap?: (paragraph: string) => string;
};
const sourceWith = ({
  content,
  owner = plain,
  adjacent,
  wrap = (paragraph) => paragraph,
}: SourceWithOptions): Document => {
  const absorbed = wrap(`<w:p w14:paraId="${sourceId}">${content}</w:p>`);
  const table = readTable(
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/>' +
      (adjacent === undefined ? "" : '<w:gridCol w:w="1000"/>') +
      "</w:tblGrid>" +
      `<w:tr><w:tc><w:p w14:paraId="${ownerId}">${owner}</w:p></w:tc>` +
      `<w:tc>${absorbed}</w:tc>` +
      (adjacent === undefined
        ? ""
        : `<w:tc><w:p w14:paraId="0000000B">${adjacent}</w:p></w:tc>`) +
      "</w:tr></w:tbl>",
  );
  return {
    package: {
      document: {
        content: [
          table,
          { type: "paragraph", paraId: "00000003", content: [] },
        ],
      },
    },
  };
};
const directMerge = {
  type: DOCUMENT_OP_TYPES.MERGE_CELLS,
  story: OP_STORIES.MAIN,
  blockId: ownerId,
  top: 0,
  bottom: 1,
  left: 0,
  right: 2,
  newBlockIds: [],
} as const;
const trackedMerge = {
  ...directMerge,
  newBlockIds: ["00000004"],
  revision: { id: 100, author: "Reviewer", date: "2026-11-27T00:00:00Z" },
  newIds: { revision: [101, 102, 103, 104, 105, 106] },
} as const;

const allocateTrackedMerge = (document: Document, blockId = ownerId) => {
  const { newBlockIds: _fresh, ...operation } = directMerge;
  const intent = {
    type: "table",
    operation: { ...operation, blockId },
  } as const;
  const { revisionId, newIds } = createEditorIntentIdAllocator()(
    document,
    intent,
  ).unwrap();
  const { ops } = compileEditorIntent(document, {
    intent,
    mode: {
      type: "suggesting",
      revision: {
        id: revisionId,
        author: "Reviewer",
        date: "2026-11-27T00:00:00Z",
      },
      newIds,
    },
  }).unwrap();
  const merge = ops.at(0);
  if (merge?.type !== DOCUMENT_OP_TYPES.MERGE_CELLS)
    throw new TypeError("Expected a tracked merge.");
  return { merge, controlIds: newIds.control ?? [] };
};

test.each([
  '<w:bookmarkStart w:id="42" w:name="Formula"/><w:r><w:t>A</w:t></w:r>',
  '<w:proofErr w:type="spellStart"/><w:r><w:t>A</w:t></w:r>',
])(
  "a tracked move preserves range ownership when its payload cannot move as a unit: %s",
  (content) => {
    const document = sourceWith({ content });
    const before = structuredClone(document);
    const result = applyDocumentOp(document, trackedMerge);
    expect(result.isErr() && result.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE,
    );
    expect(document).toStrictEqual(before);
  },
);

const assertSavedMove = (
  original: Document,
  operation: Extract<DocumentOp, { type: "mergeCells" }> = trackedMerge,
) => {
  const direct = applyDocumentOp(original, directMerge).unwrap().document;
  const pending = applyDocumentOp(original, operation).unwrap();
  const grid = tableOf(pending.document).formatting?.gridChange;
  if (grid?.geometryChange?.type !== "mergeCells")
    throw new TypeError("Expected a tracked merge geometry.");
  const move = grid.geometryChange.moves?.at(0);
  const reviewId =
    (move?.kind === "empty" ? move.destinationMark : move?.fromRevision) ??
    grid.id;
  expect(
    applyDocumentOps(pending.document, pending.inverse).unwrap().document,
  ).toEqual(original);
  const xml = serializeTable(tableOf(pending.document), serializeParagraph);
  const reopened = {
    ...original,
    package: {
      document: {
        content: [
          readTable(xml),
          ...original.package.document.content.slice(1),
        ],
      },
    },
  };
  for (const decision of [
    REVISION_DECISIONS.ACCEPT,
    REVISION_DECISIONS.REJECT,
  ]) {
    const expected = decision === REVISION_DECISIONS.ACCEPT ? direct : original;
    for (const document of [pending.document, reopened]) {
      const resolved = applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [reviewId],
        decision,
      }).unwrap().document;
      if (document === pending.document) {
        expect(resolved).toEqual(expected);
      } else {
        const saved = (candidate: Document) =>
          inlineContentOf(
            readTable(serializeTable(tableOf(candidate), serializeParagraph)),
          );
        expect(saved(resolved)).toEqual(saved(expected));
      }
    }
  }
  return xml;
};

test.each(["inline", "equation"] as const)(
  "a tracked table merge moves a paragraph's %s bookmarks and links",
  (placement) => {
    const start = '<w:bookmarkStart w:id="42" w:name="Formula"/>';
    const end = '<w:bookmarkEnd w:id="42"/>';
    const target =
      placement === "inline"
        ? `${start}<w:r><w:t>Formula</w:t></w:r>${end}`
        : `<m:oMath>${start}<m:r><m:t>x</m:t></m:r>${end}</m:oMath>`;
    const bookmarkLink =
      '<w:hyperlink w:anchor="Formula"><w:r><w:t>See formula</w:t></w:r></w:hyperlink>';
    const original = sourceWith({ content: target + bookmarkLink });
    const xml = assertSavedMove(original);
    expect(xml).toContain('w:id="42" w:name="Formula"');
    expect(xml).toContain('w:id="1" w:name="FolioBookmark1"');
    expect(xml).toContain('w:anchor="FolioBookmark1"');
  },
);

test("a tracked merge reserves a padded bookmark id in an equation outside the merged cells", () => {
  const original = sourceWith({
    content:
      '<w:bookmarkStart w:id="42" w:name="Formula"/>' +
      '<w:r><w:t>Formula</w:t></w:r><w:bookmarkEnd w:id="42"/>' +
      '<w:hyperlink w:anchor="Formula"><w:r><w:t>See formula</w:t></w:r></w:hyperlink>',
  });
  const outside = tableOf(
    sourceWith({
      content:
        '<m:oMath><w:bookmarkStart w:id="  +1  " w:name="FolioBookmark1"/>' +
        '<m:r><m:t>y</m:t></m:r><w:bookmarkEnd w:id=" 1 "/></m:oMath>',
    }),
  )
    .rows.at(0)
    ?.cells.at(1)
    ?.content.at(0);
  if (outside?.type !== "paragraph")
    throw new TypeError("Expected the standing equation.");
  original.package.document.content.splice(1, 1, {
    ...outside,
    paraId: "00000003",
  });
  expect(serializeParagraph(outside)).toContain(
    'w:id="  +1  " w:name="FolioBookmark1"',
  );
  const xml = assertSavedMove(original);
  expect(xml).toContain('w:id="2" w:name="FolioBookmark2"');
  expect(xml).toContain('w:anchor="FolioBookmark2"');
});

test.each([
  `${direction}${link}${atoms}</w:hyperlink></w:dir>`,
  `${link}${direction}${atoms}</w:dir></w:hyperlink>`,
  `${atoms}${link}${atoms}</w:hyperlink>${direction}${atoms}</w:dir>`,
  "<w:r><w:tab/></w:r>",
  inlinePicture,
  inlinePicture.replace('<pic:cNvPr id="0"', '<pic:cNvPr id="27"'),
  '<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="12"/><w:hpsBaseText w:val="20"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:t>とう</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>東</w:t></w:r></w:rubyBase></w:ruby></w:r>',
  '<m:oMath><m:r><w:rPr><w:rFonts w:ascii="Cambria Math"/><w:sz w:val="24"/></w:rPr><m:t>x</m:t></m:r></m:oMath>',
  "<m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>",
  '<q:oMathPara xmlns:q="http://purl.oclc.org/ooxml/officeDocument/math"><q:oMath><q:r><q:t xml:space="preserve"> 1 + 2 </q:t></q:r></q:oMath></q:oMathPara>',
  '<w:proofErr w:type="gramStart"/><w:proofErr w:type="spellStart"/><w:r><w:t>Teh text.</w:t></w:r><w:proofErr w:type="spellEnd"/><w:proofErr w:type="gramEnd"/>',
  '<w:customXml w:element="clause" w:uri="urn:example"><w:r><w:t>A clause.</w:t></w:r></w:customXml>',
  '<w:smartTag w:element="term" w:uri="urn:example"><w:r><w:t>A term.</w:t></w:r></w:smartTag>',
])("tracked table merges preserve moved inline content: %s", (content) => {
  const picture = content.includes("rIdLogo");
  const original = sourceWith({
    content,
    ...(picture
      ? { owner: inlinePicture.replace('docPr id="27"', 'docPr id="1"') }
      : {}),
  });
  const xml = assertSavedMove(original);
  expect(xml).toContain("<w:moveFrom ");
  expect(xml).toContain("<w:moveTo ");
  if (picture) {
    const drawingIds = [...xml.matchAll(/<wp:docPr\b[^>]*\bid="(\d+)"/gu)].map(
      (match) => match.at(1),
    );
    expect(drawingIds).toHaveLength(3);
    expect(new Set(drawingIds).size).toBe(3);
    expect(drawingIds).toContain("1");
    expect(drawingIds).toContain("27");
    expect(xml.match(/r:embed="rIdLogo"/gu)).toHaveLength(3);
  }
});

test("a tracked merge moves each enclosing custom XML block with its contents", () => {
  const original = sourceWith({
    content: plain,
    wrap: (paragraph) =>
      `<w:customXml w:uri="urn:test" w:element="clause"><w:customXml w:uri="urn:test" w:element="term">${paragraph}</w:customXml></w:customXml>`,
  });
  const xml = assertSavedMove(original);
  expect(xml.match(/<w:customXml\b/gu)).toHaveLength(4);
  expect(xml).toMatch(/<w:customXml[^>]*><w:p[^>]*>.*?<w:moveTo /u);
  expect(xml).toMatch(/<w:customXml[^>]*><w:p[^>]*>.*?<w:moveFrom /u);
});

test("a copied nested table keeps its tagged cell paragraph and stable identity", () => {
  const original = sourceWith({
    content: plain,
    wrap: (paragraph) =>
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="500"/></w:tblGrid><w:tr><w:tc><w:customXml w:element="tag">${paragraph}</w:customXml></w:tc></w:tr></w:tbl><w:p w14:paraId="00000005"/>`,
  });
  const xml = assertSavedMove(original, {
    ...trackedMerge,
    newBlockIds: ["00000004", "00000006"],
  });
  expect(xml.match(/<w:customXml\b/gu)).toHaveLength(2);
});

test("a moved table with only omitted rows uses its native insertion record as an anchor", () => {
  const original = sourceWith({
    content: plain,
    wrap: (paragraph) =>
      '<w:tbl><w:tblGrid><w:gridCol w:w="500"/><w:gridCol w:w="500"/></w:tblGrid>' +
      '<w:tr><w:trPr><w:gridBefore w:val="2"/></w:trPr></w:tr></w:tbl>' +
      paragraph,
  });
  const { merge } = allocateTrackedMerge(original);
  const xml = assertSavedMove(original, merge);
  expect(xml.match(/<w:gridBefore w:val="2"/gu)).toHaveLength(2);
  expect(xml).toMatch(/<w:trPr><w:gridBefore w:val="2"\/><w:ins /u);
});

test("a moved nested table restores the holder of each kept bookmark copy", () => {
  const keptFrom = "2026-11-26T00:00:00Z";
  const before = serializeKeptCut({ keptFrom, holders: { after: 41 } });
  const after = serializeKeptCut({ keptFrom, holders: { before: 41 } });
  if (before === undefined || after === undefined)
    throw new TypeError("Expected saved bookmark holders.");
  const original = sourceWith({
    content: plain,
    wrap: (paragraph) =>
      '<w:tbl><w:tr><w:tc><w:p w14:paraId="00000007">' +
      `<w:bookmarkStart w:id="42" w:name="Kept" folio:keptCut="${escapeXmlAttribute(before)}"/>` +
      '<w:ins w:id="41" w:author="Earlier"><w:r><w:t>Kept</w:t></w:r></w:ins>' +
      `<w:bookmarkEnd w:id="42" folio:keptCut="${escapeXmlAttribute(after)}"/>` +
      `</w:p></w:tc></w:tr></w:tbl>${paragraph}`,
  });
  const { merge } = allocateTrackedMerge(original);
  const pending = applyDocumentOp(original, merge).unwrap().document;
  const opened = readTable(
    serializeTable(tableOf(pending), serializeParagraph),
  );
  const geometry = opened.formatting?.gridChange?.geometryChange;
  const moved =
    geometry?.type === "mergeCells" ? geometry.nestedMoves?.at(0) : undefined;
  const copy = moved?.revisions?.find(([id]) => id === 41)?.at(1);
  const copiedParagraph = moved?.paragraphs
    .find(([id]) => id === "00000007")
    ?.at(1);
  if (copy === undefined || copiedParagraph === undefined)
    throw new TypeError(
      "Expected a copied bookmark and its earlier insertion.",
    );
  const paragraph = opened.rows
    .flatMap(({ cells }) => cells.flatMap(({ content }) => content))
    .flatMap((block) =>
      block.type === "table"
        ? block.rows.flatMap(({ cells }) =>
            cells.flatMap(({ content }) => content),
          )
        : [],
    )
    .find(
      (block) => block.type === "paragraph" && block.paraId === copiedParagraph,
    );
  expect(paragraph).toMatchObject({
    content: [
      {
        type: "bookmarkStart",
        keptCut: { keptFrom, holders: { after: copy } },
      },
      { type: "insertion", info: { id: copy } },
      { type: "bookmarkEnd", keptCut: { keptFrom, holders: { before: copy } } },
    ],
  });
});

test.each([
  ["altChunk", '<w:altChunk r:id="rIdChunk"/>'],
  [
    "sdt",
    '<w:sdt><w:sdtPr><w:id w:val="73"/></w:sdtPr><w:sdtContent/></w:sdt>',
  ],
  ["customXml", '<w:customXml w:element="emptyTag" w:uri="urn:example"/>'],
] as const)(
  "a horizontal merge reviews a standalone %s through native cell replacement",
  (tag, payload) => {
    const original = sourceWith({
      content: "",
      wrap: (paragraph) => payload + paragraph,
    });
    const { merge } = allocateTrackedMerge(original);
    const xml = assertSavedMove(original, merge);
    expect(xml.match(/<w:cellIns /gu)).toHaveLength(1);
    expect(xml.match(/<w:cellDel /gu)).toHaveLength(2);
    expect(xml.match(new RegExp(`<w:${tag}( |/|>)`, "gu"))).toHaveLength(2);
    const table = readTable(xml);
    const grid = table.formatting?.gridChange;
    if (
      grid?.geometryChange?.type !== "mergeCells" ||
      grid.geometryChange.replacement === undefined
    )
      throw new TypeError("Expected native replacement provenance.");
    const reopened: Document = {
      package: {
        document: {
          content: [table, ...original.package.document.content.slice(1)],
        },
      },
    };
    for (const decision of Object.values(REVISION_DECISIONS)) {
      const reviewed = applyDocumentOp(reopened, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [grid.geometryChange.replacement.insertion],
        decision,
      }).unwrap().document;
      const saved = serializeTable(tableOf(reviewed), serializeParagraph);
      expect(saved.match(new RegExp(`<w:${tag}( |/|>)`, "gu"))).toHaveLength(1);
      expect(saved).not.toContain("<w:cellIns ");
      expect(saved).not.toContain("<w:cellDel ");
    }
    const stale = structuredClone(reopened);
    const staleGrid = tableOf(stale).formatting?.gridChange;
    const geometry = staleGrid?.geometryChange;
    if (
      staleGrid === undefined ||
      geometry?.type !== "mergeCells" ||
      geometry.replacement === undefined
    )
      throw new TypeError("Expected native replacement provenance.");
    const [first] = geometry.replacement.paragraphs;
    if (first === undefined) throw new TypeError("Expected a moved paragraph.");
    staleGrid.geometryChange = {
      ...geometry,
      replacement: {
        ...geometry.replacement,
        paragraphs: [
          [first[0], "00000003"],
          ...geometry.replacement.paragraphs.slice(1),
        ],
      },
    };
    const refused = applyDocumentOp(stale, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [staleGrid.id],
      decision: REVISION_DECISIONS.ACCEPT,
    });
    expect(refused.isErr() && refused.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  },
);

test("a horizontal merge keeps a bookmark spanning the original cells", () => {
  const original = sourceWith({
    owner: '<w:bookmarkStart w:id="51" w:name="AcrossCells"/>' + plain,
    content:
      plain +
      '<w:hyperlink w:anchor="AcrossCells"><w:r><w:t>See the span</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="51"/>',
  });
  const { merge } = allocateTrackedMerge(original);
  const xml = assertSavedMove(original, merge);
  expect(xml).toContain('w:id="51" w:name="AcrossCells"');
  expect(xml).toContain('w:id="1" w:name="FolioBookmark1"');
  expect(xml).toContain('w:anchor="FolioBookmark1"');
  expect(xml).toContain('<w:bookmarkEnd w:id="1"');
});

test("a paragraph split in the inserted cell keeps its bookmarks after merge review", () => {
  const original = sourceWith({
    content:
      '<w:bookmarkStart w:id="42" w:name="Kept"/>' +
      '<w:r><w:t>BeforeAfter</w:t></w:r><w:bookmarkEnd w:id="42"/>',
    wrap: (paragraph) => '<w:altChunk r:id="rIdChunk"/>' + paragraph,
  });
  const { merge } = allocateTrackedMerge(original);
  const pending = applyDocumentOp(original, merge).unwrap().document;
  const grid = tableOf(pending).formatting?.gridChange;
  const copy =
    grid?.geometryChange?.type === "mergeCells"
      ? grid.geometryChange.replacement?.paragraphs
          .find(([id]) => id === sourceId)
          ?.at(1)
      : undefined;
  if (grid === undefined || copy === undefined)
    throw new TypeError("Expected the copied paragraph.");
  const split = applyDocumentOp(pending, {
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: { story: OP_STORIES.MAIN, blockId: copy, offset: 6 },
    newBlockId: "000000F0",
    newHalf: "second",
  }).unwrap().document;
  const reopened: Document = {
    package: {
      document: {
        content: [
          readTable(serializeTable(tableOf(split), serializeParagraph)),
          ...original.package.document.content.slice(1),
        ],
      },
    },
  };
  const review = (
    decision: (typeof REVISION_DECISIONS)[keyof typeof REVISION_DECISIONS],
  ) =>
    applyDocumentOp(reopened, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [grid.id],
      decision,
    }).unwrap().document;
  const accepted = serializeTable(
    tableOf(review(REVISION_DECISIONS.ACCEPT)),
    serializeParagraph,
  );
  expect(accepted).toMatch(/<w:bookmarkStart w:id="42" w:name="Kept"/u);
  expect(accepted).toMatch(/<w:bookmarkEnd w:id="42"/u);
  expect(accepted).toContain('w14:paraId="000000F0"');
  expect(accepted).not.toContain("FolioBookmark");
  expect(
    inlineContentOf(tableOf(review(REVISION_DECISIONS.REJECT))),
  ).toStrictEqual(inlineContentOf(tableOf(original)));
});

test("native cell replacement preserves an earlier paragraph mark revision on refusal", () => {
  const original = sourceWith({
    content:
      '<w:pPr><w:rPr><w:b/><w:rPrChange w:id="41" w:author="Earlier"><w:rPr/></w:rPrChange></w:rPr></w:pPr>' +
      plain,
    wrap: (paragraph) => '<w:altChunk r:id="rIdChunk"/>' + paragraph,
  });
  const marked = tableOf(original)
    .rows.at(0)
    ?.cells.at(1)
    ?.content.find((block) => block.type === "paragraph");
  expect(marked?.markPropertyChange?.info.id).toBe(41);
  const before = serializeTable(tableOf(original), serializeParagraph);
  const result = applyDocumentOp(original, {
    ...trackedMerge,
    newBlockIds: ["00000010", "00000011"],
    newIds: { revision: [101, 102, 103, 104, 105, 106] },
  });
  expect(result.isErr() && result.error.reason).toBe(
    DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE,
  );
  expect(serializeTable(tableOf(original), serializeParagraph)).toBe(before);
});

test("a native replacement skips an empty owner paragraph when it is accepted", () => {
  const original = sourceWith({
    owner: "",
    content: plain,
    wrap: (paragraph) => '<w:altChunk r:id="rIdChunk"/>' + paragraph,
  });
  const { merge } = allocateTrackedMerge(original);
  const xml = assertSavedMove(original, merge);
  const grid = readTable(xml).formatting?.gridChange;
  expect(xml.match(/<w:cellDel /gu)).toHaveLength(2);
  expect(
    grid?.geometryChange?.type === "mergeCells"
      ? grid.geometryChange.replacement?.paragraphs.map(([id]) => id)
      : undefined,
  ).toEqual([sourceId]);
});

test("a horizontal merge keeps a proofing range spanning the original cells", () => {
  const start = '<w:proofErr w:type="spellStart"/>';
  const end = '<w:proofErr w:type="spellEnd"/>';
  const original = sourceWith({ owner: start + plain, content: plain + end });
  const { merge } = allocateTrackedMerge(original);
  const xml = assertSavedMove(original, merge);
  expect(xml.split(start)).toHaveLength(3);
  expect(xml.split(end)).toHaveLength(3);
});

test("a horizontal merge preserves an independent earlier move across its cells", () => {
  const from =
    '<w:moveFromRangeStart w:id="20" w:name="Earlier" w:author="Prior"/>' +
    '<w:moveFrom w:id="21" w:author="Prior"><w:r><w:delText>Prior source</w:delText></w:r></w:moveFrom>' +
    '<w:moveFromRangeEnd w:id="20"/>';
  const to =
    '<w:moveToRangeStart w:id="22" w:name="Earlier" w:author="Prior"/>' +
    '<w:moveTo w:id="23" w:author="Prior"><w:r><w:t>Prior destination</w:t></w:r></w:moveTo>' +
    '<w:moveToRangeEnd w:id="22"/>';
  const original = sourceWith({ owner: plain + from, content: to + plain });
  const { merge } = allocateTrackedMerge(original);
  const xml = assertSavedMove(original, merge);
  const table = readTable(xml);
  const grid = table.formatting?.gridChange;
  const copies =
    grid?.geometryChange?.type === "mergeCells"
      ? grid.geometryChange.replacement?.moves?.at(0)
      : undefined;
  if (grid === undefined || copies === undefined)
    throw new TypeError("Expected saved native range handoffs.");
  const [authored, copy] = copies;
  expect(authored).toEqual({
    fromRange: 20,
    toRange: 22,
    fromRevision: 21,
    toRevision: 23,
    name: "Earlier",
  });
  expect(copy.name).not.toBe(authored.name);
  expect(
    new Set([
      authored.fromRange,
      authored.toRange,
      copy.fromRange,
      copy.toRange,
    ]).size,
  ).toBe(4);
  const open = (value: Table): Document => ({
    package: {
      document: {
        content: [value, ...original.package.document.content.slice(1)],
      },
    },
  });
  const reopened = open(table);
  const review = (
    document: Document,
    revisionIds: number[],
    decision: "accept" | "reject",
  ) =>
    applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds,
      decision,
    }).unwrap().document;
  const saved = (document: Document) =>
    serializeTable(tableOf(document), serializeParagraph);
  for (const inner of Object.values(REVISION_DECISIONS)) {
    for (const outer of Object.values(REVISION_DECISIONS)) {
      const earlier = review(reopened, [copy.toRevision], inner);
      const earlierGrid = tableOf(earlier).formatting?.gridChange?.id;
      expect(earlierGrid).toBe(grid.id);
      const earlierFirst = review(
        open(readTable(saved(earlier))),
        [grid.id],
        outer,
      );
      const outerFirst = review(
        review(reopened, [grid.id], outer),
        [authored.fromRevision, authored.toRevision],
        inner,
      );
      expect(inlineContentOf(readTable(saved(earlierFirst)))).toStrictEqual(
        inlineContentOf(readTable(saved(outerFirst))),
      );
      expect(saved(earlierFirst).includes("Prior source")).toBe(
        inner === REVISION_DECISIONS.REJECT,
      );
      expect(saved(earlierFirst).includes("Prior destination")).toBe(
        inner === REVISION_DECISIONS.ACCEPT,
      );
    }
  }
});

test.each(["moveFrom", "moveTo"] as const)(
  "row-level %s boundaries enclose a captured wrapper in the same gap after saving",
  (kind) => {
    const text = kind === "moveFrom" ? "delText" : "t";
    const payload = `<w:${kind} w:id="21" w:author="Prior"><w:r><w:${text}>Payload</w:${text}></w:r></w:${kind}>`;
    const opening = `<w:${kind}RangeStart w:id="20" w:name="Earlier" w:author="Prior"/>`;
    const closing = `<w:${kind}RangeEnd w:id="20"/>`;
    const table = readTable(
      `<w:tbl><w:tr>${opening}${payload}${closing}<w:tc><w:p/></w:tc></w:tr></w:tbl>`,
    );
    const xml = serializeTable(table, serializeParagraph);
    const start = xml.indexOf(`<w:${kind}RangeStart `);
    const wrapper = xml.indexOf(`<w:${kind} `);
    const end = xml.indexOf(`<w:${kind}RangeEnd `);
    expect(start).toBeGreaterThanOrEqual(0);
    expect(start).toBeLessThan(wrapper);
    expect(wrapper).toBeLessThan(end);
  },
);

test.each(["source", "destination"] as const)(
  "a tracked merge preserves a native move whose %s sits in an unselected cell",
  (outside) => {
    // One named range per side is required by ISO/IEC 29500-1 §17.13.5.24 and .28.
    const from =
      '<w:moveFromRangeStart w:id="20" w:name="Earlier" w:author="Prior"/>' +
      '<w:moveFrom w:id="21" w:author="Prior"><w:r><w:delText>Moved phrase</w:delText></w:r></w:moveFrom>' +
      '<w:moveFromRangeEnd w:id="20"/>';
    const to =
      '<w:moveToRangeStart w:id="22" w:name="Earlier" w:author="Prior"/>' +
      '<w:moveTo w:id="23" w:author="Prior"><w:r><w:t>Moved phrase</w:t></w:r></w:moveTo>' +
      '<w:moveToRangeEnd w:id="22"/>';
    const outsideMarkup = outside === "source" ? from : to;
    const insideMarkup = outside === "source" ? to : from;
    const original = sourceWith({
      content: plain + insideMarkup,
      adjacent: outsideMarkup,
    });
    const { merge } = allocateTrackedMerge(original);
    const pending = applyDocumentOp(original, merge).unwrap();
    let restored = pending.document;
    for (const inverse of pending.inverse) {
      restored = applyDocumentOpEnvelope(
        restored,
        JSON.parse(JSON.stringify(toOpEnvelope(inverse))),
      ).unwrap().document;
    }
    expect(restored).toStrictEqual(original);
    const xml = assertSavedMove(original, merge);
    const opened = readTable(xml);
    const positions = opened.rows.at(0)?.moveRangeMarkers;
    const sharedFamily = outside === "source" ? "moveTo" : "moveFrom";
    expect(positions?.map(({ index, marker }) => [index, marker.type])).toEqual(
      [
        [0, `${sharedFamily}RangeStart`],
        [3, `${sharedFamily}RangeEnd`],
      ],
    );
    expect(opened.rows.at(0)?.cells.at(-1)?.content).toStrictEqual(
      tableOf(original).rows.at(0)?.cells.at(-1)?.content,
    );
    expect(xml.match(/<w:moveFromRangeStart\b/gu)).toHaveLength(1);
    expect(xml.match(/<w:moveToRangeStart\b/gu)).toHaveLength(1);
    expect(xml.match(/<w:moveFromRangeEnd\b/gu)).toHaveLength(1);
    expect(xml.match(/<w:moveToRangeEnd\b/gu)).toHaveLength(1);
    const grid = opened.formatting?.gridChange;
    const shared =
      grid?.geometryChange?.type === "mergeCells"
        ? grid.geometryChange.replacement?.sharedMoves?.at(0)
        : undefined;
    if (grid === undefined || shared === undefined)
      throw new TypeError("Expected a saved shared native move range.");
    const open = (table: Table): Document => ({
      package: {
        document: {
          content: [table, ...original.package.document.content.slice(1)],
        },
      },
    });
    const review = (
      document: Document,
      revisionIds: number[],
      decision: "accept" | "reject",
    ) =>
      applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        decision,
        revisionIds,
      }).unwrap().document;
    const saved = (document: Document) =>
      serializeTable(tableOf(document), serializeParagraph);
    const withEarlierRow: Table = {
      ...opened,
      rows: [
        {
          type: "tableRow",
          cells: ["00000091", "00000092", "00000093"].map((paraId, index) => ({
            type: "tableCell",
            structuralChange: {
              type: "tableCellDeletion",
              info: { id: 97 + index, author: "Prior" },
            },
            content: [{ type: "paragraph", paraId, content: [] }],
          })),
        },
        ...opened.rows,
      ],
    };
    const withoutEarlierRow = tableOf(
      review(
        open(withEarlierRow),
        [97, 98, 99, grid.id],
        REVISION_DECISIONS.ACCEPT,
      ),
    );
    expect(withoutEarlierRow.rows).toHaveLength(1);
    expect(withoutEarlierRow.rows.at(0)?.moveRangeMarkers).toBeUndefined();
    expect(withoutEarlierRow.rows.at(0)?.cells).toStrictEqual(
      tableOf(
        review(open(opened), [grid.id], REVISION_DECISIONS.ACCEPT),
      ).rows.at(0)?.cells,
    );
    const outsideRevision = outside === "source" ? 21 : 23;
    for (const inner of Object.values(REVISION_DECISIONS)) {
      const innerId =
        inner === REVISION_DECISIONS.ACCEPT
          ? shared.copyRevision
          : outsideRevision;
      const reviewed = open(
        readTable(saved(review(open(opened), [innerId], inner))),
      );
      for (const outer of Object.values(REVISION_DECISIONS)) {
        const earlier = review(reviewed, [grid.id], outer);
        const later = review(
          review(open(opened), [grid.id], outer),
          [21, 23],
          inner,
        );
        expect(inlineContentOf(readTable(saved(earlier)))).toStrictEqual(
          inlineContentOf(readTable(saved(later))),
        );
        expect(saved(earlier)).not.toMatch(
          /<w:move(?:From|To)(?:RangeStart|RangeEnd)?\b/u,
        );
        if (inner === outer) {
          const simultaneous = review(open(opened), [grid.id, innerId], outer);
          expect(inlineContentOf(readTable(saved(simultaneous)))).toStrictEqual(
            inlineContentOf(readTable(saved(earlier))),
          );
        }
      }
    }
    const stale = structuredClone(opened);
    const staleChange = stale.formatting?.gridChange;
    if (
      staleChange?.geometryChange?.type !== "mergeCells" ||
      staleChange.geometryChange.replacement === undefined
    )
      throw new TypeError("Expected shared replacement geometry.");
    staleChange.geometryChange = {
      ...staleChange.geometryChange,
      replacement: {
        ...staleChange.geometryChange.replacement,
        sharedMoves: [{ ...shared, copyRevision: 9999 }],
      },
    };
    for (const id of [grid.id, shared.authored.fromRevision]) {
      const refused = applyDocumentOp(open(stale), {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        decision: REVISION_DECISIONS.ACCEPT,
        revisionIds: [id],
      });
      expect(refused.isErr() && refused.error.reason).toBe(
        DOCUMENT_OP_REFUSAL_REASONS.STALE,
      );
    }
    const columnBounded = structuredClone(opened);
    const start = columnBounded.rows.at(0)?.moveRangeMarkers?.at(0)?.marker;
    if (
      start?.type !== "moveFromRangeStart" &&
      start?.type !== "moveToRangeStart"
    )
      throw new TypeError(
        "Expected the shared range start at its row boundary.",
      );
    start.colFirst = 0;
    start.colLast = 1;
    const refused = applyDocumentOp(open(columnBounded), {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      decision: REVISION_DECISIONS.ACCEPT,
      revisionIds: [grid.id],
    });
    expect(refused.isErr() && refused.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  },
);

test("a direct merge keeps row move boundaries beside the absorbed cell's payload", () => {
  const original = sourceWith({
    content:
      '<w:moveFrom w:id="21" w:author="Prior"><w:r><w:delText>Moved</w:delText></w:r></w:moveFrom>',
    adjacent:
      '<w:moveToRangeStart w:id="22" w:name="Earlier" w:author="Prior"/>' +
      '<w:moveTo w:id="23" w:author="Prior"><w:r><w:t>Moved</w:t></w:r></w:moveTo>' +
      '<w:moveToRangeEnd w:id="22"/>',
  });
  const row = tableOf(original).rows.at(0);
  if (row === undefined) throw new TypeError("Expected the row to merge.");
  row.moveRangeMarkers = [
    {
      index: 1,
      marker: {
        type: "moveFromRangeStart",
        id: 20,
        name: "Earlier",
        author: "Prior",
      },
    },
    { index: 2, marker: { type: "moveFromRangeEnd", id: 20 } },
  ];
  const applied = applyDocumentOp(original, directMerge).unwrap();
  const merged = applied.document;
  const xml = serializeTable(tableOf(merged), serializeParagraph);
  const owner = xml.indexOf("Owner");
  const start = xml.indexOf("<w:moveFromRangeStart ");
  const payload = xml.indexOf("<w:moveFrom ");
  const end = xml.indexOf("<w:moveFromRangeEnd ");
  expect(owner).toBeGreaterThanOrEqual(0);
  expect(owner).toBeLessThan(start);
  expect(start).toBeLessThan(payload);
  expect(payload).toBeLessThan(end);
  expect(
    applyDocumentOps(merged, applied.inverse).unwrap().document,
  ).toStrictEqual(original);
});

test("a moved nested table keeps the cell's imported content anchor", () => {
  // ISO/IEC 29500-1 §17.17.2.1 permits the import anchor in CT_Tc.
  const chunk = '<w:altChunk r:id="rIdChunk"/>';
  const original = sourceWith({
    content: plain,
    wrap: (paragraph) =>
      '<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr>' +
      `<w:tc>${chunk}${paragraph}</w:tc></w:tr></w:tbl><w:p w14:paraId="00000005"/>`,
  });
  const { merge } = allocateTrackedMerge(original);
  const xml = assertSavedMove(original, merge);
  expect(xml.match(/<w:altChunk[^>]*r:id="rIdChunk"/gu)).toHaveLength(2);
});

test("the public reviewer keeps an outside move partner through a saved cell replacement", async () => {
  const from =
    '<w:moveFromRangeStart w:id="20" w:name="Earlier" w:author="Prior"/>' +
    '<w:moveFrom w:id="21" w:author="Prior"><w:r><w:delText>Moved phrase</w:delText></w:r></w:moveFrom>' +
    '<w:moveFromRangeEnd w:id="20"/>';
  const to =
    '<w:moveToRangeStart w:id="22" w:name="Earlier" w:author="Prior"/>' +
    '<w:moveTo w:id="23" w:author="Prior"><w:r><w:t>Moved phrase</w:t></w:r></w:moveTo>' +
    '<w:moveToRangeEnd w:id="22"/>';
  const source = tableOf(sourceWith({ content: plain + from, adjacent: to }));
  const seed = await ZipArchive.read(await createEmptyDocx());
  seed.set(
    "word/document.xml",
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>' +
      serializeTable(source, serializeParagraph) +
      '<w:p w14:paraId="00000003"/></w:body></w:document>',
  );
  const reviewer = await FolioDocxReviewer.fromBuffer(
    (await seed.generate({ compression: "store" })).buffer,
    { session: "canonical" },
  );
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        {
          id: "merge-with-standing-move",
          type: "mergeTableCells",
          blockId: ownerId,
          endBlockId: sourceId,
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  expect(result.skipped).toEqual([]);
  expect(result.applied).toHaveLength(1);
  const pending = await FolioDocxReviewer.fromBuffer(
    await reviewer.toBuffer(),
    { session: "canonical" },
  );
  expect(pending.acceptChange(23)).toBe(true);
  const reopened = await FolioDocxReviewer.fromBuffer(
    await pending.toBuffer(),
    { session: "canonical" },
  );
  reopened.rejectAll();
  const archive = await ZipArchive.read(await reopened.toBuffer());
  const xml = await archive.entry("word/document.xml")?.text();
  expect(xml?.match(/<w:tc(?:\s|>)/gu)).toHaveLength(3);
  expect(xml?.match(/Moved phrase/gu)).toHaveLength(1);
  expect(xml).not.toMatch(/<w:move(?:From|To)(?:RangeStart|RangeEnd)?\b/u);
});

test("a moved nested table preserves drawing and rich-text control identities", () => {
  const original = sourceWith({
    owner: inlinePicture.replace('docPr id="27"', 'docPr id="1"'),
    content: `<w:sdt><w:sdtPr><w:id w:val="72"/></w:sdtPr><w:sdtContent>${inlinePicture}</w:sdtContent></w:sdt>`,
    wrap: (paragraph) =>
      '<w:tbl><w:tblGrid><w:gridCol w:w="500"/></w:tblGrid><w:tr><w:tc>' +
      `<w:sdt><w:sdtPr><w:id w:val="71"/></w:sdtPr><w:sdtContent>${paragraph}</w:sdtContent></w:sdt>` +
      '</w:tc></w:tr></w:tbl><w:p w14:paraId="00000005"/>',
  });
  const { merge, controlIds } = allocateTrackedMerge(original);
  expect(controlIds).toHaveLength(2);
  const xml = assertSavedMove(original, merge);
  expect(xml.match(/r:embed="rIdLogo"/gu)).toHaveLength(3);
  expect(xml.match(/<wp:docPr id="1"/gu)).toHaveLength(1);
  expect(xml.match(/<wp:docPr id="2"/gu)).toHaveLength(1);
  expect(xml.match(/<wp:docPr id="27"/gu)).toHaveLength(1);
  for (const id of [71, 72, ...controlIds])
    expect(xml.match(new RegExp(`<w:id w:val="${id}"`, "gu"))).toHaveLength(1);
});

test.each([
  ["text", '<w:text w:multiLine="1"/>'],
  [
    "date",
    '<w:date w:fullDate="2026-11-28T00:00:00Z"><w:dateFormat w:val="yyyy-MM-dd"/><w:calendar w:val="gregorian"/></w:date>',
  ],
  [
    "dropDownList",
    '<w:dropDownList w:lastValue="card"><w:listItem w:value="card" w:displayText="Card"/></w:dropDownList>',
  ],
  [
    "comboBox",
    '<w:comboBox w:lastValue="card"><w:listItem w:value="card" w:displayText="Card"/></w:comboBox>',
  ],
] as const)(
  "a moved nested table keeps the native %s control kind",
  (tag, props) => {
    const original = sourceWith({
      content: `<w:sdt><w:sdtPr><w:id w:val="72"/>${props}</w:sdtPr><w:sdtContent>${plain}</w:sdtContent></w:sdt>`,
      wrap: (paragraph) =>
        '<w:tbl><w:tblGrid><w:gridCol w:w="500"/></w:tblGrid><w:tr><w:tc>' +
        `${paragraph}</w:tc></w:tr></w:tbl><w:p w14:paraId="00000005"/>`,
    });
    const { merge, controlIds } = allocateTrackedMerge(original);
    expect(controlIds).toHaveLength(1);
    const xml = assertSavedMove(original, merge);
    expect(xml.match(new RegExp(`<w:${tag}( |/|>)`, "gu"))).toHaveLength(2);
  },
);

test.each(["0", "1"] as const)(
  "a tracked cell merge preserves a checkbox with state %s",
  (checked) => {
    const original = sourceWith({
      content: `<w:sdt><w:sdtPr><w:id w:val="72"/><w14:checkbox><w14:checked w14:val="${checked}"/><w14:checkedState w14:val="2612" w14:font="Segoe UI Symbol"/><w14:uncheckedState w14:val="2610" w14:font="Segoe UI Symbol"/></w14:checkbox></w:sdtPr><w:sdtContent>${plain}</w:sdtContent></w:sdt>`,
    });
    const { merge, controlIds } = allocateTrackedMerge(original);
    expect(controlIds).toHaveLength(1);
    const xml = assertSavedMove(original, merge);
    expect(
      xml.match(new RegExp(`<w14:checked w14:val="${checked}"`, "gu")),
    ).toHaveLength(2);
    expect(
      xml.match(
        /<w14:checkedState w14:val="2612" w14:font="Segoe UI Symbol"/gu,
      ),
    ).toHaveLength(2);
  },
);

test("a nested table keeps a previously tracked picture and rich-text control move", () => {
  const innerOwner = "00000006";
  const original = sourceWith({
    content: `<w:sdt><w:sdtPr><w:id w:val="72"/></w:sdtPr><w:sdtContent>${inlinePicture}</w:sdtContent></w:sdt>`,
    wrap: (paragraph) =>
      '<w:tbl><w:tblGrid><w:gridCol w:w="500"/><w:gridCol w:w="500"/></w:tblGrid>' +
      `<w:tr><w:tc><w:p w14:paraId="${innerOwner}">${plain}</w:p></w:tc><w:tc>${paragraph}</w:tc></w:tr>` +
      '</w:tbl><w:p w14:paraId="00000005"/>',
  });
  const { merge: innerMerge } = allocateTrackedMerge(original, innerOwner);
  const earlier = applyDocumentOp(original, innerMerge).unwrap().document;
  const { merge, controlIds } = allocateTrackedMerge(earlier);
  expect(controlIds).toHaveLength(2);
  const xml = assertSavedMove(earlier, merge);
  const pictures = [...xml.matchAll(/<wp:docPr id="(\d+)"/gu)].map(
    ([, id]) => id,
  );
  expect(pictures).toHaveLength(4);
  expect(new Set(pictures).size).toBe(4);
  const controls = [...xml.matchAll(/<w:id w:val="(\d+)"/gu)].map(
    ([, id]) => id,
  );
  expect(controls).toHaveLength(4);
  expect(new Set(controls).size).toBe(4);
});

test("a moved nested table preserves controls shared by rows, cells and bookmarks", () => {
  const original = sourceWith({
    content: plain,
    wrap: (paragraph) =>
      '<w:tbl><w:tblGrid><w:gridCol w:w="500"/><w:gridCol w:w="500"/></w:tblGrid>' +
      '<w:customXml w:element="controlledRows"><w:sdt><w:sdtPr><w:id w:val="73"/>' +
      '<w:dataBinding w:storeItemID="{D39198F2-3D48-4B86-A920-A76E2D16312A}" w:xpath="/form/term[1]"/>' +
      '</w:sdtPr><w:sdtContent><w:bookmarkStart w:id="91" w:name="Rows"/>' +
      '<w:tr><w:sdt><w:sdtPr><w:id w:val="74"/></w:sdtPr><w:sdtContent>' +
      '<w:bookmarkStart w:id="92" w:name="Cells"/>' +
      `<w:tc>${paragraph}</w:tc><w:tc><w:p w14:paraId="00000007"/></w:tc>` +
      '<w:bookmarkEnd w:id="92"/></w:sdtContent></w:sdt></w:tr>' +
      '<w:tr><w:tc><w:p w14:paraId="00000008"/></w:tc><w:tc><w:p w14:paraId="00000009"/></w:tc></w:tr>' +
      '<w:bookmarkEnd w:id="91"/></w:sdtContent></w:sdt></w:customXml></w:tbl><w:p w14:paraId="00000005"/>',
  });
  const { merge, controlIds } = allocateTrackedMerge(original);
  expect(controlIds).toHaveLength(2);
  const xml = assertSavedMove(original, merge);
  expect(xml.match(/<w:customXml w:element="controlledRows"/gu)).toHaveLength(
    2,
  );
  expect(xml.match(/w:xpath="\/form\/term\[1\]"/gu)).toHaveLength(2);
  expect(xml.match(/<w:bookmarkStart /gu)).toHaveLength(4);
  expect(xml.match(/<w:bookmarkEnd /gu)).toHaveLength(4);
  for (const id of [73, 74, ...controlIds])
    expect(xml.match(new RegExp(`<w:id w:val="${id}"`, "gu"))).toHaveLength(1);
});

test("the saved picture is available after each public table review decision", async () => {
  const source = tableOf(sourceWith({ content: inlinePicture }));
  const tableXml = serializeTable(source, serializeParagraph).replace(
    "<w:tbl",
    '<w:tbl xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  );
  const seed = await ZipArchive.read(await createEmptyDocx());
  seed.set(
    "word/document.xml",
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${tableXml}</w:body></w:document>`,
  );
  const path = "word/media/logo.png";
  const relsPath = "word/_rels/document.xml.rels";
  const rels = await seed.entry(relsPath)?.text();
  const typesPath = "[Content_Types].xml";
  const types = await seed.entry(typesPath)?.text();
  if (rels === undefined || types === undefined)
    throw new TypeError("Expected a DOCX package.");
  seed.set(
    relsPath,
    rels.replace(
      "</Relationships>",
      `<Relationship Id="rIdLogo" Type="${RELATIONSHIP_TYPES.image}" Target="media/logo.png"/></Relationships>`,
    ),
  );
  if (!types.includes('Extension="png"'))
    seed.set(
      typesPath,
      types.replace(
        "</Types>",
        '<Default Extension="png" ContentType="image/png"/></Types>',
      ),
    );
  seed.set(path, base64ToBytes(PNG));
  const sourceReviewer = await FolioDocxReviewer.fromBuffer(
    (await seed.generate({ compression: "store" })).buffer,
    { session: "canonical" },
  );
  const result = sourceReviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        {
          id: "merge-logo-cell",
          type: "mergeTableCells",
          blockId: ownerId,
          endBlockId: sourceId,
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  expect(result.skipped).toEqual([]);
  expect(result.applied).toHaveLength(1);
  const pending = await sourceReviewer.toBuffer();
  for (const decision of ["accept", "reject"] as const) {
    const reviewer = await FolioDocxReviewer.fromBuffer(pending.slice(0), {
      session: "canonical",
    });
    if (decision === "accept") reviewer.acceptAll();
    else reviewer.rejectAll();
    const archive = await ZipArchive.read(await reviewer.toBuffer());
    const main = archive.entry("word/document.xml");
    if (main === undefined)
      throw new TypeError("Expected the main document part.");
    const xml = await main.text();
    expect(xml.match(/<wp:docPr\b[^>]*\bid="27"/gu)).toHaveLength(1);
    expect(xml).not.toContain("<w:moveTo ");
    expect(xml).not.toContain("<w:moveFrom ");
    expect(archive.entry(path)).toBeDefined();
  }
});
