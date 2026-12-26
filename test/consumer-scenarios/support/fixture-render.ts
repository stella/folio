/**
 * Writes a fixture spec (support/fixture-spec.ts) as a WordprocessingML
 * package, the way a desktop editor writes each feature: complex fields as
 * `w:fldChar` runs, replies in `commentsExtended`, stacked revisions as a
 * deletion inside an insertion, moves with their named range markers.
 *
 * Total: any spec renders, including one a shrinker cut. What a cut leaves
 * dangling is repaired, never refused: a bookmark or move missing its other
 * end, a comment anchor whose comment is gone, a reply whose parent is gone,
 * a vertical merge with nothing above it, a cell or section without a final
 * paragraph. Every paragraph carries a `w14:paraId` derived from its spec id,
 * so a flow names fixture blocks by id across runs. Imports nothing from folio.
 */

import {
  type BlockSpec,
  bodyParagraphs,
  type CellSpec,
  type FieldSpec,
  type FixtureSpec,
  type Inline,
  inlinesOf,
  type ParagraphSpec,
  type Revision,
  type SectionSpec,
  SPEC_AUTHORS,
  SPEC_DATES,
  type StoryRefs,
  type TableSpec,
} from "./fixture-spec.ts";
import {
  escapeXml,
  type PackagePart,
  type PackageRelationship,
  relationshipType,
  storyPartXml,
  wordPackage,
} from "./structure-fixtures.ts";

const WP_NS =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const WPS_NS =
  "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml";
const DOCUMENT_NAMESPACES = `xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}"`;

const CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";

/** A 1x1 transparent PNG. */
const PNG = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==",
  ),
  (char) => char.charCodeAt(0),
);

const STYLES =
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="CommentText"><w:name w:val="annotation text"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>';

/** The `w14:paraId` of the paragraph with spec id `id`. */
export const specParaId = (id: number): string =>
  (0x1000_0000 + id).toString(16).toUpperCase().padStart(8, "0");

type Context = {
  nextId: () => number;
  /** Bookmarks and moves whose two ends both render, start first. */
  pairedBookmarks: ReadonlySet<string>;
  pairedMoves: ReadonlySet<string>;
  /** Bookmark and move names to the id their markers share. */
  markerIds: Map<string, number>;
  /** Comments that render, by spec id, with their replies. */
  comments: ReadonlyMap<number, number[]>;
  anchored: Set<number>;
  links: Map<string, string>;
  images: Set<number>;
  drawings: () => number;
  /** Rendering a header or footer: only text, revisions and fields. */
  story: boolean;
};

const revisionAttributes = (ctx: Context, rev: Revision): string =>
  `w:id="${ctx.nextId()}" w:author="${escapeXml(SPEC_AUTHORS[rev.author % SPEC_AUTHORS.length] ?? "")}" w:date="${SPEC_DATES[rev.date % SPEC_DATES.length] ?? ""}"`;

const rPr = (properties: string): string =>
  properties === "" ? "" : `<w:rPr>${properties}</w:rPr>`;
const textRun = (text: string, properties = ""): string =>
  `<w:r>${rPr(properties)}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;
const deletedTextRun = (text: string): string =>
  `<w:r><w:delText xml:space="preserve">${escapeXml(text)}</w:delText></w:r>`;

const complexField = (field: FieldSpec, nested?: FieldSpec): string => {
  const instr = (text: string): string =>
    `<w:r><w:instrText xml:space="preserve">${escapeXml(text)}</w:instrText></w:r>`;
  const char = (type: "begin" | "separate" | "end"): string =>
    `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  // A nested field is the true text of the outer instruction: `IF c "{ inner }" ""`.
  const instruction =
    nested === undefined
      ? instr(` ${field.instr} `)
      : instr(` ${field.instr} "`) + complexField(nested) + instr('" "" ');
  return (
    char("begin") +
    instruction +
    char("separate") +
    textRun(field.result) +
    char("end")
  );
};

const drawing = (ctx: Context, media: number): string => {
  ctx.images.add(media);
  const id = ctx.drawings();
  const extent = 'cx="457200" cy="457200"';
  return (
    `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent ${extent}/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="Picture ${id}"/>` +
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
    `<a:graphic><a:graphicData uri="${PIC_NS}"><pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="0" name="image${media + 1}.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rIdImage${media + 1}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
  );
};

type TextBoxSpec = Extract<Inline, { t: "textBox" }>;

/** A text box as a drawing, and as the older picture that restates it. */
const textBox = (
  ctx: Context,
  { id: paragraph, text }: TextBoxSpec,
): string => {
  const id = ctx.drawings();
  const extent = 'cx="1828800" cy="457200"';
  const content = `<w:txbxContent><w:p w14:paraId="${specParaId(paragraph)}">${textRun(text)}</w:p></w:txbxContent>`;
  return (
    `<w:r><mc:AlternateContent xmlns:mc="${MC_NS}"><mc:Choice xmlns:wps="${WPS_NS}" Requires="wps">` +
    `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent ${extent}/>` +
    `<wp:docPr id="${id}" name="Text Box ${id}"/><a:graphic><a:graphicData uri="${WPS_NS}">` +
    `<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>` +
    `<wps:txbx>${content}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>` +
    `<mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="Text Box ${id}" style="width:144pt;height:36pt"><v:textbox>${content}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`
  );
};

const markerId = (ctx: Context, name: string): number => {
  let id = ctx.markerIds.get(name);
  if (id === undefined) {
    id = ctx.nextId();
    ctx.markerIds.set(name, id);
  }
  return id;
};

/** How a tracked row's own text renders: inside the row's revision. */
type RowRevision = { kind: "ins" | "del"; rev: Revision } | undefined;

const renderInline = (ctx: Context, item: Inline, row: RowRevision): string => {
  switch (item.t) {
    case "text": {
      const properties =
        (item.bold === true ? "<w:b/>" : "") +
        (item.italic === true ? "<w:i/>" : "");
      if (row === undefined) return textRun(item.text, properties);
      return row.kind === "ins"
        ? `<w:ins ${revisionAttributes(ctx, row.rev)}>${textRun(item.text, properties)}</w:ins>`
        : `<w:del ${revisionAttributes(ctx, row.rev)}>${deletedTextRun(item.text)}</w:del>`;
    }
    case "proofing": {
      const text = renderInline(ctx, { t: "text", text: item.text }, row);
      return `<w:proofErr w:type="spellStart"/>${text}<w:proofErr w:type="spellEnd"/>`;
    }
    case "ins":
      return item.deletedBy === undefined
        ? `<w:ins ${revisionAttributes(ctx, item.rev)}>${textRun(item.text)}</w:ins>`
        : `<w:ins ${revisionAttributes(ctx, item.rev)}><w:del ${revisionAttributes(ctx, item.deletedBy)}>${deletedTextRun(item.text)}</w:del></w:ins>`;
    case "del":
      return `<w:del ${revisionAttributes(ctx, item.rev)}>${deletedTextRun(item.text)}</w:del>`;
    case "format":
      return `<w:r><w:rPr><w:b/><w:rPrChange ${revisionAttributes(ctx, item.rev)}><w:rPr/></w:rPrChange></w:rPr><w:t xml:space="preserve">${escapeXml(item.text)}</w:t></w:r>`;
    case "simpleField":
      return `<w:fldSimple w:instr="${escapeXml(` ${item.field.instr} `).replaceAll('"', "&quot;")}">${textRun(item.field.result)}</w:fldSimple>`;
    case "field":
      return complexField(item.field, item.nested);
    case "control": {
      const content = item.content
        .map((inner) => renderInline(ctx, inner, row))
        .join("");
      if (ctx.story) return content;
      return (
        `<w:sdt><w:sdtPr><w:alias w:val="${escapeXml(item.tag)}"/><w:tag w:val="${escapeXml(item.tag)}"/><w:id w:val="${ctx.nextId()}"/>` +
        (item.lock === undefined ? "" : `<w:lock w:val="${item.lock}"/>`) +
        `</w:sdtPr><w:sdtContent>${content === "" ? textRun("") : content}</w:sdtContent></w:sdt>`
      );
    }
    case "link": {
      const run = textRun(item.text, '<w:rStyle w:val="Hyperlink"/>');
      if (ctx.story) return textRun(item.text);
      if (item.url !== undefined) {
        let rId = ctx.links.get(item.url);
        if (rId === undefined) {
          rId = `rIdLink${ctx.links.size + 1}`;
          ctx.links.set(item.url, rId);
        }
        return `<w:hyperlink r:id="${rId}" w:history="1">${run}</w:hyperlink>`;
      }
      return `<w:hyperlink w:anchor="${escapeXml(item.anchor ?? "")}" w:history="1">${run}</w:hyperlink>`;
    }
    case "image":
      return ctx.story ? "" : drawing(ctx, Math.max(0, Math.floor(item.media)));
    case "textBox":
      return ctx.story ? "" : textBox(ctx, item);
    case "bookmarkStart":
      return ctx.pairedBookmarks.has(item.name)
        ? `<w:bookmarkStart w:id="${markerId(ctx, `bookmark:${item.name}`)}" w:name="${escapeXml(item.name)}"/>`
        : "";
    case "bookmarkEnd":
      return ctx.pairedBookmarks.has(item.name)
        ? `<w:bookmarkEnd w:id="${markerId(ctx, `bookmark:${item.name}`)}"/>`
        : "";
    case "comment": {
      const content = item.content
        .map((inner) => renderInline(ctx, inner, row))
        .join("");
      const replies = ctx.comments.get(item.comment);
      if (ctx.story || replies === undefined || ctx.anchored.has(item.comment))
        return content;
      ctx.anchored.add(item.comment);
      // Every reply is anchored on its parent's range.
      const thread = [item.comment, ...replies];
      return (
        thread.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join("") +
        content +
        thread
          .map(
            (id) =>
              `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`,
          )
          .join("")
      );
    }
    case "moveFrom":
    case "moveTo": {
      const from = item.t === "moveFrom";
      if (ctx.story || !ctx.pairedMoves.has(item.name))
        // The other end is gone: what is left is a plain deletion or insertion.
        return from
          ? `<w:del ${revisionAttributes(ctx, item.rev)}>${deletedTextRun(item.text)}</w:del>`
          : `<w:ins ${revisionAttributes(ctx, item.rev)}>${textRun(item.text)}</w:ins>`;
      const tag = from ? "moveFrom" : "moveTo";
      const range = markerId(ctx, `${tag}:${item.name}`);
      const author = `w:author="${escapeXml(SPEC_AUTHORS[item.rev.author % SPEC_AUTHORS.length] ?? "")}" w:date="${SPEC_DATES[item.rev.date % SPEC_DATES.length] ?? ""}"`;
      return (
        `<w:${tag}RangeStart w:id="${range}" ${author} w:name="${escapeXml(item.name)}"/>` +
        `<w:${tag} ${revisionAttributes(ctx, item.rev)}>${from ? deletedTextRun(item.text) : textRun(item.text)}</w:${tag}>` +
        `<w:${tag}RangeEnd w:id="${range}"/>`
      );
    }
  }
};

const STORY_TYPES = ["default", "first", "even"] as const;

const sectionProperties = (
  section: SectionSpec,
  headers: readonly string[],
  footers: readonly string[],
): string => {
  const references = (
    kind: "header" | "footer",
    refs: StoryRefs | undefined,
    ids: readonly string[],
  ): string =>
    STORY_TYPES.map((type) => {
      const index = refs?.[type];
      const rId = index === undefined ? undefined : ids[index];
      return rId === undefined
        ? ""
        : `<w:${kind}Reference w:type="${type}" r:id="${rId}"/>`;
    }).join("");
  const [short, long] =
    section.size === "Letter" ? [12240, 15840] : [11906, 16838];
  const size =
    section.landscape === true
      ? `<w:pgSz w:w="${long}" w:h="${short}" w:orient="landscape"/>`
      : `<w:pgSz w:w="${short}" w:h="${long}"/>`;
  const columns = Math.max(1, Math.floor(section.columns ?? 1));
  return (
    "<w:sectPr>" +
    references("header", section.headers, headers) +
    references("footer", section.footers, footers) +
    '<w:type w:val="nextPage"/>' +
    size +
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
    (columns > 1
      ? `<w:cols w:num="${columns}" w:space="708"/>`
      : '<w:cols w:space="708"/>') +
    (section.titlePg === true ? "<w:titlePg/>" : "") +
    "</w:sectPr>"
  );
};

const renderParagraph = (
  ctx: Context,
  p: ParagraphSpec,
  { row, sectPr = "" }: { row?: RowRevision; sectPr?: string } = {},
): string => {
  const mark = p.mark ?? row;
  const markXml =
    mark === undefined
      ? ""
      : `<w:rPr><w:${mark.kind} ${revisionAttributes(ctx, mark.rev)}/></w:rPr>`;
  const style =
    p.style === undefined || ctx.story ? "" : `<w:pStyle w:val="${p.style}"/>`;
  const change =
    p.pPrChange === undefined || ctx.story
      ? { jc: "", record: "" }
      : {
          jc: `<w:jc w:val="${p.pPrChange.align}"/>`,
          record: `<w:pPrChange ${revisionAttributes(ctx, p.pPrChange.rev)}><w:pPr>${style}</w:pPr></w:pPrChange>`,
        };
  const pPr = style + change.jc + markXml + sectPr + change.record;
  return (
    `<w:p w14:paraId="${specParaId(p.id)}">` +
    (pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`) +
    p.content.map((item) => renderInline(ctx, item, row)).join("") +
    "</w:p>"
  );
};

/** A cell's blocks always end on a paragraph; one with none gets an empty one. */
const cellBlocks = (ctx: Context, cell: CellSpec): CellSpec["blocks"] =>
  cell.blocks.at(-1)?.k === "p"
    ? cell.blocks
    : [...cell.blocks, { k: "p", id: 0x0ff_0000 + ctx.nextId(), content: [] }];

/** A cell's vertical merge; a merge continues only a cell above it, so the first row starts none. */
const mergeXml = (cell: CellSpec, row: number): string => {
  if (cell.vMerge === "restart") return '<w:vMerge w:val="restart"/>';
  return cell.vMerge === "continue" && row > 0 ? "<w:vMerge/>" : "";
};

const renderTable = (ctx: Context, table: TableSpec): string => {
  const rows = table.rows.filter((row) => row.cells.length > 0);
  if (rows.length === 0) return "";
  const widths = rows.map((row) =>
    row.cells.reduce((sum, cell) => sum + Math.max(1, cell.span ?? 1), 0),
  );
  const grid = Math.max(...widths);
  const body = rows
    .map((row, r) => {
      const width = widths[r] ?? grid;
      const trPr =
        (width < grid ? `<w:gridAfter w:val="${grid - width}"/>` : "") +
        "<w:cantSplit/>" +
        (row.tracked === undefined
          ? ""
          : `<w:${row.tracked.kind} ${revisionAttributes(ctx, row.tracked.rev)}/>`);
      const cells = row.cells
        .map((cell) => {
          const span = Math.max(1, cell.span ?? 1);
          const merge = mergeXml(cell, r);
          const tc =
            `<w:tc><w:tcPr><w:tcW w:w="${2000 * span}" w:type="dxa"/>` +
            (span > 1 ? `<w:gridSpan w:val="${span}"/>` : "") +
            merge +
            "</w:tcPr>" +
            cellBlocks(ctx, cell)
              .map((block) =>
                block.k === "p"
                  ? renderParagraph(ctx, block, { row: row.tracked })
                  : renderTable(ctx, block),
              )
              .join("") +
            "</w:tc>";
          return cell.control === undefined
            ? tc
            : `<w:sdt><w:sdtPr><w:tag w:val="${escapeXml(cell.control)}"/><w:id w:val="${ctx.nextId()}"/></w:sdtPr><w:sdtContent>${tc}</w:sdtContent></w:sdt>`;
        })
        .join("");
      return `<w:tr><w:trPr>${trPr}</w:trPr>${cells}</w:tr>`;
    })
    .join("");
  return (
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0"/></w:tblPr>' +
    `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(grid)}</w:tblGrid>${body}</w:tbl>`
  );
};

const renderBlock = (ctx: Context, block: BlockSpec): string => {
  switch (block.k) {
    case "p":
      return renderParagraph(ctx, block);
    case "tbl":
      return renderTable(ctx, block);
    case "sdt": {
      const inner = block.blocks.map((p) => renderParagraph(ctx, p)).join("");
      if (inner === "") return "";
      return `<w:sdt><w:sdtPr><w:alias w:val="${escapeXml(block.tag)}"/><w:tag w:val="${escapeXml(block.tag)}"/><w:id w:val="${ctx.nextId()}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
    }
  }
};

/** Names whose two ends both appear in the body, the start first. */
const pairedNames = (
  spec: FixtureSpec,
  start: Inline["t"],
  end: Inline["t"],
): Set<string> => {
  const starts = new Map<string, number>();
  const paired = new Set<string>();
  let position = 0;
  for (const p of bodyParagraphs(spec))
    for (const item of inlinesOf(p.content)) {
      position += 1;
      if (!("name" in item)) continue;
      if (item.t === start && !starts.has(item.name))
        starts.set(item.name, position);
      else if (item.t === end && (starts.get(item.name) ?? Infinity) < position)
        paired.add(item.name);
    }
  return paired;
};

/** The comments that render, each with its replies: a reply to a missing comment goes. */
const commentThreads = (spec: FixtureSpec): Map<number, number[]> => {
  const ids = new Set<number>();
  const threads = new Map<number, number[]>();
  for (const comment of spec.comments) {
    if (ids.has(comment.id)) continue;
    ids.add(comment.id);
    if (comment.parent === undefined) threads.set(comment.id, []);
  }
  for (const comment of spec.comments)
    if (comment.parent !== undefined)
      threads.get(comment.parent)?.push(comment.id);
  return threads;
};

export type RenderedFixture = {
  bytes: Uint8Array;
  /** The paraIds of every paragraph of the body, headers and footers. */
  paraIds: Set<string>;
};

/** The package `spec` describes. */
export const renderFixtureSpec = async (
  spec: FixtureSpec,
): Promise<RenderedFixture> => {
  let id = 0;
  let drawingId = 0;
  const ctx: Context = {
    nextId: () => {
      id += 1;
      return id;
    },
    pairedBookmarks: pairedNames(spec, "bookmarkStart", "bookmarkEnd"),
    // A move whose destination comes first is still a move: pair either way round.
    pairedMoves: new Set([
      ...pairedNames(spec, "moveFrom", "moveTo"),
      ...pairedNames(spec, "moveTo", "moveFrom"),
    ]),
    markerIds: new Map(),
    comments: commentThreads(spec),
    anchored: new Set(),
    links: new Map(),
    images: new Set(),
    drawings: () => {
      drawingId += 1;
      return drawingId;
    },
    story: false,
  };
  const parts: PackagePart[] = [];
  const relationships: PackageRelationship[] = [];
  const storyIds = (kind: "header" | "footer", stories: ParagraphSpec[][]) =>
    stories.map((story, index) => {
      const rId = `rId${kind === "header" ? "Header" : "Footer"}${index + 1}`;
      const name = `word/${kind}${index + 1}.xml`;
      const content = (
        story.length === 0
          ? [{ k: "p" as const, id: 0x0fe_0000 + index, content: [] }]
          : story
      )
        .map((p) => renderParagraph({ ...ctx, story: true }, p))
        .join("");
      parts.push({
        name,
        data: storyPartXml(kind === "header" ? "w:hdr" : "w:ftr", content),
        contentType: `${CONTENT_TYPE}.${kind}+xml`,
      });
      relationships.push({
        id: rId,
        type: relationshipType(kind),
        target: `${kind}${index + 1}.xml`,
      });
      return rId;
    });
  const headers = storyIds("header", spec.headers);
  const footers = storyIds("footer", spec.footers);

  const sections =
    spec.sections.length === 0
      ? [{ blocks: [], size: "A4" as const }]
      : spec.sections;
  const body = sections
    .map((section, index) => {
      const last = index === sections.length - 1;
      const blocks: BlockSpec[] =
        section.blocks.at(-1)?.k === "p"
          ? section.blocks
          : [
              ...section.blocks,
              { k: "p", id: 0x0fd_0000 + index, content: [] },
            ];
      const sectPr = sectionProperties(section, headers, footers);
      return blocks
        .map((block, at) =>
          !last && at === blocks.length - 1 && block.k === "p"
            ? renderParagraph(ctx, block, { sectPr })
            : renderBlock(ctx, block),
        )
        .join("");
    })
    .join("");
  const finalSectPr = sectionProperties(
    sections.at(-1) as SectionSpec,
    headers,
    footers,
  );

  // Comments, in spec order, the ones that anchored only.
  const rendered = spec.comments.filter(
    (comment, index, all) =>
      all.findIndex((other) => other.id === comment.id) === index &&
      (ctx.anchored.has(comment.id) ||
        (comment.parent !== undefined && ctx.anchored.has(comment.parent))),
  );
  if (rendered.length > 0) {
    const byId = new Map(rendered.map((comment) => [comment.id, comment]));
    parts.push(
      {
        name: "word/comments.xml",
        data: storyPartXml(
          "w:comments",
          rendered
            .map((comment) => {
              const author =
                SPEC_AUTHORS[comment.author % SPEC_AUTHORS.length] ?? "";
              return (
                `<w:comment w:id="${comment.id}" w:author="${escapeXml(author)}" w:date="${SPEC_DATES[comment.date % SPEC_DATES.length] ?? ""}" w:initials="${escapeXml(
                  author
                    .split(" ")
                    .map((word) => word[0])
                    .join(""),
                )}">` +
                `<w:p w14:paraId="${specParaId(comment.paraId)}"><w:pPr><w:pStyle w:val="CommentText"/></w:pPr>` +
                '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>' +
                `${textRun(comment.text)}</w:p></w:comment>`
              );
            })
            .join(""),
        ),
        contentType: `${CONTENT_TYPE}.comments+xml`,
      },
      {
        name: "word/commentsExtended.xml",
        data:
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="${W15_NS}">` +
          rendered
            .map((comment) => {
              const parent =
                comment.parent === undefined
                  ? undefined
                  : byId.get(comment.parent);
              return `<w15:commentEx w15:paraId="${specParaId(comment.paraId)}"${parent === undefined ? "" : ` w15:paraIdParent="${specParaId(parent.paraId)}"`} w15:done="${comment.done === true ? 1 : 0}"/>`;
            })
            .join("") +
          "</w15:commentsEx>",
        contentType: `${CONTENT_TYPE}.commentsExtended+xml`,
      },
    );
    relationships.push(
      {
        id: "rIdComments",
        type: relationshipType("comments"),
        target: "comments.xml",
      },
      {
        id: "rIdCommentsExtended",
        type: "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
        target: "commentsExtended.xml",
      },
    );
  }
  for (const media of [...ctx.images].sort((a, b) => a - b)) {
    parts.push({ name: `word/media/image${media + 1}.png`, data: PNG });
    relationships.push({
      id: `rIdImage${media + 1}`,
      type: relationshipType("image"),
      target: `media/image${media + 1}.png`,
    });
  }
  for (const [url, rId] of ctx.links)
    relationships.push({
      id: rId,
      type: relationshipType("hyperlink"),
      target: url,
      external: true,
    });
  if (
    sections.some(
      (section) =>
        section.headers?.even !== undefined ||
        section.footers?.even !== undefined,
    )
  ) {
    parts.push({
      name: "word/settings.xml",
      data: storyPartXml("w:settings", "<w:evenAndOddHeaders/>"),
      contentType: `${CONTENT_TYPE}.settings+xml`,
    });
    relationships.push({
      id: "rIdSettings",
      type: relationshipType("settings"),
      target: "settings.xml",
    });
  }

  const paraIds = new Set<string>();
  for (const p of bodyParagraphs(spec)) {
    paraIds.add(specParaId(p.id));
    for (const item of inlinesOf(p.content))
      if (item.t === "textBox") paraIds.add(specParaId(item.id));
  }
  for (const story of [...spec.headers, ...spec.footers])
    for (const p of story) paraIds.add(specParaId(p.id));
  const bytes = await wordPackage({
    body,
    sectPr: finalSectPr,
    namespaces: DOCUMENT_NAMESPACES,
    styles: STYLES,
    parts,
    relationships,
    defaults: ctx.images.size > 0 ? { png: "image/png" } : {},
  });
  return { bytes, paraIds };
};
