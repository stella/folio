/**
 * Render a Word table as markdown. Two output modes, picked automatically per
 * table: GFM for simple tables (no merged cells, no nested tables); inline HTML
 * `<table>` with `colspan`/`rowspan` when the table has `gridSpan`, `vMerge`, or
 * a nested table. Multi-paragraph cells join their paragraphs with `<br>` in
 * both modes. Ported from eigenpal/docx-editor PR #595.
 */

import { gridSpanInColumns } from "@stll/docx-core/model";

import {
  ALT_CHUNK_READER_DIAGNOSTIC,
  isAltChunkMarkup,
} from "../docx/altChunk";
import { getHyperlinkRuns } from "../docx/hyperlinkParser";
import {
  isOpaqueNestedRowMarkup,
  OPAQUE_REVISION_CARRIER_READER_DIAGNOSTIC,
  opaqueRevisionCarrierName,
} from "../docx/opaqueCarrier";
import {
  RELATIONSHIP_TYPES,
  resolveRelationshipIdOfType,
} from "../docx/relsParser";
import { calculateRowSpans } from "../docx/verticalMergeProjection";
import type {
  BlockContent,
  DocxPackage,
  Hyperlink,
  ParagraphContent,
  Run,
  Table,
  TableCell,
  TableRow,
  TrackedRunContent,
} from "../types/document";
import { decodeOoxmlSymbolCharacter } from "../utils/ooxmlSymbol";
import { countParagraphList } from "./countParagraphList";
import { escapeTableCell, inlineBreaksToHtml } from "./escape";
import { registerImage } from "./images";
import { numberNoteReference, pushWarning } from "./internals";
import { renderParagraph } from "./renderParagraph";
import type { RenderContext } from "./types";

/** Render a `Table` as markdown. Picks GFM vs HTML based on cell features. */
export function renderTable(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  table: Table,
): string {
  const { rows } = table;
  const diagnostics = [
    ...preservedCarrierDiagnostics(table.preserved?.children),
    ...rows.flatMap((row) =>
      preservedCarrierDiagnostics(row.preserved?.children),
    ),
  ];
  if (!rows.length) {
    return diagnostics.join("\n");
  }
  const rendered = needsHtmlFallback(rows)
    ? renderHtmlTable(ctx, pkg, table, true)
    : renderGfmTable(ctx, pkg, rows, true);
  return [rendered, ...diagnostics].filter(Boolean).join("\n\n");
}

const preservedCarrierDiagnostics = (
  children: readonly { xml: string }[] | undefined,
): string[] =>
  (children ?? []).flatMap(({ xml }) => {
    if (isAltChunkMarkup(xml)) {
      return [ALT_CHUNK_READER_DIAGNOSTIC];
    }
    if (opaqueRevisionCarrierName(xml) !== undefined) {
      return [OPAQUE_REVISION_CARRIER_READER_DIAGNOSTIC];
    }
    return isOpaqueNestedRowMarkup(xml)
      ? ["[Unsupported nested w:tr content]"]
      : [];
  });

function needsHtmlFallback(rows: TableRow[]): boolean {
  for (const row of rows) {
    for (const cell of row.cells) {
      if (gridSpanInColumns(cell.formatting?.gridSpan) > 1) {
        return true;
      }
      if (cell.formatting?.vMerge) {
        return true;
      }
      if (containsTable(cell.content)) {
        return true;
      }
    }
  }
  return false;
}

const containsTable = (blocks: readonly BlockContent[]): boolean =>
  blocks.some(
    (block) =>
      block.type === "table" ||
      (block.type === "blockSdt" && containsTable(block.content)),
  );

// ---------------------------------------------------------------------------
// GFM path
// ---------------------------------------------------------------------------

function renderGfmTable(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  rows: TableRow[],
  firstRowIsHeader: boolean,
): string {
  const cellTexts = rows.map((row) => renderGfmRow(ctx, pkg, row));
  let maxCols = 0;
  for (const cells of cellTexts) {
    if (cells.length > maxCols) {
      maxCols = cells.length;
    }
  }
  if (!maxCols) {
    return "";
  }

  const padded = cellTexts.map((row) => {
    const filled = row.slice();
    while (filled.length < maxCols) {
      filled.push("");
    }
    return filled;
  });

  const separator = `| ${Array.from({ length: maxCols }, () => "---").join(" | ")} |`;
  const lines: string[] = [];
  if (firstRowIsHeader) {
    const [header, ...body] = padded;
    if (header) {
      lines.push(toRowLine(header));
    }
    lines.push(separator);
    for (const row of body) {
      lines.push(toRowLine(row));
    }
  } else {
    lines.push(`| ${Array.from({ length: maxCols }, () => "").join(" | ")} |`);
    lines.push(separator);
    for (const row of padded) {
      lines.push(toRowLine(row));
    }
  }
  return lines.join("\n");
}

function toRowLine(cells: string[]): string {
  return `| ${cells.join(" | ")} |`;
}

function renderGfmRow(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  row: TableRow,
): string[] {
  const out: string[] = [];
  for (const cell of row.cells) {
    out.push(renderGfmCell(ctx, pkg, cell));
  }
  return out;
}

function renderGfmCell(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  cell: TableCell,
): string {
  ctx.listIndentWidths = [];
  const blocks: string[] = [];
  const renderBlocks = (content: readonly BlockContent[]): void => {
    for (const item of content) {
      switch (item.type) {
        case "paragraph": {
          const md = renderParagraph(ctx, pkg, item, "tableCell");
          if (md.trim()) {
            blocks.push(md);
          }
          break;
        }
        case "blockSdt":
        case "blockCustomXml":
          renderBlocks(item.content);
          break;
        case "table":
          break;
        case "preservedBlock":
          if (isAltChunkMarkup(item.xml)) {
            blocks.push(
              item.readerText === undefined
                ? ALT_CHUNK_READER_DIAGNOSTIC
                : `${ALT_CHUNK_READER_DIAGNOSTIC}\n${item.readerText}`,
            );
          } else if (opaqueRevisionCarrierName(item.xml) !== undefined) {
            blocks.push(OPAQUE_REVISION_CARRIER_READER_DIAGNOSTIC);
          } else if (isOpaqueNestedRowMarkup(item.xml)) {
            blocks.push("[Unsupported nested w:tr content]");
          }
          break;
        case "bookmarkStart":
        case "bookmarkEnd":
        case "commentRangeStart":
        case "commentRangeEnd":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        default: {
          const unsupported: never = item;
          return unsupported;
        }
      }
    }
  };
  renderBlocks(cell.content);
  return escapeTableCell(blocks.join("\n"));
}

// ---------------------------------------------------------------------------
// HTML path
// ---------------------------------------------------------------------------

function renderHtmlTable(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  table: Table,
  firstRowIsHeader: boolean,
): string {
  // The readers' own vertical-merge projection: a continuation joins its
  // restart only where they hide it, so a cell they list keeps its text here.
  const rowSpans = calculateRowSpans(table);
  const out: string[] = ["<table>"];
  for (const [rowIdx, row] of table.rows.entries()) {
    const tag = firstRowIsHeader && rowIdx === 0 ? "th" : "td";
    out.push("  <tr>");
    let gridCol = row.formatting?.gridBefore ?? 0;
    for (const cell of row.cells) {
      const colspan = gridSpanInColumns(cell.formatting?.gridSpan);
      const span = rowSpans.get(`${rowIdx}-${gridCol}`);
      gridCol += colspan;
      if (span?.skip === true) {
        continue;
      }
      const rowspan = span?.rowSpan ?? 1;
      const attrs: string[] = [];
      if (colspan > 1) {
        attrs.push(`colspan="${colspan}"`);
      }
      if (rowspan > 1) {
        attrs.push(`rowspan="${rowspan}"`);
      }
      const attrStr = attrs.length ? ` ${attrs.join(" ")}` : "";
      out.push(
        `    <${tag}${attrStr}>${renderHtmlCell(ctx, pkg, cell)}</${tag}>`,
      );
    }
    out.push("  </tr>");
  }
  out.push("</table>");
  return out.join("\n");
}

function renderHtmlCell(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  cell: TableCell,
): string {
  const parts: string[] = [];
  const renderBlocks = (content: readonly BlockContent[]): void => {
    for (const item of content) {
      switch (item.type) {
        case "paragraph": {
          const inner = renderHtmlInline(ctx, pkg, item.content, item.paraId);
          const { visibleList, label } = countParagraphList(ctx, pkg, item);
          const marker =
            visibleList === undefined || label === undefined
              ? ""
              : escapeHtml(visibleList.isBullet ? "-" : label);
          const paragraph =
            marker && inner ? `${marker} ${inner}` : marker || inner;
          if (paragraph) parts.push(paragraph);
          break;
        }
        case "table": {
          // Nested tables inside an HTML cell stay HTML: GFM is not parsed inside
          // HTML blocks, so a pipe-table here would render as literal text.
          const nested = renderHtmlTable(ctx, pkg, item, true);
          if (nested) {
            parts.push(nested);
          }
          break;
        }
        case "blockSdt":
        case "blockCustomXml":
          renderBlocks(item.content);
          break;
        case "preservedBlock":
          if (isAltChunkMarkup(item.xml)) {
            parts.push(
              item.readerText === undefined
                ? ALT_CHUNK_READER_DIAGNOSTIC
                : `${ALT_CHUNK_READER_DIAGNOSTIC} ${inlineBreaksToHtml(escapeHtml(item.readerText))}`,
            );
          } else if (opaqueRevisionCarrierName(item.xml) !== undefined) {
            parts.push(OPAQUE_REVISION_CARRIER_READER_DIAGNOSTIC);
          } else if (isOpaqueNestedRowMarkup(item.xml)) {
            parts.push("[Unsupported nested w:tr content]");
          }
          break;
        case "bookmarkStart":
        case "bookmarkEnd":
        case "commentRangeStart":
        case "commentRangeEnd":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        default: {
          const unsupported: never = item;
          return unsupported;
        }
      }
    }
  };
  renderBlocks(cell.content);
  return parts.join("<br>");
}

// ---------------------------------------------------------------------------
// HTML inline rendering for table cells. Markdown is not parsed inside HTML
// blocks, so cells inside an HTML `<table>` emit HTML tags for marks and links.
// ---------------------------------------------------------------------------

function escapeHtml(text: string): string {
  return text
    .replace(/&/gu, "&amp;")
    .replace(/</gu, "&lt;")
    .replace(/>/gu, "&gt;")
    .replace(/"/gu, "&quot;");
}

const hasUnderline = (f: Run["formatting"]): boolean =>
  Boolean(f?.underline?.style && f.underline.style !== "none");

const htmlFormattingKey = (run: Run): string => {
  const f = run.formatting;
  return `${f?.bold ? "b" : ""}${f?.italic ? "i" : ""}${f?.strike ? "s" : ""}${hasUnderline(f) ? "u" : ""}`;
};

const hyperlinkTarget = (link: Hyperlink): string =>
  link.href ?? (link.anchor ? `#${link.anchor}` : "");

/**
 * Join neighbouring runs with the same HTML formatting (dropping hidden runs)
 * and neighbouring hyperlinks with the same non-empty address. Every other item
 * (tracked changes, comment markers, fields, etc.) passes through unchanged and
 * ends any open group. Collects each group before building the merged object so
 * long runs stay linear in time, and never mutates the input document.
 */
function joinedInline<T extends ParagraphContent>(items: readonly T[]): T[] {
  const out: T[] = [];
  let index = 0;
  while (index < items.length) {
    const item = items[index];
    if (!item) {
      index += 1;
      continue;
    }
    if (item.type === "run") {
      if (item.formatting?.hidden) {
        index += 1;
        continue;
      }
      const key = htmlFormattingKey(item);
      let end = index + 1;
      let grouped = false;
      while (end < items.length) {
        const next = items[end];
        if (next?.type !== "run") break;
        if (next.formatting?.hidden) {
          end += 1;
          continue;
        }
        if (htmlFormattingKey(next) !== key) break;
        grouped = true;
        end += 1;
      }
      if (!grouped) {
        out.push(item);
      } else {
        const content: Run["content"] = [];
        for (let i = index; i < end; i += 1) {
          const member = items[i];
          if (member?.type === "run" && !member.formatting?.hidden) {
            for (const part of member.content) {
              content.push(part);
            }
          }
        }
        out.push({ ...item, content });
      }
      index = end;
      continue;
    }
    if (item.type === "hyperlink") {
      const target = hyperlinkTarget(item);
      if (!target) {
        out.push(item);
        index += 1;
        continue;
      }
      let end = index + 1;
      let grouped = false;
      while (end < items.length) {
        const next = items[end];
        if (next?.type === "run" && next.formatting?.hidden) {
          end += 1;
          continue;
        }
        if (next?.type !== "hyperlink" || hyperlinkTarget(next) !== target) {
          break;
        }
        grouped = true;
        end += 1;
      }
      if (!grouped) {
        out.push(item);
      } else {
        const children: Hyperlink["children"] = [];
        for (let i = index; i < end; i += 1) {
          const member = items[i];
          if (member?.type === "hyperlink") {
            for (const child of member.children) {
              children.push(child);
            }
          }
        }
        out.push({ ...item, children });
      }
      index = end;
      continue;
    }
    out.push(item);
    index += 1;
  }
  return out;
}

function renderHtmlInline(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  content: readonly ParagraphContent[],
  paraId: string | undefined,
): string {
  let out = "";
  for (const item of joinedInline(content)) {
    switch (item.type) {
      case "run":
        out += renderHtmlRun(ctx, pkg, item, paraId);
        break;
      case "hyperlink":
        out += renderHtmlHyperlink(ctx, pkg, item, paraId);
        break;
      case "insertion":
      case "moveTo": {
        const inner = renderHtmlChildren(ctx, pkg, item.content, paraId);
        out +=
          ctx.opts.trackedChanges === "annotate"
            ? `<ins>${inner}</ins>`
            : inner;
        break;
      }
      case "deletion":
      case "moveFrom":
        if (ctx.opts.trackedChanges === "annotate") {
          out += `<del>${renderHtmlChildren(ctx, pkg, item.content, paraId)}</del>`;
        }
        break;
      case "simpleField":
      case "complexField": {
        const runs =
          item.type === "simpleField" ? item.content : item.fieldResult;
        out += renderHtmlChildren(ctx, pkg, runs, paraId);
        break;
      }
      // A content control states what its text is bound to and a bidirectional
      // wrapper states how it is laid out; an HTML cell carries neither, so
      // both are read through to the text itself.
      case "inlineSdt":
      case "inlineWrapper":
        out += renderHtmlInline(ctx, pkg, item.content, paraId);
        break;
      case "mathEquation":
        // Markdown can't carry OMML; emit the plain-text fallback when present.
        if (item.plainText) {
          out += escapeHtml(item.plainText);
        }
        break;
      default:
        // Range markers carry no visible payload inside table cells.
        break;
    }
  }
  return out;
}

function renderHtmlChildren(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  children: readonly TrackedRunContent[],
  paraId: string | undefined,
): string {
  return joinedInline(children)
    .map((child): string => {
      switch (child.type) {
        case "run":
          return renderHtmlRun(ctx, pkg, child, paraId);
        case "hyperlink":
          return renderHtmlHyperlink(ctx, pkg, child, paraId);
        case "mathEquation":
          return child.plainText ? escapeHtml(child.plainText) : "";
        // A transparent wrapper carries the revision's text; reading through
        // it is the only way that text reaches the cell.
        case "inlineWrapper":
        case "inlineSdt":
        case "simpleField":
        case "complexField":
        case "insertion":
        case "deletion":
        case "moveFrom":
        case "moveTo":
          return renderHtmlInline(ctx, pkg, [child], paraId);
        // A range boundary carries no text, and neither does markup folio kept
        // as bytes: a capture is not read, so it has no words to render.
        case "bookmarkStart":
        case "bookmarkEnd":
        case "commentRangeStart":
        case "commentRangeEnd":
        case "commentReference":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
        case "preservedInline":
          return "";
        default: {
          const unrendered: never = child;
          return unrendered;
        }
      }
    })
    .join("");
}

function renderHtmlRun(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  run: Run,
  paraId: string | undefined,
): string {
  // Hidden text (`w:vanish`) is suppressed in Word's normal view; drop it.
  if (run.formatting?.hidden) {
    return "";
  }
  let text = "";
  for (const item of run.content) {
    switch (item.type) {
      case "text":
        text += escapeHtml(item.text);
        break;
      case "tab":
        text += "\t";
        break;
      case "break":
        // A page break is no text in the cell (see renderRunContent).
        if (item.breakType !== "page") text += "<br>";
        break;
      case "symbol":
        text += escapeHtml(decodeOoxmlSymbolCharacter(item.char) ?? item.char);
        break;
      case "noBreakHyphen":
        text += "&#8209;";
        break;
      case "preservedXml":
        text += escapeHtml(item.text);
        break;
      case "softHyphen":
        break;
      case "drawing": {
        const ref = resolveRelationshipIdOfType(
          pkg?.relationships,
          item.image.rId,
          RELATIONSHIP_TYPES.image,
        );
        const media =
          ref.status === "resolved"
            ? pkg?.media?.get(ref.relationship.target)
            : undefined;
        if (media) {
          const reg = registerImage(ctx, media, item.image, paraId);
          const alt = reg.alt ? escapeHtml(reg.alt) : "";
          text += `<img src="${escapeHtml(reg.virtualPath)}" alt="${alt}">`;
          break;
        }
        if (item.image.src) {
          const alt = escapeHtml(
            item.image.alt ?? item.image.title ?? item.image.filename ?? "",
          );
          text += `<img src="${escapeHtml(item.image.src)}" alt="${alt}">`;
          break;
        }
        pushWarning(
          ctx,
          `image rId=${item.image.rId ?? "(absent)"} not resolvable`,
        );
        break;
      }
      case "footnoteRef":
      case "endnoteRef": {
        if (ctx.opts.footnotes === "strip") {
          break;
        }
        const marker = numberNoteReference(
          ctx,
          item.type === "endnoteRef" ? "endnote" : "footnote",
          item.id,
        );
        text += `<sup>${marker}</sup>`;
        break;
      }
      case "noteMarker":
        break;
      default:
        break;
    }
  }
  if (!text) {
    return "";
  }
  const f = run.formatting;
  if (!f) {
    return text;
  }
  if (f.bold) {
    text = `<strong>${text}</strong>`;
  }
  if (f.italic) {
    text = `<em>${text}</em>`;
  }
  if (f.strike) {
    text = `<s>${text}</s>`;
  }
  if (hasUnderline(f)) {
    text = `<u>${text}</u>`;
  }
  return text;
}

function renderHtmlHyperlink(
  ctx: RenderContext,
  pkg: DocxPackage | undefined,
  link: Hyperlink,
  paraId: string | undefined,
): string {
  // Hyperlink.children may include BookmarkStart/End markers; only runs
  // contribute visible content, and a transparent wrapper is read through to
  // the runs it holds.
  const inner = joinedInline(getHyperlinkRuns(link))
    .map((run) => renderHtmlRun(ctx, pkg, run, paraId))
    .join("");
  if (!inner) {
    return "";
  }
  const href = hyperlinkTarget(link);
  if (!href) {
    return inner;
  }
  return `<a href="${escapeHtml(href)}">${inner}</a>`;
}
