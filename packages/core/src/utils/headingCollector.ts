import type { Node as PMNode } from "prosemirror-model";

import {
  type BuiltInStyleIndex,
  resolveHeadingLevel,
} from "../docx/builtInStyles";
import { readOutlineLevelAttr } from "../prosemirror/outlineLevelAttr";

/**
 * Information about a heading found in the document.
 */
export type HeadingInfo = {
  /**
   * Outline identity within this editing session: the paragraph's `paraId`,
   * which the editor allocates for every body paragraph and which survives
   * edits elsewhere in the document. A paragraph without one, or whose
   * `paraId` an earlier heading already took, is identified by position.
   */
  id: string;
  /** The text content of the heading */
  text: string;
  /** Outline level (0 = Heading 1, 1 = Heading 2, etc.) */
  level: number;
  /** ProseMirror document position of the paragraph node */
  pmPos: number;
  /** 1-indexed page number, filled in by the editor once layout is known. */
  pageNumber?: number | null;
};

/** Not hex, so it cannot collide with a `paraId` Word or the editor writes. */
const POSITIONAL_HEADING_ID_PREFIX = "pos-";

const RUN_IN_TITLE_MARKS = new Set(["bold", "italic", "underline"]);

type RunInTitleCapture =
  | { status: "searching" }
  | { status: "collecting"; format: string; text: string }
  | { status: "complete"; text: string };

const runInTitleFormat = (child: PMNode): string | undefined => {
  const marks = child.marks
    .map(({ type }) => type.name)
    .filter((name) => RUN_IN_TITLE_MARKS.has(name))
    .sort();
  return marks.length > 0 ? marks.join("+") : undefined;
};

const headingText = (paragraph: PMNode): string => {
  let text = "";
  let capture: RunInTitleCapture = { status: "searching" };

  // ProseMirror can split one authored run into adjacent text nodes when
  // comment or run-identity marks differ, so collect the emphasized span by
  // formatting rather than treating every text node as a DOCX run.
  for (let childIndex = 0; childIndex < paragraph.childCount; childIndex += 1) {
    const child = paragraph.child(childIndex);
    if (!child.isText) {
      if (capture.status === "collecting") {
        capture = { status: "complete", text: capture.text };
      }
      continue;
    }

    const childText = child.text || "";
    text += childText;
    const format = runInTitleFormat(child);
    if (capture.status === "searching" && format !== undefined) {
      capture = { status: "collecting", format, text: childText };
      continue;
    }
    if (capture.status !== "collecting") {
      continue;
    }
    capture =
      format === capture.format
        ? {
            status: "collecting",
            format: capture.format,
            text: capture.text + childText,
          }
        : { status: "complete", text: capture.text };
  }

  const formattedText =
    capture.status === "searching" ? "" : capture.text.trim();
  return (formattedText || text).trim();
};

type BlockHeading = {
  /** Offset of the paragraph relative to the start of its top-level block. */
  localPos: number;
  paraId: string | undefined;
  text: string;
  level: number;
};

const NO_BLOCK_HEADINGS: readonly BlockHeading[] = Object.freeze([]);

const blockHeadingsByStyles = new WeakMap<
  BuiltInStyleIndex,
  WeakMap<PMNode, readonly BlockHeading[]>
>();

const paragraphHeadingOf = (
  node: PMNode,
  localPos: number,
  styles: BuiltInStyleIndex,
): BlockHeading | undefined => {
  const level = resolveHeadingLevel(
    {
      outlineLevel: readOutlineLevelAttr(node.attrs["outlineLevel"]),
      styleId:
        typeof node.attrs["styleId"] === "string"
          ? node.attrs["styleId"]
          : null,
    },
    styles,
  );
  if (level === undefined) return undefined;
  const text = headingText(node);
  if (!text.trim()) return undefined;
  const rawId: unknown = node.attrs["paraId"];
  return {
    localPos,
    paraId: typeof rawId === "string" && rawId !== "" ? rawId : undefined,
    text: text.trim(),
    level,
  };
};

const headingsInBlock = (
  block: PMNode,
  styles: BuiltInStyleIndex,
  cache: WeakMap<PMNode, readonly BlockHeading[]>,
): readonly BlockHeading[] => {
  const cached = cache.get(block);
  if (cached !== undefined) return cached;
  let result: readonly BlockHeading[];
  if (block.type.name === "paragraph") {
    const heading = paragraphHeadingOf(block, 0, styles);
    result = heading === undefined ? NO_BLOCK_HEADINGS : [heading];
  } else {
    const found: BlockHeading[] = [];
    block.descendants((node, pos) => {
      if (node.type.name !== "paragraph") return;
      const heading = paragraphHeadingOf(node, pos + 1, styles);
      if (heading !== undefined) found.push(heading);
    });
    result = found.length === 0 ? NO_BLOCK_HEADINGS : found;
  }
  cache.set(block, result);
  return result;
};

/**
 * Collect all headings from a ProseMirror document, in document order.
 *
 * Classification is {@link resolveHeadingLevel}'s: the paragraph's effective
 * outline level, else the style's built-in `w:name`. Pass the open document's
 * index (`styleResolver.builtInStyles`) so a localized style id such as
 * `Nadpis1` or `berschrift1` resolves through its name rather than falling out
 * of the outline.
 */
export function collectHeadings(
  doc: PMNode,
  styles: BuiltInStyleIndex,
): HeadingInfo[] {
  let blockCache = blockHeadingsByStyles.get(styles);
  if (blockCache === undefined) {
    blockCache = new WeakMap();
    blockHeadingsByStyles.set(styles, blockCache);
  }
  const headings: HeadingInfo[] = [];
  const takenIds = new Set<string>();
  let blockPos = 0;
  for (let index = 0; index < doc.childCount; index += 1) {
    const child = doc.child(index);
    const found = headingsInBlock(child, styles, blockCache);
    for (const h of found) {
      const pmPos = blockPos + h.localPos;
      const id =
        h.paraId !== undefined && !takenIds.has(h.paraId)
          ? h.paraId
          : `${POSITIONAL_HEADING_ID_PREFIX}${String(pmPos)}`;
      takenIds.add(id);
      headings.push({ id, text: h.text, level: h.level, pmPos });
    }
    blockPos += child.nodeSize;
  }
  return headings;
}
