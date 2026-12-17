/**
 * Put the text of a DrawingML group's text boxes back into the group.
 *
 * The parser lifts each text box out of a group into a text box shape right
 * after the group's drawing, and the drawing replays the group's authored XML.
 * Written as they stand, the two would put every text box in the document
 * twice: once inside the group and once as a drawing of its own. So before a
 * paragraph is written, each lifted text box is matched to the group it came
 * from, its content is written into that group's XML when it changed, and it
 * writes nothing itself.
 *
 * The group is read from the paragraph as it stands, never stored: it is the
 * nearest group drawing before the text box, which the editor keeps right in
 * front of its text boxes. A text box with no group before it holding a text
 * box at its path, or whose place in that group another one took, is written
 * as the ordinary text box it now is.
 */

import type {
  DrawingContent,
  Hyperlink,
  InlineSdt,
  Paragraph,
  ParagraphContent,
  Run,
  RunContent,
  ShapeContent,
  ShapeTextBody,
  TrackedRunChange,
} from "../../types/document";
import {
  groupTextContentFingerprint,
  holdsGroupTextBox,
  replaceGroupTextBoxContent,
} from "../drawingGroupChildren";
import type { GroupTextBoxEdit } from "../drawingGroupChildren";

type SerializeTextBody = (blocks: ShapeTextBody["content"]) => string;

type GroupDrawing = {
  drawing: DrawingContent;
  rawXml: string;
  /** Read from the markup once a text box is matched to the group. */
  holds?: (path: readonly number[]) => boolean;
  /** The paths of the group's text boxes already matched to one lifted. */
  claimed: Set<string>;
};

/** Everything a run can sit in on the way down from a paragraph. */
type WalkedContent =
  | ParagraphContent
  | InlineSdt["content"][number]
  | TrackedRunChange["content"][number]
  | Hyperlink["children"][number];

/** Every run in document order, through the containers a text box is lifted from. */
const forEachRun = (
  content: readonly WalkedContent[],
  onRun: (run: Run) => void,
): void => {
  for (const item of content) {
    switch (item.type) {
      case "run":
        onRun(item);
        break;
      case "hyperlink":
        forEachRun(item.children, onRun);
        break;
      case "inlineSdt":
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
        forEachRun(item.content, onRun);
        break;
      default:
        break;
    }
  }
};

/** The same walk, rebuilding each container whose runs changed. */
const mapRuns = <T extends WalkedContent>(
  content: readonly T[],
  mapRun: (run: Run) => Run,
): T[] =>
  content.map((item): T => {
    switch (item.type) {
      case "run":
        return mapRun(item) as T;
      case "hyperlink":
        return { ...item, children: mapRuns(item.children, mapRun) } as T;
      case "inlineSdt":
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
        return { ...item, content: mapRuns(item.content, mapRun) } as T;
      default:
        return item;
    }
  });

const isGroupDrawing = (
  content: RunContent,
): content is DrawingContent & { rawXml: string } =>
  content.type === "drawing" &&
  content.rawXml !== undefined &&
  content.rawXml.includes("wgp");

/**
 * The paragraph content as it should be written: lifted text boxes dropped,
 * and the drawing of each group whose text changed carrying the new text.
 *
 * Returns the paragraph's own content when it holds no lifted text box.
 */
export const writeGroupTextBoxesBack = (
  paragraph: Paragraph,
  serializeTextBody: SerializeTextBody,
): readonly ParagraphContent[] => {
  const absorbed = new Map<ShapeContent, DrawingContent>();
  let owner: GroupDrawing | undefined;
  forEachRun(paragraph.content, (run) => {
    for (const content of run.content) {
      if (isGroupDrawing(content)) {
        owner = {
          drawing: content,
          rawXml: content.rawXml,
          claimed: new Set(),
        };
      } else if (
        owner !== undefined &&
        content.type === "shape" &&
        content.shape.groupChild
      ) {
        const { path } = content.shape.groupChild;
        const pathKey = path.join("/");
        owner.holds ??= holdsGroupTextBox(owner.rawXml);
        if (owner.claimed.has(pathKey) || !owner.holds(path)) continue;
        owner.claimed.add(pathKey);
        absorbed.set(content, owner.drawing);
      }
    }
  });
  if (absorbed.size === 0) {
    return paragraph.content;
  }

  const editsByDrawing = new Map<DrawingContent, GroupTextBoxEdit[]>();
  for (const [{ shape }, drawing] of absorbed) {
    const content = shape.textBody?.content ?? [];
    if (
      shape.groupChild === undefined ||
      groupTextContentFingerprint(content) === shape.groupChild.content
    ) {
      continue;
    }
    const edits = editsByDrawing.get(drawing) ?? [];
    edits.push({
      path: shape.groupChild.path,
      contentXml: serializeTextBody(content),
    });
    editsByDrawing.set(drawing, edits);
  }

  const rewritten = new Map<RunContent, DrawingContent>();
  for (const [drawing, edits] of editsByDrawing) {
    const rawXml =
      drawing.rawXml === undefined
        ? undefined
        : replaceGroupTextBoxContent(drawing.rawXml, edits);
    if (rawXml !== undefined) {
      rewritten.set(drawing, { ...drawing, rawXml });
    }
  }

  const isAbsorbed = (content: RunContent): boolean =>
    content.type === "shape" && absorbed.has(content);
  return mapRuns(paragraph.content, (run) =>
    run.content.some((content) => isAbsorbed(content) || rewritten.has(content))
      ? {
          ...run,
          content: run.content
            .filter((content) => !isAbsorbed(content))
            .map((content) => rewritten.get(content) ?? content),
        }
      : run,
  );
};
