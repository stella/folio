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
 * A text box goes back only into the group drawing it stands behind, past
 * the other text boxes lifted out of that group alone: the parser puts them
 * there and the editor keeps them there. It goes back when it is in the
 * drawing's revision, the group lifts a text box at its path that still holds
 * the text it was read from, and no text box before it went back to that
 * place or one after it. Any other text box is written as the ordinary text
 * box it now is: its text is never lost, nor written into a group that did
 * not hold it, nor into a group it does not stand behind.
 */

import type {
  DrawingContent,
  DrawingGroupChild,
  Hyperlink,
  InlineSdt,
  LiftedGroupTextBox,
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
  replaceGroupTextBoxContent,
} from "../drawingGroupChildren";
import type { GroupTextBoxEdit } from "../drawingGroupChildren";

type SerializeTextBody = (blocks: ShapeTextBody["content"]) => string;

type GroupDrawing = {
  drawing: DrawingContent;
  /** The tracked changes the drawing is in, outermost first. */
  revision: string;
  /** The text boxes the parser lifted out of the group, in that order. */
  lifted: readonly LiftedGroupTextBox[];
  /** The first of `lifted` a later text box can still go back into. */
  next: number;
};

/** Everything a run can sit in on the way down from a paragraph. */
type WalkedContent =
  | ParagraphContent
  | InlineSdt["content"][number]
  | TrackedRunChange["content"][number]
  | Hyperlink["children"][number];

type ForEachRunOptions = {
  content: readonly WalkedContent[];
  /** The tracked changes `content` is in, outermost first. */
  revision: string;
  onRun: (run: Run, revision: string) => void;
  /** Content shown between runs, which no text box is lifted out of. */
  onShown: () => void;
};

/**
 * Every run in document order, through the containers a text box is lifted
 * from, with the tracked changes it is in.
 */
const forEachRun = (options: ForEachRunOptions): void => {
  const { content, revision, onRun, onShown } = options;
  for (const item of content) {
    switch (item.type) {
      case "run":
        onRun(item, revision);
        break;
      case "hyperlink":
        forEachRun({ ...options, content: item.children });
        break;
      case "inlineSdt":
        forEachRun({ ...options, content: item.content });
        break;
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
        forEachRun({
          ...options,
          content: item.content,
          revision: `${revision}/${item.type}:${item.info.id}`,
        });
        break;
      case "simpleField":
      case "complexField":
      case "mathEquation":
      case "inlineWrapper":
      case "preservedInline":
        onShown();
        break;
      case "bookmarkStart":
      case "bookmarkEnd":
      case "commentRangeStart":
      case "commentRangeEnd":
      case "commentReference":
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        break;
      default:
        return item satisfies never;
    }
  }
};

/**
 * Whether the text box `groupChild` describes goes back into `group`, which
 * it stands behind; claims its place when it does.
 */
const takesBack = (
  group: GroupDrawing,
  { path, text }: DrawingGroupChild,
): boolean => {
  const pathKey = path.join("/");
  const place = group.lifted.findIndex(
    (lifted) => lifted.path.join("/") === pathKey,
  );
  if (place < group.next || group.lifted[place]?.text !== text) return false;
  group.next = place + 1;
  return true;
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
  // The group drawing the content walked so far ends in, followed by nothing
  // but lifted text boxes.
  let behind: GroupDrawing | undefined;
  forEachRun({
    content: paragraph.content,
    revision: "",
    onRun: (run, revision) => {
      for (const content of run.content) {
        if (content.type === "drawing" && content.liftedTextBoxes !== undefined)
          behind = {
            drawing: content,
            revision,
            lifted: content.liftedTextBoxes,
            next: 0,
          };
        else if (content.type !== "shape" || !content.shape.groupChild)
          behind = undefined;
        else if (
          behind?.revision === revision &&
          takesBack(behind, content.shape.groupChild)
        )
          absorbed.set(content, behind.drawing);
      }
    },
    onShown: () => {
      behind = undefined;
    },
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
