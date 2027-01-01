import { computeLinePmRange } from "../layout-bridge/engine/linePmRange";
import type {
  MeasuredLine,
  ParagraphBlock,
  Run,
  ShownEnd,
} from "../layout-engine/types";

/** Whether two neighbouring runs paint one value, in place of one marker. */
const paintOneValue = (left: Run | undefined, right: Run | undefined) =>
  left?.pmStart !== undefined &&
  left.pmStart === right?.pmStart &&
  left.pmEnd === right.pmEnd;

/** The end of a field on several lines that one of them shows. */
const fieldEndOn = (
  line: MeasuredLine,
  runIndex: number,
): ShownEnd | undefined => {
  const measured = line.fieldText?.get(runIndex);
  return measured?.type === "fixed" ? measured.piece?.shownEnd : undefined;
};

/** Whether the caret at a position stands on a line; of a value on several, the first or the last. */
export const lineHoldsCaret = (
  block: ParagraphBlock,
  line: MeasuredLine,
  position: number,
): boolean => {
  const { pmStart, pmEnd } = computeLinePmRange(block, line);
  if (position < pmStart || position > pmEnd) return false;
  if (pmStart === pmEnd) return true;
  const firstShows = fieldEndOn(line, line.fromRun) ?? "start";
  if (position === pmStart && firstShows !== "start") return false;
  const lastShows = fieldEndOn(line, line.toRun) ?? "end";
  if (position === pmEnd && lastShows !== "end") return false;
  const first = block.runs[line.fromRun];
  if (
    position === pmStart &&
    first?.kind === "text" &&
    first.templatePreview !== undefined &&
    (line.fromChar > 0 || paintOneValue(block.runs[line.fromRun - 1], first))
  )
    return false;
  const last = block.runs[line.toRun];
  const isLastWhole = last?.kind !== "text" || line.toChar >= last.text.length;
  if (position !== pmEnd) return true;
  return isLastWhole
    ? !paintOneValue(last, block.runs[line.toRun + 1])
    : last.templatePreview === undefined;
};
