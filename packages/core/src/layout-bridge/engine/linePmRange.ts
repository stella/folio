import { textRunPositionAt } from "../../internal/textRunSlice";
import type {
  MeasuredLine,
  ParagraphBlock,
  Run,
} from "../../layout-engine/types";

export const computeLinePmRange = (
  block: ParagraphBlock,
  line: MeasuredLine,
): { pmStart: number; pmEnd: number } => {
  const fromRun = block.runs[line.fromRun];
  const toRun = block.runs[line.toRun];
  if (fromRun?.pmStart !== undefined && toRun?.pmStart !== undefined) {
    return {
      pmStart:
        fromRun.kind === "text"
          ? textRunPositionAt(
              { ...fromRun, pmStart: fromRun.pmStart },
              line.fromChar,
              "start",
            )
          : fromRun.pmStart,
      pmEnd:
        toRun.kind === "text"
          ? textRunPositionAt(
              { ...toRun, pmStart: toRun.pmStart },
              line.toChar,
              "end",
            )
          : (toRun.pmEnd ?? toRun.pmStart + 1),
    };
  }

  let pmStart = (block.pmStart ?? 0) + 1;
  let lineLength = 0;
  for (
    let runIndex = 0;
    runIndex <= line.toRun && runIndex < block.runs.length;
    runIndex += 1
  ) {
    const run = block.runs[runIndex];
    if (run === undefined) continue;
    if (runIndex < line.fromRun) {
      pmStart += run.kind === "text" ? run.text.length : 1;
      continue;
    }
    if (runIndex === line.fromRun) pmStart += line.fromChar;
    if (run.kind !== "text") {
      lineLength += 1;
      continue;
    }
    const start = runIndex === line.fromRun ? line.fromChar : 0;
    const end = runIndex === line.toRun ? line.toChar : run.text.length;
    lineLength += end - start;
  }
  return { pmStart, pmEnd: pmStart + lineLength };
};

/** Whether two neighbouring runs paint one value, in place of one marker. */
const paintOneValue = (left: Run | undefined, right: Run | undefined) =>
  left?.pmStart !== undefined &&
  left.pmStart === right?.pmStart &&
  left.pmEnd === right.pmEnd;

/**
 * Whether the caret at a position stands on a line. A value wrapped over lines
 * gives each its marker's range: the caret before it is on the first of them,
 * the one after it on the last.
 */
export const lineHoldsCaret = (
  block: ParagraphBlock,
  line: MeasuredLine,
  position: number,
): boolean => {
  const { pmStart, pmEnd } = computeLinePmRange(block, line);
  if (position < pmStart || position > pmEnd) return false;
  if (pmStart === pmEnd) return true;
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
