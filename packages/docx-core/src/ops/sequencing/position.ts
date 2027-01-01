import type { TextPosition } from "../types";
import {
  asPositions,
  insidePutAgain,
  insideTakenBack,
  type MovingBatch,
  staysWithMovedText,
} from "./movedText";
import { stepPosition } from "./stepPosition";

/**
 * Where a position lands after an ordered journal tail, by paragraph identity
 * and offset, never by an editor's own coordinates. At a foreign insertion's
 * or split's own offset, `before` keeps the position ahead of what was
 * inserted and `after` moves it past. Undefined when the tail removes the
 * position's paragraph or changes it in a way an offset cannot follow. A
 * position in or right after text a client's change moves goes with it.
 */
export const transformPosition = (
  position: TextPosition,
  over: readonly MovingBatch[],
  affinity: "before" | "after" = "after",
): TextPosition | undefined => {
  let point = position;
  let held: { moved: string; inside: number } | undefined;
  for (const [index, batch] of over.entries()) {
    const sequenced = asPositions(batch);
    if (sequenced.moved !== undefined) {
      const put =
        held?.moved === sequenced.moved
          ? insidePutAgain(sequenced, held.inside, affinity)
          : undefined;
      if (put !== undefined) {
        point = put;
        held = undefined;
        continue;
      }
      const inside = insideTakenBack(point, sequenced);
      if (
        held === undefined &&
        inside !== undefined &&
        staysWithMovedText(inside, sequenced) &&
        over
          .slice(index + 1)
          .some(
            (later) =>
              later.moved === sequenced.moved &&
              insidePutAgain(later, inside, affinity) !== undefined,
          )
      )
        held = { moved: sequenced.moved, inside };
    }
    // Held in text the change puts again later, the position waits for it.
    if (held !== undefined) continue;
    for (const [opIndex, wire] of sequenced.ops.entries()) {
      const next = stepPosition(
        point,
        wire,
        sequenced.effects?.at(opIndex),
        affinity,
      );
      if (next === undefined) return undefined;
      point = next;
    }
  }
  return point;
};
