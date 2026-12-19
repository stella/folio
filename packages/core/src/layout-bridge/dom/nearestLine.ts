type LineBox = {
  getBoundingClientRect(): Pick<DOMRect, "top" | "bottom">;
};

// The trailing space of a tall line can be nearer a shorter neighbor's
// center. Only use centers to break ties between overlapping line boxes.
export function nearestLine<T extends LineBox>(
  lines: readonly T[],
  y: number,
): T | null {
  let nearest: T | null = null;
  let distance = Infinity;
  let centerDistance = Infinity;
  for (const line of lines) {
    const { top, bottom } = line.getBoundingClientRect();
    const edge = Math.max(top - y, y - bottom, 0);
    const center = Math.abs(y - (top + bottom) / 2);
    if (edge < distance || (edge === distance && center < centerDistance)) {
      nearest = line;
      distance = edge;
      centerDistance = center;
    }
  }
  return nearest;
}
