/** Structural selection targets shared by playground bridges and input traces. */
export type BrowserDragTarget =
  "table" | "list" | "note" | "field" | "inlineObject" | "paragraphs";

type DragInline = {
  text: string | undefined;
  marks: readonly { type: { name: string } }[];
};

/**
 * A selection across two adjacent body paragraphs that each open with text:
 * from after the first's first grapheme to two graphemes into the next.
 * Struck text is not counted, so the drag names the same text whether the
 * earlier input was applied or suggested.
 */
type DragDocument = {
  forEach: (
    visit: (
      node: {
        type: { name: string };
        forEach: (visit: (child: DragInline, offset: number) => void) => void;
      },
      offset: number,
    ) => void,
  ) => void;
};

/**
 * Offsets past a paragraph's first and second graphemes that are not struck,
 * when both are text before any other content that is not struck.
 */
const openingText = (paragraph: {
  forEach: (visit: (child: DragInline, offset: number) => void) => void;
}): readonly [number, number] | null => {
  const runs: { logicalEnd: number; positionDelta: number }[] = [];
  let text = "";
  let opening = true;
  paragraph.forEach((child, offset) => {
    if (!opening) return;
    if (child.marks.some(({ type }) => type.name === "deletion")) return;
    if (child.text === undefined) {
      opening = false;
      return;
    }
    const positionDelta = offset - text.length;
    text += child.text;
    runs.push({ logicalEnd: text.length, positionDelta });
  });
  // Segment adjacent live text together, including clusters split across marks.
  const after: number[] = [];
  for (const { index, segment } of new Intl.Segmenter().segment(text)) {
    const end = index + segment.length;
    const run = runs.find(({ logicalEnd }) => end <= logicalEnd);
    if (run === undefined) throw new RangeError("Missing drag text position");
    after.push(end + run.positionDelta);
    if (after.length === 2) break;
  }
  const [first, second] = after;
  return first !== undefined && second !== undefined ? [first, second] : null;
};

export const crossParagraphDragRange = (
  doc: DragDocument,
): { from: number; to: number } | null => {
  let previous: number | null = null;
  let range: { from: number; to: number } | null = null;
  doc.forEach((node, offset) => {
    if (range) return;
    const opening = node.type.name === "paragraph" ? openingText(node) : null;
    if (opening !== null && previous !== null)
      range = { from: previous, to: offset + 1 + opening[1] };
    previous = opening === null ? null : offset + 1 + opening[0];
  });
  return range;
};
