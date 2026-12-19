import { canonicalTypingOf } from "../internal/canonicalTyping";
import { findBodyPmAnchor } from "../layout-bridge/dom/findBodyPmSpans";
import { readPaintedEnd, readPaintedStart } from "../utils/paintedPositions";
import type { HiddenEditorTransactionUpdate } from "./hiddenEditorManager";

// Only the existing run may contain precomposed Latin letters and
// punctuation. An insertion must still be one printable ASCII glyph.
// Combining sequences and bidirectional text wait for the full painter.
const SIMPLE_LATIN_LINE = /^[ -~À-ÖØ-öø-ſ‘’“”„–—§]+$/u;

const active = new WeakMap<HTMLElement, () => void>();

// A resize or a manual layout can run before the scheduled transaction.
export const clearCommittedLine = (pages: HTMLElement | null): void => {
  if (pages) active.get(pages)?.();
};

// Only the committed projection can supply the text. A stale page, a split
// line or a formatting change must wait for the full painter.
export const paintCommittedLine = (
  pages: HTMLElement | null,
  { transactions, newState }: HiddenEditorTransactionUpdate,
  paintCaret?: (node: Text, offset: number) => boolean,
): (() => void) | undefined => {
  const transaction = transactions.at(0);
  if (
    !pages ||
    active.has(pages) ||
    transactions.length !== 1 ||
    !transaction ||
    transaction.steps.length !== 1 ||
    transaction.doc !== newState.doc
  )
    return;
  const input = canonicalTypingOf(transaction);
  // Hosts without a matching caret projection only preview the cold edit.
  if (!input || (input.baseVersion !== 0 && !paintCaret)) return;
  const { typing } = input;
  if (typing.at.story !== "main" || !/^[!-~]$/u.test(typing.text)) return;
  const { $from, empty } = newState.selection;
  const paragraph = $from.parent;
  if (
    !empty ||
    $from.depth !== 1 ||
    paragraph.type.name !== "paragraph" ||
    paragraph.childCount !== 1
  )
    return;
  const next = paragraph.firstChild;
  const start = $from.start();
  const previous = transaction.before.nodeAt(start - 1);
  const old = previous?.firstChild;
  if (
    !previous ||
    !previous.sameMarkup(paragraph) ||
    previous.childCount !== 1 ||
    !next?.text ||
    !old?.text ||
    !old.sameMarkup(next) ||
    !SIMPLE_LATIN_LINE.test(old.text)
  )
    return;
  const index = $from.parentOffset - 1;
  if (
    index < 0 ||
    next.text !== old.text.slice(0, index) + typing.text + old.text.slice(index)
  )
    return;

  const box = findBodyPmAnchor(pages, start - 1);
  const line = box?.firstElementChild;
  const run = line?.firstElementChild;
  if (
    !box ||
    box.style.direction === "rtl" ||
    box.style.textIndent ||
    // A single longhand leaves the shorthand empty in CSSOM.
    box.style.paddingLeft ||
    box.style.paddingRight ||
    !box.classList.contains("layout-paragraph") ||
    box.childNodes.length !== 1 ||
    box.style.textAlign !== "left" ||
    !(line instanceof HTMLElement) ||
    !line.classList.contains("layout-line") ||
    line.style.direction === "rtl" ||
    line.style.textIndent ||
    line.style.paddingLeft ||
    line.style.paddingRight ||
    line.style.marginLeft ||
    line.style.marginRight ||
    line.style.marginTop ||
    line.style.width ||
    line.childNodes.length !== 1 ||
    !(run instanceof HTMLElement) ||
    !run.classList.contains("layout-run-text") ||
    run.childNodes.length !== 1 ||
    !(run.firstChild instanceof Text) ||
    run.textContent !== old.text ||
    readPaintedStart(run) !== start ||
    readPaintedEnd(run) !== start + old.text.length ||
    // CSS uppercasing can expand one source letter to multiple glyphs.
    run.style.textTransform ||
    run.style.opacity ||
    run.style.visibility ||
    run.hidden
  )
    return;
  // Leave two ems for the added glyph and kerning. Read only the painter's
  // dimensions to decide eligibility before measuring the accepted caret.
  const width = Number.parseFloat(box.style.width);
  const size = Number.parseFloat(run.style.fontSize);
  if (
    !box.style.width.endsWith("px") ||
    !run.style.fontSize.endsWith("px") ||
    !(size > 0) ||
    !(width - Number(line.dataset["measuredWidth"]) > 2 * size)
  )
    return;

  // Preserve the painter's node, styles and masking. Restore it before any
  // layout can diff or reuse the page, even if a different pass wins the race.
  const node = run.firstChild;
  const before = node.data;
  const after = next.text;
  const clear = () => {
    if (active.get(pages) !== clear) return;
    active.delete(pages);
    if (node.data === after) node.data = before;
  };
  active.set(pages, clear);
  node.data = after;
  if (paintCaret && !paintCaret(node, index + 1)) {
    clear();
    return;
  }
  return clear;
};
