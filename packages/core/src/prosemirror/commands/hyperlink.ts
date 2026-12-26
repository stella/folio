/**
 * Hyperlink popup commands
 *
 * Framework-agnostic operations behind the hyperlink popup (edit text + URL,
 * remove), shared by the React and Vue adapters so each keeps only the popup
 * state and the browser glue (navigate, clipboard copy, toast).
 *
 * Both act on one link: every adjacent inline node around the cursor carrying
 * a hyperlink mark with the same href. They select it and run the editor's own hyperlink command
 * through the view's command owner, so a canonical session takes the edit as
 * its own intent, tracked when it suggests.
 */

import { panic } from "better-result";
import type { Mark, MarkType, Node as PMNode } from "prosemirror-model";
import {
  type Command,
  type EditorState,
  type Selection,
  TextSelection,
} from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import type { EditorView } from "prosemirror-view";

import { CANONICAL_CONDITION } from "../../types/canonicalCapabilities";
import { DOCUMENT_EDIT_KIND } from "../../types/documentEditKind";
import { expectHyperlinkMarkAttrs } from "../attrs";
import {
  type DocumentEditOutcome,
  executeDocumentEdit,
  refuseDocumentEdit,
} from "../documentEdit";
import { normalizeHyperlinkInput } from "../extensions/marks/HyperlinkExtension";
import type { FolioCommandMap } from "../extensions/types";
import { widenHyperlinkRemovalRange } from "../hyperlinkRemoval";

/** The link a popup names is no longer at the cursor. */
const refuseLostLink = (view: EditorView): DocumentEditOutcome =>
  refuseDocumentEdit(view, DOCUMENT_EDIT_KIND.hyperlink, {
    condition: CANONICAL_CONDITION.stale,
  });

type HyperlinkRange = { start: number; end: number; mark: Mark };

const hyperlinkHref = (mark: Mark): string =>
  expectHyperlinkMarkAttrs(mark).href;

/**
 * Contiguous ranges of inline nodes in `parent` (starting at `parentStart`)
 * that carry a hyperlink mark with the given `href`.
 */
const collectHyperlinkRanges = (
  parent: PMNode,
  parentStart: number,
  hlType: MarkType,
  href: string,
): HyperlinkRange[] => {
  const ranges: HyperlinkRange[] = [];
  let current: HyperlinkRange | null = null;

  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node API
  parent.forEach((node, offset) => {
    const nodeStart = parentStart + offset;
    const nodeEnd = nodeStart + node.nodeSize;
    const link = node.isInline
      ? node.marks.find((m) => m.type === hlType && hyperlinkHref(m) === href)
      : undefined;

    if (link) {
      if (current) {
        current.end = nodeEnd;
      } else {
        current = { start: nodeStart, end: nodeEnd, mark: link };
      }
    } else if (current) {
      ranges.push(current);
      current = null;
    }
  });
  if (current) {
    ranges.push(current);
  }
  return ranges;
};

/**
 * The link run at the cursor. A caret inside a linked inline element (a field
 * result a link holds whole) takes that element's link. Otherwise the link is
 * read from the caret's own marks, then from the nodes either side: at the
 * seam of two links, the one the popup names.
 */
const linkRangeAtCursor = (
  state: EditorState,
  popupHref: string | undefined,
): HyperlinkRange | undefined => {
  if (state.selection instanceof CellSelection) return undefined;
  const hlType = state.schema.marks["hyperlink"];
  if (!hlType) return undefined;
  const { $from } = state.selection;
  const ofType = (marks: readonly Mark[] | undefined) =>
    marks?.find((m) => m.type === hlType);
  let depth = $from.depth;
  let at = $from.pos;
  let linkMark = ofType($from.marks());
  for (let level = 1; level <= $from.depth; level += 1) {
    const enclosing = ofType($from.node(level).marks);
    if ($from.node(level).isInline && enclosing) {
      depth = level - 1;
      at = $from.before(level);
      linkMark = enclosing;
      break;
    }
  }
  if (!linkMark) {
    const either = [
      ofType($from.nodeAfter?.marks),
      ofType($from.nodeBefore?.marks),
    ].filter((mark) => mark !== undefined);
    linkMark =
      either.find((mark) => hyperlinkHref(mark) === popupHref) ?? either.at(0);
  }
  if (!linkMark) return undefined;
  const range = collectHyperlinkRanges(
    $from.node(depth),
    $from.start(depth),
    hlType,
    hyperlinkHref(linkMark),
  ).find(({ start, end }) => start <= at && at <= end);
  if (!range) return undefined;
  const { from, to } = widenHyperlinkRemovalRange({
    doc: state.doc,
    from: range.start,
    to: range.end,
  });
  return { start: from, end: to, mark: range.mark };
};

const linkText = (state: EditorState, { start, end }: HyperlinkRange) =>
  state.doc.textBetween(start, end);

/**
 * The text of the link at the cursor, which the popup shows and its edit
 * compares against: the whole link's, from the document. The anchor a click
 * lands on is one fragment of a link whose runs differ in formatting, so its
 * text would read as an edit that deletes the rest.
 */
export const linkTextAtCursor = (
  state: EditorState,
  popupHref: string | undefined,
): string | undefined => {
  const link = linkRangeAtCursor(state, popupHref);
  return link === undefined ? undefined : linkText(state, link);
};

/** The link at the cursor, as a dialog shows it before an edit. */
export const linkAtCursor = (
  state: EditorState,
): { displayText: string; href: string; tooltip: string } | undefined => {
  const link = linkRangeAtCursor(state, undefined);
  return link === undefined
    ? undefined
    : {
        displayText: linkText(state, link),
        href: hyperlinkHref(link.mark),
        tooltip: expectHyperlinkMarkAttrs(link.mark).tooltip ?? "",
      };
};

/** The hyperlink commands of the editor's command registry. */
const hyperlinkCommand = <
  Name extends "setHyperlink" | "insertHyperlink" | "removeHyperlink",
>(
  commands: FolioCommandMap,
  name: Name,
) =>
  commands[name] ??
  panic(
    `The editor's commands hold no "${name}"; the hyperlink extension is missing.`,
  );

/**
 * Select what a link edit is of. A host hears of the selection at once and may
 * answer with another one, or with another document; then the edit has lost
 * its place, which the answer says.
 */
export const selectForLinkEdit = (
  view: EditorView,
  selection: Selection,
): boolean => {
  const { doc } = view.state;
  if (!view.state.selection.eq(selection))
    view.dispatch(view.state.tr.setSelection(selection));
  return (
    !view.isDestroyed &&
    view.state.doc === doc &&
    view.state.selection.eq(selection)
  );
};

/**
 * Select the link run, then run the command over it as a link edit: the
 * view's owner decides it, or the view's gate where no owner takes commands
 * (a header, footer or note editor). An edit that does not apply leaves the
 * selection where it was.
 */
const runOverLink = (
  view: EditorView,
  { start, end }: HyperlinkRange,
  command: Command,
): DocumentEditOutcome => {
  const previous = view.state.selection;
  if (
    !selectForLinkEdit(view, TextSelection.create(view.state.doc, start, end))
  )
    return refuseLostLink(view);
  const outcome = executeDocumentEdit(
    view,
    DOCUMENT_EDIT_KIND.hyperlink,
    command,
  );
  if (
    outcome.type !== "applied" &&
    !view.isDestroyed &&
    view.state.doc === previous.$anchor.doc
  )
    view.dispatch(view.state.tr.setSelection(previous));
  return outcome;
};

export type InsertHyperlinkInput = {
  displayText: string;
  href: string;
  tooltip: string | undefined;
  /** The editor's command registry, whose hyperlink commands make the edit. */
  commands: FolioCommandMap;
};

/**
 * Link the selected text, or insert linked text at the caret. A selection whose
 * text was left as it was keeps its content and formatting; one without text
 * (a picture) is named by the address, and is kept as well.
 */
export const insertHyperlinkAtSelection = (
  view: EditorView,
  { displayText, href, tooltip, commands }: InsertHyperlinkInput,
): DocumentEditOutcome => {
  const { doc, selection } = view.state;
  const selectedText = doc.textBetween(selection.from, selection.to).trim();
  const keepsText =
    !selection.empty && displayText.trim() === (selectedText || href);
  return executeDocumentEdit(
    view,
    DOCUMENT_EDIT_KIND.hyperlink,
    keepsText
      ? hyperlinkCommand(commands, "setHyperlink")(href, tooltip)
      : hyperlinkCommand(commands, "insertHyperlink")(
          displayText,
          href,
          tooltip,
        ),
  );
};

export type EditHyperlinkInput = {
  displayText: string;
  href: string;
  /** href from the popup, which picks the link at the seam of two. */
  popupHref: string | undefined;
  /** The screen tip; omit it to keep the link's own. */
  tooltip?: string | undefined;
  /** The editor's command registry, whose hyperlink commands make the edit. */
  commands: FolioCommandMap;
};

/**
 * Replace the text and href of the hyperlink at the cursor. Text left as it
 * was keeps its runs and their formatting; only the href changes. A link that
 * already reads as asked is unchanged; a cursor no longer in a link (the
 * popup outlived it) refuses the edit.
 */
export const editHyperlinkAtCursor = (
  view: EditorView,
  { displayText, href, popupHref, tooltip, commands }: EditHyperlinkInput,
): DocumentEditOutcome => {
  const link = linkRangeAtCursor(view.state, popupHref);
  if (!link) return refuseLostLink(view);
  const ownTooltip = expectHyperlinkMarkAttrs(link.mark).tooltip ?? undefined;
  const nextTooltip = tooltip ?? ownTooltip;
  const unchangedText = linkText(view.state, link) === displayText;
  // An address read back as the popup showed it is unchanged, also where
  // the document stores it in a form the popup's input would normalize.
  const ownHref = hyperlinkHref(link.mark);
  const typedHref = normalizeHyperlinkInput(href);
  const unchangedHref =
    href === ownHref ||
    (typedHref !== "" && typedHref === normalizeHyperlinkInput(ownHref));
  if (
    unchangedText &&
    unchangedHref &&
    (nextTooltip ?? "") === (ownTooltip ?? "")
  )
    return { type: "unchanged" };
  if (!unchangedHref && typedHref === "")
    return refuseDocumentEdit(view, DOCUMENT_EDIT_KIND.hyperlink, {
      condition: CANONICAL_CONDITION.invalidRequest,
    });
  const nextHref = unchangedHref ? ownHref : href;
  return runOverLink(
    view,
    link,
    unchangedText
      ? hyperlinkCommand(commands, "setHyperlink")(nextHref, nextTooltip)
      : hyperlinkCommand(commands, "insertHyperlink")(
          displayText,
          nextHref,
          nextTooltip,
        ),
  );
};

export type RemoveHyperlinkInput = {
  /** href from the popup, which picks the link at the seam of two. */
  popupHref: string | undefined;
  /** The editor's command registry, whose `removeHyperlink` removes it. */
  commands: FolioCommandMap;
};

/**
 * Remove the hyperlink from the contiguous run at the cursor. A cursor no
 * longer in a link (the popup outlived it) refuses the edit.
 */
export const removeHyperlinkAtCursor = (
  view: EditorView,
  { popupHref, commands }: RemoveHyperlinkInput,
): DocumentEditOutcome => {
  const link = linkRangeAtCursor(view.state, popupHref);
  if (!link) return refuseLostLink(view);
  return runOverLink(
    view,
    link,
    hyperlinkCommand(commands, "removeHyperlink")(),
  );
};
