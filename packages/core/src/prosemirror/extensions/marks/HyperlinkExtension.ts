/**
 * Hyperlink Mark Extension
 */

import { panic } from "better-result";
import type { AttributeSpec, Mark, Node as PMNode } from "prosemirror-model";
import type { Command, EditorState } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";

import { BUILT_IN_STYLE_NAME } from "../../../docx/builtInStyles";
import type { RecordField } from "../../../types/document";
import {
  anchorTargetAttrs,
  normalizeUserUrl,
  sanitizeExternalUrl,
} from "../../../utils/urlSecurity";
import { expectHyperlinkMarkAttrs } from "../../attrs";
import { withCanonicalCommand } from "../../canonicalCommands";
import { canonicalSelectionRange } from "../../canonicalSelectionRange";
import {
  removeHyperlinkInRange,
  widenHyperlinkRemovalRange,
} from "../../hyperlinkRemoval";
import { getDocumentBuiltInStyles } from "../../plugins/documentStyles";
import type { HyperlinkAttrs } from "../../schema/marks";
import { createMarkExtension } from "../create";
import type {
  ExtensionContext,
  ExtensionRuntime,
  MarkExtension,
} from "../types";
import { isMarkActive } from "./markUtils";

const DOCX_HYPERLINK_INDEX_ATTRIBUTE = "data-docx-hyperlink-index";
const DOCX_HYPERLINK_ANCHOR_ATTRIBUTE = "data-docx-hyperlink-anchor";

// ============================================================================
// HREF SANITIZATION HELPERS
// ============================================================================

// Internal bookmark anchors (`#name`) are not absolute URLs, so they never
// reach `sanitizeExternalUrl`/`normalizeUserUrl` (which parse via the `URL`
// constructor and would reject them). Adapters resolve `#name` hrefs to
// bookmark navigation directly off the DOM attribute, so they must survive
// both the DOM round-trip and dialog/programmatic writes unchanged.

/**
 * Sanitize an href arriving from (or being emitted to) the DOM: pasted HTML,
 * clipboard content, or a mark attr already stored on the document. Only
 * allow-listed absolute URLs (http/https/mailto/tel) and internal bookmark
 * anchors survive; everything else (javascript:, data:, file:, ...) becomes
 * an empty href, matching how the codebase already signals "no link" for an
 * unresolved hyperlink (see `toProseDoc.ts`'s `hyperlink.href || ""`).
 */
function sanitizeStoredHref(rawHref: string | undefined): string {
  if (!rawHref) {
    return "";
  }
  const trimmed = rawHref.trim();
  if (trimmed.startsWith("#")) {
    return trimmed;
  }
  return sanitizeExternalUrl(rawHref) ?? "";
}

/**
 * Normalize/sanitize a URL typed by a user (hyperlink dialog/popup) before it
 * is written into a mark. Protocol-less input (e.g. "example.com") is
 * accepted and normalized to https; anything resolving to a disallowed
 * scheme is dropped.
 */
export function normalizeHyperlinkInput(rawHref: string): string {
  const trimmed = rawHref.trim();
  if (trimmed.startsWith("#")) {
    return trimmed;
  }
  return normalizeUserUrl(trimmed);
}

// ============================================================================
// HYPERLINK QUERY HELPERS (exported for toolbar)
// ============================================================================

export function isHyperlinkActive(state: EditorState): boolean {
  const hlType = state.schema.marks["hyperlink"];
  if (!hlType) {
    return false;
  }
  return isMarkActive(state, hlType);
}

export function getHyperlinkAttrs(
  state: EditorState,
): { href: string; tooltip?: string } | null {
  const hlType = state.schema.marks["hyperlink"];
  if (!hlType) {
    return null;
  }

  const { empty, $from, from, to } = state.selection;

  if (empty) {
    const marks = state.storedMarks ?? $from.marks();
    for (const mark of marks) {
      if (mark.type === hlType) {
        const { href, tooltip } = expectHyperlinkMarkAttrs(mark);
        return { href, ...(tooltip !== undefined ? { tooltip } : {}) };
      }
    }
    return null;
  }

  let attrs: { href: string; tooltip?: string } | null = null;
  state.doc.nodesBetween(from, to, (node) => {
    if (node.isText && attrs === null) {
      const mark = hlType.isInSet(node.marks);
      if (mark) {
        const { href, tooltip } = expectHyperlinkMarkAttrs(mark);
        attrs = { href, ...(tooltip !== undefined ? { tooltip } : {}) };
        return false;
      }
    }
    return true;
  });

  return attrs;
}

export function getSelectedText(state: EditorState): string {
  const { from, to, empty } = state.selection;
  if (empty) {
    return "";
  }
  return state.doc.textBetween(from, to, "");
}

// ============================================================================
// EXTENSION
// ============================================================================

export const HyperlinkExtension: (
  options?: Partial<Record<string, unknown>> | undefined,
) => MarkExtension = createMarkExtension({
  name: "hyperlink",
  schemaMarkName: "hyperlink",
  markSpec: {
    attrs: {
      href: {},
      anchor: { default: null },
      tooltip: { default: null },
      rId: { default: null },
      target: { default: null },
      history: { default: null },
      docLocation: { default: null },
      _docxHyperlinkIndex: { default: null },
    } as const satisfies Record<RecordField<HyperlinkAttrs>, AttributeSpec>,
    inclusive: false,
    parseDOM: [
      {
        tag: "a[href]",
        getAttrs: (dom) => {
          const index = dom.getAttribute(DOCX_HYPERLINK_INDEX_ATTRIBUTE);
          const docxHyperlinkIndex =
            index !== null &&
            /^\d+$/u.test(index) &&
            Number.isSafeInteger(Number(index))
              ? Number(index)
              : undefined;
          return {
            // HTMLElement.getAttribute is available on all element types.
            // Sanitize on the way in so pasted/programmatic anchors carrying
            // javascript:/data:/file: hrefs never make it into the mark.
            href: sanitizeStoredHref(dom.getAttribute("href") ?? undefined),
            anchor:
              dom.getAttribute(DOCX_HYPERLINK_ANCHOR_ATTRIBUTE) ?? undefined,
            tooltip: dom.getAttribute("title") ?? undefined,
            target: dom.getAttribute("target") ?? undefined,
            ...(docxHyperlinkIndex === undefined
              ? {}
              : { _docxHyperlinkIndex: docxHyperlinkIndex }),
          };
        },
      },
    ],
    toDOM(mark) {
      const { href, anchor, target, tooltip, _docxHyperlinkIndex } =
        expectHyperlinkMarkAttrs(mark);
      const domAttrs: Record<string, string> = {
        // Defense in depth: re-sanitize the stored href before it reaches the
        // live DOM, in case a mark was created by another path.
        href: sanitizeStoredHref(href),
        ...anchorTargetAttrs(target),
      };
      if (tooltip) {
        domAttrs["title"] = tooltip;
      }
      if (anchor !== undefined) {
        domAttrs[DOCX_HYPERLINK_ANCHOR_ATTRIBUTE] = anchor;
      }
      if (typeof _docxHyperlinkIndex === "number") {
        domAttrs[DOCX_HYPERLINK_INDEX_ATTRIBUTE] = String(_docxHyperlinkIndex);
      }
      return ["a", domAttrs, 0];
    },
  },
  onSchemaReady(ctx: ExtensionContext): ExtensionRuntime {
    if (!ctx.schema.marks["hyperlink"]) {
      panic("Missing mark type: hyperlink");
    }
    // Resolved per call: the document may be of another schema instance.
    const documentHyperlinkType = (state: EditorState) =>
      state.schema.marks["hyperlink"] ?? panic("Missing mark type: hyperlink");

    const linkOf = ({ marks }: PMNode): Mark | undefined =>
      marks.find((mark) => mark.type.name === "hyperlink");

    /** The links an edit of the selection replaces, in document order. A caret
     *  replaces none, also inside a link. */
    const selectedLinks = ({
      doc,
      selection: { from, to, empty },
    }: EditorState): Mark[] => {
      const links: Mark[] = [];
      if (empty) return links;
      doc.nodesBetween(from, to, (node) => {
        const link = linkOf(node);
        if (link !== undefined) links.push(link);
      });
      return links;
    };

    /** The link the selected text starts in, whose tooltip a retyping keeps. */
    const leadingLink = ({
      doc,
      selection: { from, to },
    }: EditorState): Mark | undefined => {
      const texts: PMNode[] = [];
      doc.nodesBetween(from, to, (node) => {
        if (node.isText) texts.push(node);
        return texts.length === 0;
      });
      const first = texts.at(0);
      return first && linkOf(first);
    };

    /** The link in the selection that already has this very address. */
    const heldLink = (state: EditorState, href: string): Mark | undefined =>
      selectedLinks(state).find(
        (link) => expectHyperlinkMarkAttrs(link).href === href,
      );

    /**
     * The tooltip a link edit asks for, as the document operation takes it:
     * absent keeps the replaced link's own, and an empty one takes it off. A
     * link made new has none to take off, so an empty one asks for nothing.
     */
    const requestedTooltip = (
      state: EditorState,
      tooltip: string | undefined,
    ): { tooltip?: string } =>
      tooltip === undefined ||
      (tooltip === "" && selectedLinks(state).length === 0)
        ? {}
        : { tooltip };

    type EditedMarkOptions = {
      href: string;
      tooltip: string | undefined;
      /** The link whose tooltip stays when the edit names none. */
      replaced: Mark | undefined;
    };

    /** An address the document already holds stays as it is, whatever its
     *  form; any other is input, and is normalized. */
    const editedMark = (
      state: EditorState,
      { href, tooltip, replaced }: EditedMarkOptions,
    ): Mark => {
      const held = heldLink(state, href);
      const ownTooltip = replaced && expectHyperlinkMarkAttrs(replaced).tooltip;
      return documentHyperlinkType(state).create({
        ...(held === undefined
          ? { href: normalizeHyperlinkInput(href) }
          : held.attrs),
        tooltip: (tooltip ?? ownTooltip) || null,
      });
    };

    const setHyperlink = (href: string, tooltip?: string): Command =>
      withCanonicalCommand(
        (state, dispatch) => {
          const hlType = documentHyperlinkType(state);
          const { from, to, empty } = state.selection;

          if (empty) {
            return false;
          }

          if (dispatch) {
            const mark = editedMark(state, {
              href,
              tooltip,
              replaced: selectedLinks(state).at(0),
            });
            let tr = state.tr.addMark(from, to, mark);
            // A field stands between the linked runs: a link in the file holds
            // no field, and marking one would lose it on save.
            state.doc.nodesBetween(from, to, (node, position) => {
              if (
                node.type.name !== "field" &&
                node.type.name !== "structuredField"
              )
                return true;
              tr = tr.removeMark(position, position + node.nodeSize, hlType);
              return false;
            });
            // Remove any explicit text color so the default hyperlink blue (#0563c1)
            // shows through, matching MS Word behavior
            const textColorType = state.schema.marks["textColor"];
            if (textColorType) {
              tr = tr.removeMark(from, to, textColorType);
            }
            dispatch(tr.scrollIntoView());
          }

          return true;
        },
        (state) =>
          state.selection.empty || state.selection instanceof CellSelection
            ? []
            : [
                {
                  type: "setHyperlink",
                  ...canonicalSelectionRange(state),
                  href: heldLink(state, href)
                    ? href
                    : normalizeHyperlinkInput(href),
                  ...requestedTooltip(state, tooltip),
                },
              ],
      );

    const removalRange = (state: EditorState) => {
      if (state.selection instanceof CellSelection) return undefined;
      const { from, to } = widenHyperlinkRemovalRange({
        doc: state.doc,
        ...canonicalSelectionRange(state),
      });
      if (!state.selection.empty) return { from, to };
      // A caret inside a linked element widens to the element, whose link
      // is the one the caret is in.
      const $from = state.doc.resolve(from);
      const linkMark = (
        from === to ? $from.marks() : (state.doc.nodeAt(from)?.marks ?? [])
      ).find((mark) => mark.type === documentHyperlinkType(state));
      if (!linkMark) return undefined;
      let contiguous: { from: number; to: number } | undefined;
      let selected: typeof contiguous;
      $from.parent.forEach((node, offset) => {
        if (!node.isInline || !node.marks.some((mark) => mark.eq(linkMark))) {
          contiguous = undefined;
          return;
        }
        const start = $from.start() + offset;
        const end = start + node.nodeSize;
        if (contiguous?.to === start) contiguous.to = end;
        else contiguous = { from: start, to: end };
        if (start <= from && from <= end) selected = contiguous;
      });
      return selected;
    };
    const removeHyperlink = withCanonicalCommand(
      (state, dispatch) => {
        const range = removalRange(state);
        if (!range) return false;
        if (dispatch)
          dispatch(
            removeHyperlinkInRange(
              state,
              state.tr,
              range.from,
              range.to,
            ).scrollIntoView(),
          );
        return true;
      },
      (state) => {
        const range = removalRange(state);
        if (!range) return [];
        const hyperlinkStyleId = getDocumentBuiltInStyles(
          state,
        ).styleIdForBuiltInName(BUILT_IN_STYLE_NAME.hyperlink);
        return [
          {
            type: "removeHyperlink",
            ...range,
            ...(hyperlinkStyleId === undefined ? {} : { hyperlinkStyleId }),
          },
        ];
      },
    );

    const insertHyperlink = (
      text: string,
      href: string,
      tooltip?: string,
    ): Command =>
      withCanonicalCommand(
        (state, dispatch) => {
          if (dispatch) {
            const mark = editedMark(state, {
              href,
              tooltip,
              replaced: leadingLink(state),
            });
            const textNode = state.schema.text(text, [mark]);
            dispatch(
              state.tr.replaceSelectionWith(textNode, false).scrollIntoView(),
            );
          }
          return true;
        },
        (state) =>
          state.selection instanceof CellSelection
            ? []
            : [
                {
                  type: "insertHyperlink",
                  ...canonicalSelectionRange(state),
                  text,
                  href: heldLink(state, href)
                    ? href
                    : normalizeHyperlinkInput(href),
                  ...requestedTooltip(state, tooltip),
                },
              ],
      );

    return {
      commands: {
        setHyperlink,
        removeHyperlink: () => removeHyperlink,
        insertHyperlink,
      },
    };
  },
});
