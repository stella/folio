/**
 * Hyperlink Mark Extension
 */

import { panic } from "better-result";
import type { AttributeSpec, Mark } from "prosemirror-model";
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

    /**
     * The link of each selected text, in document order: `undefined` where it
     * has none. A caret selects no text, also inside a link.
     */
    const selectedLinks = ({
      doc,
      selection: { from, to, empty },
    }: EditorState) => {
      const links: (Mark | undefined)[] = [];
      if (empty) return links;
      doc.nodesBetween(from, to, ({ isText, marks }) => {
        const link = marks.find((mark) => mark.type.name === "hyperlink");
        if (link || isText) links.push(link);
      });
      return links;
    };

    /**
     * What a link edit writes. An address the document already holds stays as
     * it is, whatever its form; any other is input, and is normalized. No
     * tooltip keeps the replaced link's own and an empty one takes it off; a
     * new link has none to take off, so there an empty one asks for nothing.
     */
    const linkEdit = (
      state: EditorState,
      typedHref: string,
      tooltip: string | undefined,
    ) => {
      const links = selectedLinks(state);
      const held = links.find(
        (link) => link && expectHyperlinkMarkAttrs(link).href === typedHref,
      );
      const href = held ? typedHref : normalizeHyperlinkInput(typedHref);
      return {
        links,
        mark: (replaced: Mark | undefined) =>
          documentHyperlinkType(state).create({
            ...held?.attrs,
            href,
            tooltip:
              (tooltip ??
                (replaced && expectHyperlinkMarkAttrs(replaced).tooltip)) ||
              null,
          }),
        request: {
          href,
          ...(tooltip === undefined || (tooltip === "" && !links.some(Boolean))
            ? {}
            : { tooltip }),
        },
      };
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
            const { links, mark } = linkEdit(state, href, tooltip);
            let tr = state.tr.addMark(from, to, mark(links.find(Boolean)));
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
                  ...linkEdit(state, href, tooltip).request,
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
            // Retyped text keeps the tooltip of the link it starts in.
            const { links, mark } = linkEdit(state, href, tooltip);
            const textNode = state.schema.text(text, [mark(links.at(0))]);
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
                  ...linkEdit(state, href, tooltip).request,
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
