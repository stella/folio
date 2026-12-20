import { TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { sanitizeExternalUrl } from "../utils/urlSecurity";
import type { ActiveEditorStoryTarget } from "./activeEditorStory";
import type { FolioEditor } from "./folioEditor";

export function currentCommentRange(view: EditorView) {
  if (view.isDestroyed || view.composing || !view.editable) return null;
  const { selection, doc } = view.state;
  if (!(selection instanceof TextSelection) || selection.empty) return null;
  const { from, to } = selection;
  return doc.textBetween(from, to) ? { from, to } : null;
}

type CaptureOptions = {
  author: string;
  getActiveBody: () => EditorView | null;
  getEditor: () => FolioEditor | null;
};

/** Selection changes keep the captured range. A different story or revision invalidates it. */
export function captureBodyCommentSelection({
  author,
  getActiveBody,
  getEditor,
}: CaptureOptions) {
  const view = getActiveBody();
  const api = getEditor();
  if (!view || !api) return null;
  const range = currentCommentRange(view);
  if (!range) return null;
  const { doc } = view.state;
  const version = api.getCanonicalCommittedVersion();
  if (version === null) return null;
  const { from, to } = range;
  return {
    create: (text: string) => {
      if (
        getActiveBody() !== view ||
        view.isDestroyed ||
        view.state.doc !== doc ||
        getEditor() !== api ||
        api.getCanonicalCommittedVersion() !== version
      )
        return { status: "stale" } as const;
      return api.applyCanonicalComment({
        type: "create",
        author,
        text,
        anchor: { kind: "selection", from, to, story: "main" },
      });
    },
  };
}

type ExternalLink = {
  anchorEl: HTMLAnchorElement;
  href: string;
  displayText: string;
  tooltip?: string;
};

export function hostHandlesExternalLink(
  link: ExternalLink,
  handler: ((link: ExternalLink) => "handled" | "default") | undefined,
) {
  if (!handler) return false;
  const href = sanitizeExternalUrl(link.href);
  return (
    !!href &&
    handler({
      anchorEl: link.anchorEl,
      href,
      displayText: link.displayText,
      ...(link.tooltip ? { tooltip: link.tooltip } : {}),
    }) === "handled"
  );
}

type Story = ActiveEditorStoryTarget["type"];

/** A caret can move while a menu is open. Offsets cannot cross a view, story or document change. */
export function captureMenuTarget(view: EditorView, story: Story) {
  const { doc } = view.state;
  return (current: EditorView, active: Story) =>
    active === story &&
    view === current &&
    !view.isDestroyed &&
    current.state.doc === doc;
}
