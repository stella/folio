import { useCallback, useRef } from "react";

import type { EditorView } from "prosemirror-view";

import {
  createVisualLineState,
  handleVisualLineKeyDown,
} from "@stll/folio-core/prosemirror/utils/visualLineNavigation";

export type VisualLineNavigationOptions = {
  pagesContainerRef: React.RefObject<HTMLDivElement | null>;
  /** Runs a pending layout, so the pages show the view's current state. */
  finishLayout: () => void;
};

/** Bind the framework-neutral visual-line navigation state to React. */
export function useVisualLineNavigation({
  pagesContainerRef,
  finishLayout,
}: VisualLineNavigationOptions): {
  handlePMKeyDown: (view: EditorView, event: KeyboardEvent) => boolean;
} {
  const stateRef = useRef(createVisualLineState());
  const handlePMKeyDown = useCallback(
    (view: EditorView, event: KeyboardEvent): boolean =>
      handleVisualLineKeyDown(stateRef.current, view, event, {
        container: pagesContainerRef.current,
        finishLayout,
      }),
    [finishLayout, pagesContainerRef],
  );

  return { handlePMKeyDown };
}
