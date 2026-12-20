import type { EditorView } from "prosemirror-view";
/**
 * Vue port of packages/react/src/paged-editor/useVisualLineNavigation.ts.
 * Wraps the framework-agnostic algorithm in core. Same sticky X +
 * across-line nav semantics; the composable just owns the mutable
 * state object.
 */
import { type Ref } from "vue";

import {
  createVisualLineState,
  findLineElementAtPosition as coreFindLineElementAtPosition,
  findPositionOnLineAtClientX as coreFindPositionOnLineAtClientX,
  getCaretClientX as coreGetCaretClientX,
  handleVisualLineKeyDown,
} from "@stll/folio-core/prosemirror/utils/visualLineNavigation";

export type UseVisualLineNavigationReturn = {
  state: ReturnType<typeof createVisualLineState>;
  getCaretClientX: (pmPos: number) => number | null;
  findLineElementAtPosition: (pmPos: number) => HTMLElement | null;
  findPositionOnLineAtClientX: (
    line: HTMLElement,
    clientX: number,
  ) => number | null;
  handlePMKeyDown: (view: EditorView, event: KeyboardEvent) => boolean;
};

export function useVisualLineNavigation(
  pagesContainer: Ref<HTMLElement | null>,
  /** Runs a pending layout, so the pages show the view's current state. */
  finishLayout: () => void,
): UseVisualLineNavigationReturn {
  const state = createVisualLineState();

  function getCaretClientX(pmPos: number): number | null {
    const c = pagesContainer.value;
    return c ? coreGetCaretClientX(c, pmPos) : null;
  }
  function findLineElementAtPosition(pmPos: number): HTMLElement | null {
    const c = pagesContainer.value;
    return c ? coreFindLineElementAtPosition(c, pmPos) : null;
  }
  function findPositionOnLineAtClientX(
    line: HTMLElement,
    clientX: number,
  ): number | null {
    return coreFindPositionOnLineAtClientX(line, clientX);
  }
  function handlePMKeyDown(view: EditorView, event: KeyboardEvent): boolean {
    return handleVisualLineKeyDown(state, view, event, {
      container: pagesContainer.value,
      finishLayout,
    });
  }

  return {
    state,
    getCaretClientX,
    findLineElementAtPosition,
    findPositionOnLineAtClientX,
    handlePMKeyDown,
  };
}
