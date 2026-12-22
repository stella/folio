import { useEffect, useMemo, useSyncExternalStore } from "react";

import {
  type LayoutPositions,
  readLayoutPositions,
} from "@stll/folio-core/layout-bridge/engine/selectionRects";
import type {
  FlowBlock,
  Layout,
  Measure,
} from "@stll/folio-core/layout-engine/types";
import { paintedScale } from "@stll/folio-core/utils/paintedScale";

import { useEqualState } from "../hooks/keepEqual";
import type { HiddenProseMirrorRemoteSelection } from "./HiddenProseMirror";
import {
  type RemoteSelectionGeometry,
  retainRemoteSelectionGeometry,
} from "./remoteSelectionGeometry";
import { SelectionOverlay } from "./SelectionOverlay";

type SharedOverlayProps = {
  getPagesContainer: () => HTMLDivElement | null;
};

type RemoteSelectionOverlayProps = SharedOverlayProps & {
  positions: LayoutPositions;
  remoteSelection: HiddenProseMirrorRemoteSelection;
};

export type RemoteSelectionLayoutArtifacts = {
  blocks: FlowBlock[];
  layout: Layout | null;
  measures: Measure[];
};

type RemoteSelectionOverlaysProps = SharedOverlayProps & {
  getLayoutArtifacts: () => RemoteSelectionLayoutArtifacts;
  subscribeLayout: (listener: () => void) => () => void;
  remoteSelections: readonly HiddenProseMirrorRemoteSelection[];
};

const getPageOverlayOffset = (pagesContainer: HTMLDivElement) => {
  const overlay = pagesContainer.parentElement?.querySelector(
    '[data-testid="selection-overlay"]',
  );
  const firstPage = pagesContainer.querySelector(".layout-page");
  const scale = paintedScale(pagesContainer);
  if (!overlay || !firstPage || scale === undefined) {
    return null;
  }

  const overlayRect = overlay.getBoundingClientRect();
  const pageRect = firstPage.getBoundingClientRect();
  return {
    x: (pageRect.left - overlayRect.left) / scale,
    y: (pageRect.top - overlayRect.top) / scale,
  };
};

/** Every peer's selection, read from the layout in one pass. */
export const RemoteSelectionOverlays = ({
  getLayoutArtifacts,
  subscribeLayout,
  getPagesContainer,
  remoteSelections,
}: RemoteSelectionOverlaysProps) => {
  const layout = useSyncExternalStore(
    subscribeLayout,
    () => getLayoutArtifacts().layout,
  );
  const positions = useMemo(() => {
    if (!layout) return null;
    const { blocks, measures } = getLayoutArtifacts();
    return readLayoutPositions(layout, blocks, measures);
  }, [getLayoutArtifacts, layout]);
  if (!positions) return null;
  return remoteSelections.map((remoteSelection) => (
    <RemoteSelectionOverlay
      key={remoteSelection.peer}
      getPagesContainer={getPagesContainer}
      positions={positions}
      remoteSelection={remoteSelection}
    />
  ));
};

const RemoteSelectionOverlay = ({
  positions,
  getPagesContainer,
  remoteSelection,
}: RemoteSelectionOverlayProps) => {
  const [geometry, setGeometry] = useEqualState<RemoteSelectionGeometry | null>(
    null,
  );

  useEffect(() => {
    const pagesContainer = getPagesContainer();
    const offset = pagesContainer ? getPageOverlayOffset(pagesContainer) : null;
    if (!offset) {
      setGeometry(null);
      return;
    }

    const from = Math.min(remoteSelection.anchor, remoteSelection.head);
    const to = Math.max(remoteSelection.anchor, remoteSelection.head);
    const nextSelectionRects = positions
      .selectionRects(from, to)
      .map((rect) => ({
        height: rect.height,
        pageIndex: rect.pageIndex,
        width: rect.width,
        x: rect.x + offset.x,
        y: rect.y + offset.y,
      }));
    const caretResult = positions.caretAt(remoteSelection.head);
    const caretPosition =
      caretResult.type === "shown"
        ? {
            ...caretResult.caret,
            x: caretResult.caret.x + offset.x,
            y: caretResult.caret.y + offset.y,
          }
        : null;

    setGeometry((previous) =>
      retainRemoteSelectionGeometry(previous, {
        caretPosition,
        selectionRects: nextSelectionRects,
      }),
    );
  }, [
    positions,
    getPagesContainer,
    remoteSelection.anchor,
    remoteSelection.head,
    setGeometry,
  ]);

  if (!geometry) {
    return null;
  }

  const { caretPosition, selectionRects } = geometry;

  return (
    <>
      <SelectionOverlay
        blinkInterval={0}
        caretColor={remoteSelection.color}
        caretPosition={caretPosition}
        caretWidth={2}
        isFocused
        selectionColor={`color-mix(in srgb, ${remoteSelection.color} 24%, transparent)`}
        selectionRects={selectionRects}
      />
      {caretPosition && (
        <div
          className="pointer-events-none absolute z-20 rounded-sm px-1 py-0.5 text-[10px] leading-none shadow-sm"
          data-peer={remoteSelection.peer}
          style={{
            backgroundColor: remoteSelection.color,
            color: "var(--background)",
            left: caretPosition.x,
            top: Math.max(0, caretPosition.y - 18),
          }}
        >
          {remoteSelection.name}
        </div>
      )}
    </>
  );
};
