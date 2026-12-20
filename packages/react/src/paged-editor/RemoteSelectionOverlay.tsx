import { useEffect } from "react";

import {
  getCaretPosition,
  selectionToRects,
} from "@stll/folio-core/layout-bridge/engine/selectionRects";
import type {
  FlowBlock,
  Layout,
  Measure,
} from "@stll/folio-core/layout-engine/types";

import { useEqualState } from "../hooks/keepEqual";
import type { HiddenProseMirrorRemoteSelection } from "./HiddenProseMirror";
import {
  type RemoteSelectionGeometry,
  retainRemoteSelectionGeometry,
} from "./remoteSelectionGeometry";
import { SelectionOverlay } from "./SelectionOverlay";

type RemoteSelectionOverlayProps = {
  blocks: FlowBlock[];
  layout: Layout;
  measures: Measure[];
  getPagesContainer: () => HTMLDivElement | null;
  remoteSelection: HiddenProseMirrorRemoteSelection;
  zoom: number;
};

const getPageOverlayOffset = (pagesContainer: HTMLDivElement, zoom: number) => {
  const overlay = pagesContainer.parentElement?.querySelector(
    '[data-testid="selection-overlay"]',
  );
  const firstPage = pagesContainer.querySelector(".layout-page");
  if (!overlay || !firstPage) {
    return null;
  }

  const overlayRect = overlay.getBoundingClientRect();
  const pageRect = firstPage.getBoundingClientRect();
  return {
    x: (pageRect.left - overlayRect.left) / zoom,
    y: (pageRect.top - overlayRect.top) / zoom,
  };
};

export const RemoteSelectionOverlay = ({
  blocks,
  layout,
  measures,
  getPagesContainer,
  remoteSelection,
  zoom,
}: RemoteSelectionOverlayProps) => {
  const [geometry, setGeometry] = useEqualState<RemoteSelectionGeometry | null>(
    null,
  );

  useEffect(() => {
    const pagesContainer = getPagesContainer();
    const offset = pagesContainer
      ? getPageOverlayOffset(pagesContainer, zoom)
      : null;
    if (!offset) {
      setGeometry(null);
      return undefined;
    }

    const from = Math.min(remoteSelection.anchor, remoteSelection.head);
    const to = Math.max(remoteSelection.anchor, remoteSelection.head);
    const nextSelectionRects = selectionToRects(
      layout,
      blocks,
      measures,
      from,
      to,
    ).map((rect) => ({
      height: rect.height,
      pageIndex: rect.pageIndex,
      width: rect.width,
      x: rect.x + offset.x,
      y: rect.y + offset.y,
    }));
    const caretBase = getCaretPosition(
      layout,
      blocks,
      measures,
      remoteSelection.head,
    );
    const caretPosition = caretBase
      ? {
          ...caretBase,
          x: caretBase.x + offset.x,
          y: caretBase.y + offset.y,
        }
      : null;

    setGeometry((previous) =>
      retainRemoteSelectionGeometry(previous, {
        caretPosition,
        selectionRects: nextSelectionRects,
      }),
    );
  }, [
    blocks,
    layout,
    measures,
    getPagesContainer,
    remoteSelection.anchor,
    remoteSelection.head,
    zoom,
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
