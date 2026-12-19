/** Thin React binding for core's persistent header/footer editor manager. */
import {
  forwardRef,
  memo,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useRef,
} from "react";
import type { CSSProperties, NamedExoticComponent, RefAttributes } from "react";

import type { EditorView } from "prosemirror-view";

import {
  createHeaderFooterEditorManager,
  enumerateDocumentHeaderFooterParts,
  enumerateHeaderFooterParts,
} from "@stll/folio-core/controller/headerFooterEditorManager";
import type {
  HeaderFooterEditorManager,
  HeaderFooterPartKey,
  HeaderFooterPartKind,
} from "@stll/folio-core/controller/headerFooterEditorManager";
import type { HiddenEditorApi } from "@stll/folio-core/controller/hiddenEditorApi";
import type { CanonicalRefusalGround } from "@stll/folio-core/types/canonicalCapabilities";
import type {
  Document,
  HeaderFooter,
  StyleDefinitions,
} from "@stll/folio-core/types/document";
import type {
  DeepReadonly,
  ReadonlyDocument,
} from "@stll/folio-core/types/documentModel";

import "prosemirror-view/style/prosemirror.css";

export type HfPartKind = HeaderFooterPartKind;
export type HfPartKey = HeaderFooterPartKey;

export type HiddenHeaderFooterPMsRef = {
  insertPageField: HeaderFooterEditorManager["insertPageField"];
  getHostElement: () => HTMLElement | null;
  getView: (rId: string) => EditorView | null;
  listSlots: () => HfPartKey[];
  /** Brings every mounted header and footer editor to the session's document. */
  sync: () => void;
};

export type HiddenHeaderFooterPMsProps = {
  /** The document model; the header and footer editors only read it. */
  document: ReadonlyDocument | null;
  readOnly?: boolean;
  getCanonicalApi?: () => HiddenEditorApi | null;
  /**
   * The canonical session's own document, read without a copy; null outside
   * a session. The editor's story managers only read it.
   */
  readCanonicalDocument: () => ReadonlyDocument | null;
  onSessionRefusal?: (
    reason: string,
    ground: CanonicalRefusalGround,
    error?: Error,
  ) => void;
  styles?: DeepReadonly<StyleDefinitions> | null;
  defaultTabStopTwips?: number | null;
  onTransaction?: (
    rId: string,
    kind: HfPartKind,
    view: EditorView,
    docChanged: boolean,
    selectionChanged: boolean,
  ) => void;
};

export const enumerateHfSlotsFromParts: ({
  headers,
  footers,
}: {
  headers: Map<string, HeaderFooter> | undefined;
  footers: Map<string, HeaderFooter> | undefined;
}) => HeaderFooterPartKey[] = enumerateHeaderFooterParts;
export const enumerateHfSlots: (
  document: Document | null,
) => HeaderFooterPartKey[] = enumerateDocumentHeaderFooterParts;

const HOST_STYLES: CSSProperties = {
  position: "fixed",
  left: -9999,
  top: 0,
  opacity: 0,
  zIndex: -1,
  pointerEvents: "none",
};

/* eslint-disable prefer-arrow-callback -- preserve the component name in React DevTools. */
export const HiddenHeaderFooterPMs: NamedExoticComponent<
  HiddenHeaderFooterPMsProps & RefAttributes<HiddenHeaderFooterPMsRef>
> = memo(
  forwardRef<HiddenHeaderFooterPMsRef, HiddenHeaderFooterPMsProps>(
    function HiddenHeaderFooterPMs(props, ref) {
      const hostRef = useRef<HTMLDivElement>(null);
      const committed = useRef(props);
      const managerRef = useRef<HeaderFooterEditorManager | null>(null);
      useLayoutEffect(() => {
        // A host document replacement must resync even when the session reader is stable.
        committed.current = props;
        const manager =
          managerRef.current ??
          createHeaderFooterEditorManager({
            getHost: () => hostRef.current,
            getReadOnly: () => committed.current.readOnly ?? false,
            getStyles: () => committed.current.styles,
            getCanonicalApi: () =>
              committed.current.getCanonicalApi?.() ?? null,
            readCanonicalDocument: () =>
              committed.current.readCanonicalDocument(),
            onSessionRefusal: (reason, ground, error) =>
              committed.current.onSessionRefusal?.(reason, ground, error),
            onTransaction: ({
              rId,
              kind,
              view,
              docChanged,
              selectionChanged,
            }) => {
              committed.current.onTransaction?.(
                rId,
                kind,
                view,
                docChanged,
                selectionChanged,
              );
            },
          });
        managerRef.current = manager;
        manager.sync();
      }, [props]);

      useEffect(
        () => () => {
          managerRef.current?.destroy();
        },
        [],
      );

      useImperativeHandle(
        ref,
        () => ({
          getHostElement: () => hostRef.current,
          getView: (rId) => managerRef.current?.getView(rId) ?? null,
          insertPageField: (rId, field) =>
            managerRef.current?.insertPageField(rId, field) ?? false,
          listSlots: () => managerRef.current?.listSlots() ?? [],
          sync: () => managerRef.current?.sync(),
        }),
        [],
      );

      return (
        <div
          ref={hostRef}
          className="paged-editor__hidden-hf-pm"
          style={HOST_STYLES}
        />
      );
    },
  ),
);
/* eslint-enable prefer-arrow-callback */

HiddenHeaderFooterPMs.displayName = "HiddenHeaderFooterPMs";
