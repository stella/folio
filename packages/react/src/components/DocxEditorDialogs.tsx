import { type JSX, lazy, Suspense } from "react";

import type { DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import type {
  EndnoteProperties,
  FootnoteProperties,
  SectionProperties,
} from "@stll/folio-core/types/document";
import type { DeepReadonly } from "@stll/folio-core/types/documentModel";
import type { ReplaceAllSummary } from "@stll/folio-core/utils/findReplace";

import type {
  FindMatch,
  FindOptions,
  FindResult,
} from "./dialogs/findReplaceUtils";
import type { ImagePositionData } from "./dialogs/ImagePositionDialog";
import type { ImagePropertiesData } from "./dialogs/ImagePropertiesDialog";
import type { TableProperties } from "./dialogs/TablePropertiesDialog";
import type { UseFindReplaceReturn } from "./dialogs/useFindReplace";
import type { LinkDialogMount } from "./hooks/useHyperlinkHandlers";

const FindReplaceDialog = lazy(() =>
  import("./dialogs/FindReplaceDialog").then((m) => ({
    default: m.FindReplaceDialog,
  })),
);
const TablePropertiesDialog = lazy(() =>
  import("./dialogs/TablePropertiesDialog").then((m) => ({
    default: m.TablePropertiesDialog,
  })),
);
const ImagePositionDialog = lazy(() =>
  import("./dialogs/ImagePositionDialog").then((m) => ({
    default: m.ImagePositionDialog,
  })),
);
const ImagePropertiesDialog = lazy(() =>
  import("./dialogs/ImagePropertiesDialog").then((m) => ({
    default: m.ImagePropertiesDialog,
  })),
);
const FootnotePropertiesDialog = lazy(() =>
  import("./dialogs/FootnotePropertiesDialog").then((m) => ({
    default: m.FootnotePropertiesDialog,
  })),
);
const PageSetupDialog = lazy(() =>
  import("./dialogs/PageSetupDialog").then((m) => ({
    default: m.PageSetupDialog,
  })),
);
const HyperlinkDialog = lazy(() =>
  import("./dialogs/HyperlinkDialog").then((m) => ({
    default: m.HyperlinkDialog,
  })),
);
const SetNumberingValueDialog = lazy(() =>
  import("./dialogs/SetNumberingValueDialog").then((m) => ({
    default: m.SetNumberingValueDialog,
  })),
);
const InsertSymbolDialog = lazy(() =>
  import("./dialogs/InsertSymbolDialog").then((m) => ({
    default: m.InsertSymbolDialog,
  })),
);

export type FindReplaceMount = {
  state: UseFindReplaceReturn["state"];
  onClose: () => void;
  onFind: (searchText: string, options: FindOptions) => FindResult | null;
  onQueryChange: (searchText: string, options: FindOptions) => void;
  onFindNext: () => FindMatch | null;
  onFindPrevious: () => FindMatch | null;
  onReplace: (replaceText: string) => boolean;
  onReplaceAll: (
    searchText: string,
    replaceText: string,
    options: FindOptions,
  ) => ReplaceAllSummary;
  currentSearch: { queryKey: string; result: FindResult } | null;
  readOnly: boolean;
};

export type TablePropertiesMount = {
  isOpen: boolean;
  onClose: () => void;
  onApply: (props: TableProperties) => void;
  currentProps: Record<string, unknown> | undefined;
};

export type ImagePositionMount = {
  isOpen: boolean;
  onClose: () => void;
  onApply: (data: ImagePositionData) => DocumentEditOutcome;
};

export type ImagePropertiesMount = {
  isOpen: boolean;
  onClose: () => void;
  onApply: (data: ImagePropertiesData) => DocumentEditOutcome;
  currentData: ImagePropertiesData | undefined;
};

export type PageSetupMount = {
  isOpen: boolean;
  onClose: () => void;
  onApply: (props: Partial<SectionProperties>) => void;
  currentProps: DeepReadonly<SectionProperties> | undefined;
};

export type FootnotePropertiesMount = {
  isOpen: boolean;
  onClose: () => void;
  onApply: (
    footnotePr: FootnoteProperties,
    endnotePr: EndnoteProperties,
  ) => void;
  footnotePr: DeepReadonly<FootnoteProperties> | undefined;
  endnotePr: DeepReadonly<EndnoteProperties> | undefined;
};

export type InsertSymbolMount = {
  isOpen: boolean;
  onClose: () => void;
  onInsert: (symbol: string) => DocumentEditOutcome;
};

export type SetNumberingValueMount = {
  isOpen: boolean;
  onClose: () => void;
  onApply: (value: number) => void;
};

export type DocxEditorDialogsProps = {
  findReplace: FindReplaceMount;
  tableProperties: TablePropertiesMount;
  imagePosition: ImagePositionMount;
  imageProperties: ImagePropertiesMount;
  pageSetup: PageSetupMount;
  footnoteProperties: FootnotePropertiesMount;
  insertSymbol: InsertSymbolMount;
  insertLink: LinkDialogMount | null;
  setNumberingValue: SetNumberingValueMount;
};

export function DocxEditorDialogs({
  findReplace,
  tableProperties,
  imagePosition,
  imageProperties,
  pageSetup,
  footnoteProperties,
  insertSymbol,
  insertLink,
  setNumberingValue,
}: DocxEditorDialogsProps): JSX.Element {
  return (
    <Suspense fallback={null}>
      {findReplace.state.dialog.status === "open" && (
        <FindReplaceDialog
          isOpen={true}
          onClose={findReplace.onClose}
          onFind={findReplace.onFind}
          onQueryChange={findReplace.onQueryChange}
          onFindNext={findReplace.onFindNext}
          onFindPrevious={findReplace.onFindPrevious}
          onReplace={findReplace.onReplace}
          onReplaceAll={findReplace.onReplaceAll}
          initialSearchText={findReplace.state.searchText}
          selectedSearchText={findReplace.state.selectedSearchText}
          currentSearch={findReplace.currentSearch}
          readOnly={findReplace.readOnly}
          replaceMode={findReplace.state.dialog.mode === "replace"}
          focusRequest={findReplace.state.focusRequest}
        />
      )}
      {tableProperties.isOpen && (
        <TablePropertiesDialog
          isOpen={tableProperties.isOpen}
          onClose={tableProperties.onClose}
          onApply={tableProperties.onApply}
          {...(tableProperties.currentProps
            ? { currentProps: tableProperties.currentProps }
            : {})}
        />
      )}
      {imagePosition.isOpen && (
        <ImagePositionDialog
          isOpen={imagePosition.isOpen}
          onClose={imagePosition.onClose}
          onApply={imagePosition.onApply}
        />
      )}
      {imageProperties.isOpen && (
        <ImagePropertiesDialog
          isOpen={imageProperties.isOpen}
          onClose={imageProperties.onClose}
          onApply={imageProperties.onApply}
          {...(imageProperties.currentData
            ? { currentData: imageProperties.currentData }
            : {})}
        />
      )}
      {pageSetup.isOpen && (
        <PageSetupDialog
          isOpen={pageSetup.isOpen}
          onClose={pageSetup.onClose}
          onApply={pageSetup.onApply}
          {...(pageSetup.currentProps
            ? { currentProps: pageSetup.currentProps }
            : {})}
        />
      )}
      {footnoteProperties.isOpen && (
        <FootnotePropertiesDialog
          isOpen={footnoteProperties.isOpen}
          onClose={footnoteProperties.onClose}
          onApply={footnoteProperties.onApply}
          {...(footnoteProperties.footnotePr
            ? { footnotePr: footnoteProperties.footnotePr }
            : {})}
          {...(footnoteProperties.endnotePr
            ? { endnotePr: footnoteProperties.endnotePr }
            : {})}
        />
      )}
      {insertSymbol.isOpen && (
        <InsertSymbolDialog
          isOpen={insertSymbol.isOpen}
          onClose={insertSymbol.onClose}
          onInsert={insertSymbol.onInsert}
        />
      )}
      {insertLink !== null && <HyperlinkDialog isOpen={true} {...insertLink} />}
      {setNumberingValue.isOpen && (
        <SetNumberingValueDialog
          isOpen={setNumberingValue.isOpen}
          onClose={setNumberingValue.onClose}
          onApply={setNumberingValue.onApply}
        />
      )}
    </Suspense>
  );
}
