import {
  type FolioDocxReviewer,
  getFolioDocxComparisonAccess,
} from "../ai-edits/headless";
import {
  remapFolioAIEditSnapshotNumberingReferences,
  remapFolioAIEditSnapshotStyleReferences,
} from "../ai-edits/snapshot";
import type { FolioAIEditSnapshot } from "../ai-edits/types";
import { createStyleResolver } from "../prosemirror/styles/styleResolver";
import type { ImportReferencedStyleDefinitionsResult } from "./style-resources";

type ImportStyleClosureWithNumberingOptions = {
  destination: FolioDocxReviewer;
  source: FolioDocxReviewer;
  snapshots: readonly FolioAIEditSnapshot[];
  importedHeaderFooterSnapshots: readonly FolioAIEditSnapshot[];
  numberingReferences: readonly { numId: number; level: number }[];
};

/** Import numbering before styles bind to it, then rebind the source snapshots once. */
export const importStyleClosureWithNumbering = ({
  destination,
  source,
  snapshots,
  importedHeaderFooterSnapshots,
  numberingReferences,
}: ImportStyleClosureWithNumberingOptions): {
  styleImport: ImportReferencedStyleDefinitionsResult;
  numberingStage: "unchanged" | "staged" | "conflict";
  snapshots: FolioAIEditSnapshot[];
} => {
  const access = getFolioDocxComparisonAccess(destination);
  const numbering = getFolioDocxComparisonAccess(source).numberingDefinitions();
  const numberingReferenceMap = access.planTargetNumberingReferences(
    numbering,
    numberingReferences,
  );
  const staged: ReturnType<typeof access.stageTargetNumbering> =
    numberingReferenceMap === null
      ? { status: "conflict" }
      : access.stageTargetNumbering(
          numbering,
          numberingReferences,
          numberingReferenceMap,
        );
  const styleImport = access.stageTargetStyles({
    source,
    snapshots,
    importedHeaderFooterSnapshots,
    ...(numberingReferenceMap !== null && { numberingReferenceMap }),
    ...(staged.status === "staged" && {
      numberingStyleLinks: staged.styleLinks,
    }),
  });
  const numberingStage = staged.status;
  const reboundSnapshots = snapshots.map((snapshot) => {
    const styleRebound =
      styleImport.status === "unalignable"
        ? snapshot
        : remapFolioAIEditSnapshotStyleReferences({
            snapshot,
            styleIdMap: styleImport.styleIdMap,
            ...(styleImport.clearedStyleIds !== undefined && {
              clearedStyleIds: styleImport.clearedStyleIds,
            }),
            defaultParagraphStyleId: styleImport.defaultParagraphStyleId,
            importedStyleResolver: createStyleResolver(styleImport.styles),
            reconcileAuthoredFormatting: true,
          });
    return numberingReferenceMap === null
      ? styleRebound
      : remapFolioAIEditSnapshotNumberingReferences(
          styleRebound,
          numberingReferenceMap,
        );
  });
  return { styleImport, numberingStage, snapshots: reboundSnapshots };
};
