import { panic } from "better-result";

import type { FolioAIBlock } from "../packages/core/src/ai-edits/types";
import type { FlowBlock } from "../packages/core/src/layout-engine/types";

/** A fixture expecting paragraph content must reject an opaque diagnostic carrier. */
export const expectParagraphBlock = (block: FolioAIBlock | undefined) => {
  if (block === undefined) return panic("The fixture has no paragraph block.");
  switch (block.kind) {
    case "paragraph":
    case "heading":
    case "listItem":
      return block;
    case "diagnostic":
      return panic(
        "The fixture returned an opaque diagnostic instead of paragraph content.",
      );
    default: {
      const unreachable: never = block;
      return panic("Unhandled fixture block kind", { block: unreachable });
    }
  }
};

/** A fixture expecting a paragraph flow block must reject breaks, tables and frames. */
export const expectParagraphFlowBlock = (block: FlowBlock | undefined) => {
  if (block === undefined) return panic("The fixture has no flow block.");
  if (block.kind !== "paragraph") {
    return panic("The fixture expected a paragraph flow block.", {
      kind: block.kind,
    });
  }
  return block;
};
