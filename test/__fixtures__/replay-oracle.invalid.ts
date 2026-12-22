// Shapes folio-replay-oracle/public-imports-only must flag.
import { orderBatchOperations } from "@stll/docx-core/ops";
import type { FolioDocxReviewer } from "@stll/folio-core/ai-edits/headless";

import { sequentialGroups } from "../consumer-scenarios/support/batch-replay-order.ts";

export type { Row } from "../consumer-scenarios/support/oracle.ts";

void import("../consumer-scenarios/support/paragraph-identity.ts");

declare const reviewer: FolioDocxReviewer;
void reviewer;
void orderBatchOperations;
void sequentialGroups;
