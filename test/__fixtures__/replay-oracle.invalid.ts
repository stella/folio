// Shapes folio-replay-oracle/public-imports-only must flag.
import { orderBatchOperations } from "@stll/docx-core/ops";
import type { FolioDocxReviewer } from "@stll/folio-core/ai-edits/headless";

import { sequentialGroups } from "../consumer-scenarios/support/batch-replay-order";

export type { Row } from "../consumer-scenarios/support/oracle";

void import("../consumer-scenarios/support/paragraph-identity");

declare const reviewer: FolioDocxReviewer;
void reviewer;
void orderBatchOperations;
void sequentialGroups;
