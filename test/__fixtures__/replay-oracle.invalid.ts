// Shapes folio-replay-oracle/public-imports-only must flag.
import { paragraphLength } from "@stll/docx-core/ops";
import type { FolioDocxReviewer } from "@stll/folio-core/ai-edits/headless";

import { modelFromRows } from "../consumer-scenarios/support/table-oracle";

export type { Row } from "../consumer-scenarios/support/oracle";

void import("../consumer-scenarios/support/paragraph-identity");

declare const reviewer: FolioDocxReviewer;
void reviewer;
void paragraphLength;
void modelFromRows;
