// Shapes folio-replay-oracle/public-imports-only must accept.
import { panic } from "better-result";
import { readFileSync } from "node:fs";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioAIBlock,
} from "@stll/folio-core/server";

declare const block: FolioAIBlock;
void block;
void panic;
void readFileSync;
void FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION;
