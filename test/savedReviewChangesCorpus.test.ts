import { expect, test } from "bun:test";
import { readFile } from "node:fs/promises";
import path from "node:path";

import { FolioDocxReviewer } from "../packages/core/src/ai-edits/headless";
import {
  CORPUS_TIERS,
  loadCorpusLock,
  sha256Bytes,
  sha256Text,
  sourceCheckoutPath,
} from "../scripts/lib/corpus-manifest";
import { checkSavedDecisions } from "./savedReviewChangesCorpus";

// External fixtures, staged by corpus:fetch. Pin the set of inputs that
// cannot open so a newly refused file cannot disappear from the check.
test.skipIf(process.env["FOLIO_REVIEW_CORPUS"] !== "1")(
  "the saved public files reopen with the revisions left by either decision",
  async () => {
    const lock = await loadCorpusLock();
    const seen = new Set<string>();
    const refused: string[] = [];
    for (const source of lock.sources) {
      if (source.tier !== CORPUS_TIERS.permissive) continue;
      for (const file of source.files) {
        if (seen.has(file.sha256)) continue;
        seen.add(file.sha256);
        const bytes = new Uint8Array(
          await readFile(path.join(sourceCheckoutPath(source.id), file.path)),
        );
        expect(sha256Bytes(bytes)).toBe(file.sha256);
        let reviewer: FolioDocxReviewer;
        try {
          reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
        } catch {
          refused.push(file.sha256);
          continue;
        }
        await checkSavedDecisions(reviewer, "accept");
        await checkSavedDecisions(
          await FolioDocxReviewer.fromBuffer(bytes.buffer),
          "reject",
        );
      }
    }
    expect(sha256Text(refused.sort().join("\n"))).toBe(
      "a77f8d1a0dc05f40a7b3cb2b296d302d37a58418dfde9081042b5a9a3277657e",
    );
  },
  3600000,
);
