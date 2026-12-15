import { expect, test } from "bun:test";

import {
  applyDocumentOp,
  DOCUMENT_OP_TYPES,
  normalizeForOps,
  OP_STORIES,
  resolvedDocumentView,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { toMarkdownResult } from "../markdown";
import { parseDocx } from "./parser";
import { createEmptyDocx } from "./rezip";
import { serializeSettingsXml } from "./serializer/settingsSerializer";
import { parseSettings } from "./settingsParser";

const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

for (const enforcement of ["1", "on", "true", "0", "off", "false"]) {
  test(`review decisions respect enforcement ${enforcement}`, async () => {
    const zip = await ZipArchive.read(await createEmptyDocx());
    zip.set(
      "word/settings.xml",
      `<s:settings xmlns:s="${ns}"><s:documentProtection s:edit="trackedChanges" s:enforcement="${enforcement}"/></s:settings>`,
    );
    zip.set(
      "word/document.xml",
      `<w:document xmlns:w="${ns}"><w:body><w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="00000001"><w:ins w:id="7" w:author="Reviewer"><w:r><w:t>pending</w:t></w:r></w:ins></w:p></w:body></w:document>`,
    );
    const buffer = (await zip.generate({ compression: "store" })).buffer;
    const parsed = await parseDocx(buffer, { preloadFonts: false });
    const document = normalizeForOps(parsed);
    const enforced = ["1", "on", "true"].includes(enforcement);
    if (enforced) {
      for (const decision of ["accept", "reject"] as const) {
        const view = resolvedDocumentView(document, decision);
        expect(view.unresolved).toEqual([]);
        expect(view.document.package.settings).toEqual(
          document.package.settings,
        );
      }
      const clean = toMarkdownResult(document, { trackedChanges: "clean" });
      expect(clean.markdown).toContain("pending");
      expect(clean.warnings.join(" ")).not.toContain("could not be resolved");
      const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
      const before = reviewer.getChanges();
      expect(before).toHaveLength(1);
      expect(reviewer.acceptChange(7)).toBe(false);
      expect(reviewer.rejectChange(7)).toBe(false);
      expect(() => reviewer.acceptAll()).toThrow(/protection/);
      expect(() => reviewer.rejectAll()).toThrow(/protection/);
      expect(reviewer.getChanges()).toEqual(before);
    }
    const settings = document.package.settings;
    if (!settings) throw new Error("Missing settings");
    expect(parseSettings(serializeSettingsXml(settings)).enforcedReview).toBe(
      enforced ? "trackedChanges" : undefined,
    );
    for (const decision of ["accept", "reject"] as const) {
      const result = applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [7],
        decision,
      });
      if (!enforced && result.isErr()) throw result.error;
      expect(result.isErr()).toBe(enforced);
    }
  });
}
