import { wellFormedXmlIssues } from "@stll/docx-core/xml";

import {
  readDocumentSectionFacts,
  sectionCollector,
} from "./documentSectionFacts";
import { numericIdCollector } from "./numericIdNormalization";

export const scanWrittenDocument = (xml: string) => {
  const sections = sectionCollector();
  const ids = numericIdCollector();
  const issues = wellFormedXmlIssues(xml, {
    namespaces: "require-bound-prefixes",
    observe: {
      open(element) {
        sections.open(element);
        ids.open(element);
      },
      close: sections.close,
    },
  });
  return {
    xml,
    issues,
    validIds: ids.valid() && issues.length === 0,
    sectionFacts: () => {
      // Malformed source can be carried through a save. Only its tolerant read is complete.
      if (issues.length) return readDocumentSectionFacts(xml);
      return sections.facts();
    },
  };
};
export type WrittenDocument = ReturnType<typeof scanWrittenDocument>;
