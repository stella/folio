import { wellFormedXmlIssues } from "@stll/docx-core/xml";
import type { XmlResourceLimits } from "@stll/docx-core/xml/limits";

import {
  readDocumentSectionFacts,
  sectionCollector,
} from "./documentSectionFacts";
import { spellingCollector } from "./ensureParaIds";
import { numericIdCollector } from "./numericIdNormalization";

export const scanWrittenDocument = (
  xml: string,
  limits?: XmlResourceLimits,
) => {
  const sections = sectionCollector();
  const ids = numericIdCollector();
  const spelling = spellingCollector(xml, "word/document.xml");
  const issues = wellFormedXmlIssues(xml, {
    ...(limits && { limits }),
    namespaces: "require-bound-prefixes",
    observe: {
      visitElement: spelling.visitElement,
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
    spelling: issues.length === 0 ? spelling.finish() : undefined,
    validIds: ids.valid() && issues.length === 0,
    sectionFacts: () => {
      // Malformed source can be carried through a save. Only its tolerant read is complete.
      if (issues.length) return readDocumentSectionFacts(xml);
      return sections.facts();
    },
  };
};
export type WrittenDocument = ReturnType<typeof scanWrittenDocument>;
