import { PARSE_WARNING_CODES } from "@stll/docx-core/model";
import {
  dropUnusableResolutionJoins,
  storyParagraphs,
} from "@stll/docx-core/ops";

import type { BlockContent } from "../types/document";
import { sliceText } from "../utils/sliceText";
import type { PackageXmlScan } from "./packageXmlScan";
import type { ParseContext } from "./parseContext";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { reviewProvenanceIssue } from "./reviewResolutionProvenance";
import {
  getLocalName,
  resolveAttributeNamespaceUri,
  type XmlElement,
} from "./xmlParser";

/** The longest value a warning quotes; the rest is elided. */
const QUOTED_VALUE_LIMIT = 200;

/** One provenance value the reader drops. */
export type DroppedReviewProvenance = {
  readonly element: string | undefined;
  readonly attribute: string;
  readonly value: string;
  readonly issue: NonNullable<ReturnType<typeof reviewProvenanceIssue>>;
};

/** Whether a part may hold review provenance; one that may not needs no reading. */
export const mayHoldReviewProvenance = (xml: string): boolean =>
  xml.includes(FOLIO_REVIEW_HISTORY_NAMESPACE);

/** The provenance values of an element the reader drops, in attribute order. */
export const droppedReviewProvenance = (
  element: XmlElement,
): DroppedReviewProvenance[] => {
  const dropped: DroppedReviewProvenance[] = [];
  for (const [name, rawValue] of Object.entries(element.attributes ?? {})) {
    if (
      !name.includes(":") ||
      name.startsWith("xmlns:") ||
      resolveAttributeNamespaceUri(element, name) !==
        FOLIO_REVIEW_HISTORY_NAMESPACE
    )
      continue;
    const attribute = getLocalName(name);
    const value = String(rawValue);
    const issue = reviewProvenanceIssue(attribute, value);
    if (issue === undefined) continue;
    dropped.push({ element: element.name, attribute, value, issue });
  }
  return dropped;
};

/**
 * Report each review provenance value the reader drops: a version, a field or
 * a value folio cannot read. Reading drops them and keeps the revisions; this
 * is how the host learns that it did.
 */
export const diagnoseReviewProvenance = (
  { parts }: Pick<PackageXmlScan, "parts">,
  context: ParseContext,
): void => {
  for (const [part, { droppedProvenance }] of parts) {
    if (droppedProvenance.length === 0) continue;
    const scoped = context.scoped({ part });
    for (const { element, attribute, value, issue } of droppedProvenance)
      scoped.warn({
        code: PARSE_WARNING_CODES.reviewProvenanceDropped,
        ...(element === undefined ? {} : { element }),
        value:
          value.length > QUOTED_VALUE_LIMIT
            ? `${sliceText({ text: value, units: "codeUnits", end: QUOTED_VALUE_LIMIT })}...`
            : value,
        detail:
          issue === "unsupportedVersion"
            ? `${attribute}: unsupported version`
            : `${attribute}: invalid value`,
      });
  }
};

/**
 * Drop from one story's blocks the resolution joins no resolution could use,
 * and report them. Each value reads by itself; what it names is not in the
 * story. Joins are advice on how a decided change closes up, and a value
 * nobody could follow must not keep the change it annotates from being
 * decided.
 */
export const dropUnusableReviewProvenance = (
  content: BlockContent[],
  context: ParseContext | undefined,
): void => {
  const count = dropUnusableResolutionJoins(
    storyParagraphs({ content }).map(({ paragraph }) => paragraph),
  );
  if (count === 0) return;
  context?.warn({
    code: PARSE_WARNING_CODES.reviewProvenanceDropped,
    count,
    detail: "joins naming records the story does not hold",
  });
};
