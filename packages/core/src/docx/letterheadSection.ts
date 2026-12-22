import { escapeXmlAttribute } from "@stll/docx-core";
import { DOCX_CONFORMANCE_CLASSES } from "@stll/docx-core/model";
import { SEQUENCE_CHILDREN } from "@stll/docx-core/schema";
import { getXmlSourceRange } from "@stll/docx-core/xml";

import type { HeaderFooterType } from "../types/document";
import { spliceXml, type XmlSplice } from "./selectiveXmlPatch";
import {
  materializeReplayFragment,
  PER_FRAGMENT_DECLARATIONS,
  replayDestinationOf,
} from "./storyBlockReplay";
import { captureSourceProfileXml, captureVerbatimXml } from "./verbatimCapture";
import {
  cloneWithXmlnsDeclarations,
  findChildByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  NAMESPACES,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";
import { appendToXmlRoot } from "./xmlRootInsertion";

export type LetterheadSectionRef = {
  readonly family: "header" | "footer";
  readonly type: HeaderFooterType;
  readonly rId: string;
};

export type ApplyLetterheadSectionOptions = {
  readonly targetDocXml: string;
  readonly targetBody: XmlElement;
  readonly targetSectPr: XmlElement | undefined;
  readonly lhDocXml: string;
  readonly lhSectPr: XmlElement;
  readonly refs: readonly LetterheadSectionRef[];
};

const STRICT_WORDPROCESSINGML_NS =
  "http://purl.oclc.org/ooxml/wordprocessingml/main";
const STRICT_RELATIONSHIPS_NS =
  "http://purl.oclc.org/ooxml/officeDocument/relationships";

export const captureLetterheadFragment = (
  element: XmlElement,
  target: XmlElement,
) => {
  const fragment = cloneWithXmlnsDeclarations(element, {});
  return getNamespaceUri(target) === STRICT_WORDPROCESSINGML_NS
    ? captureSourceProfileXml(fragment, DOCX_CONFORMANCE_CLASSES.STRICT)
    : captureVerbatimXml(fragment);
};

export const letterheadRelationshipNamespace = (target: XmlElement) =>
  getNamespaceUri(target) === STRICT_WORDPROCESSINGML_NS
    ? STRICT_RELATIONSHIPS_NS
    : NAMESPACES.r;

const SECTION_CHILD_ORDINALS: ReadonlyMap<string, number> = new Map(
  SEQUENCE_CHILDREN["section-properties"].map(
    (name, index) => [name, index] as const,
  ),
);

// Attributes require an explicit prefix even under a default namespace.
// A local declaration also handles targets that rebound the usual prefix.
const prefixFor = (
  bindings: ReadonlyMap<string, string>,
  uri: string,
  fallback: string,
) => {
  for (const [prefix, bound] of bindings) {
    if (prefix && bound === uri) return { prefix, declaration: "" };
  }
  return {
    prefix: fallback,
    declaration: ` xmlns:${fallback}="${escapeXmlAttribute(uri)}"`,
  };
};

export const applyLetterheadSection = ({
  targetDocXml,
  targetBody,
  targetSectPr,
  lhDocXml,
  lhSectPr,
  refs,
}: ApplyLetterheadSectionOptions): string | undefined => {
  const container = targetSectPr ?? targetBody;
  const range = getXmlSourceRange(container);
  const namespace = getNamespaceUri(container);
  if (
    !range ||
    !container.name ||
    !namespace ||
    !WORDPROCESSINGML_NAMESPACE_URIS.has(namespace)
  )
    return undefined;
  const destination = replayDestinationOf(container);
  const word = prefixFor(destination.bindings, namespace, "w");
  const rel = prefixFor(
    destination.bindings,
    letterheadRelationshipNamespace(container),
    word.prefix === "r" ? "rel" : "r",
  );
  const pending = new Map<string, string>();
  for (const family of ["header", "footer"] as const) {
    const name = `${family}Reference`;
    const markup = refs
      .filter((ref) => ref.family === family)
      .map(
        ({ type, rId }) =>
          `<${word.prefix}:${name}${word.declaration}${rel.declaration} ${word.prefix}:type="${type}" ${rel.prefix}:id="${escapeXmlAttribute(rId)}"/>`,
      )
      .join("");
    pending.set(name, markup);
  }

  for (const name of ["pgSz", "pgMar", "titlePg"]) {
    const element = findChildByNamespaceUri(
      lhSectPr,
      WORDPROCESSINGML_NAMESPACE_URIS,
      name,
    );
    if (!element) {
      // A template without a first page uses the default header from page one.
      if (name === "titlePg") pending.set(name, "");
      continue;
    }
    if (getNamespaceUri(element) !== namespace) {
      pending.set(name, captureLetterheadFragment(element, container));
      continue;
    }
    const bounds = getXmlSourceRange(element);
    if (!bounds) return undefined;
    const xml = materializeReplayFragment({
      xml: lhDocXml.slice(bounds.start, bounds.end),
      element,
      sourceNamespace: namespace,
      // At most three section elements, copied verbatim from the letterhead
      // package: a foreign attribute there keeps its own declaration, at most
      // three times. No model record takes this path.
      target: { destination, placement: PER_FRAGMENT_DECLARATIONS },
    });
    if (xml === null) return undefined;
    pending.set(name, xml);
  }

  // Read offsets only against the original section. Group everything at an
  // insertion point before splicing so adjacent removals cannot move it.
  const source = targetDocXml.slice(range.start, range.end);
  const edits: XmlSplice[] = [];
  const takeBefore = (limit: number) => {
    let markup = "";
    for (const [name, xml] of pending) {
      const ordinal = SECTION_CHILD_ORDINALS.get(name);
      if (ordinal !== undefined && ordinal < limit) {
        markup += xml;
        pending.delete(name);
      }
    }
    return markup;
  };
  if (targetSectPr) {
    const replaced = new Set(pending.keys());
    for (const child of getChildElements(targetSectPr)) {
      if (!WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(child) ?? ""))
        continue;
      const name = getLocalName(child.name);
      const bounds = getXmlSourceRange(child);
      if (!bounds) return undefined;
      const start = bounds.start - range.start;
      if (replaced.has(name)) {
        edits.push({ start, end: bounds.end - range.start, newXml: "" });
        continue;
      }
      const ordinal = SECTION_CHILD_ORDINALS.get(name);
      if (ordinal === undefined) continue;
      const markup = takeBefore(ordinal);
      if (markup) edits.push({ start, end: start, newXml: markup });
    }
  }
  const patched = spliceXml(source, edits);
  if (patched === null) return undefined;
  const tail = takeBefore(Infinity);
  if (pending.size > 0) return undefined;
  const markup = targetSectPr
    ? tail
    : `<${word.prefix}:sectPr${word.declaration}>${tail}</${word.prefix}:sectPr>`;
  const newXml = markup
    ? appendToXmlRoot(patched, { rootName: container.name, markup })
    : patched;
  return spliceXml(targetDocXml, [{ ...range, newXml }]) ?? undefined;
};
