import { panic } from "better-result";
import { Mark, type Node as PMNode } from "prosemirror-model";
import type { Transaction } from "prosemirror-state";

import { decodeOoxmlSymbolCharacter } from "../utils/ooxmlSymbol";
import {
  expectFieldAttrs,
  expectPreservedXmlAttrs,
  expectSymbolAttrs,
} from "./attrs";
import { PRESERVED_XML_LEVELS, type PreservedXmlLevel } from "./schema/nodes";

export type RunFormattingInlineAtomDisposition =
  | "break-run"
  | "field-run"
  | "not-a-run"
  | "note-marker-run"
  | "page-break-carrier"
  | "preserved-xml-run"
  | "structured-field"
  | "symbol-run"
  | "tab-run"
  | "text-run";

/**
 * How every inline atom maps to a serialized run-formatting carrier.
 *
 * This is intentionally separate from tracked wrapper ownership: drawings and
 * bookmarks can sit inside an insertion/deletion wrapper, but their editor
 * marks do not serialize as run properties. The runtime fixed-point test binds
 * this map to the complete schema atom set.
 */
export const RUN_FORMATTING_INLINE_ATOM_DISPOSITIONS: Readonly<{
  readonly bookmarkBoundary: "not-a-run";
  readonly commentRangeBoundary: "not-a-run";
  readonly commentReference: "not-a-run";
  readonly field: "field-run";
  readonly hardBreak: "break-run";
  readonly image: "not-a-run";
  readonly math: "not-a-run";
  readonly moveRangeBoundary: "not-a-run";
  readonly noteMarker: "note-marker-run";
  readonly pageBreakRun: "page-break-carrier";
  readonly preservedXml: "preserved-xml-run";
  readonly rangeAnchor: "not-a-run";
  readonly renderedPageBreak: "not-a-run";
  readonly shape: "not-a-run";
  readonly structuredField: "structured-field";
  readonly symbol: "symbol-run";
  readonly tab: "tab-run";
  readonly text: "text-run";
  readonly textBoxAnchor: "not-a-run";
}> = Object.freeze({
  bookmarkBoundary: "not-a-run",
  commentRangeBoundary: "not-a-run",
  commentReference: "not-a-run",
  field: "field-run",
  hardBreak: "break-run",
  image: "not-a-run",
  math: "not-a-run",
  moveRangeBoundary: "not-a-run",
  noteMarker: "note-marker-run",
  pageBreakRun: "page-break-carrier",
  preservedXml: "preserved-xml-run",
  rangeAnchor: "not-a-run",
  renderedPageBreak: "not-a-run",
  shape: "not-a-run",
  structuredField: "structured-field",
  symbol: "symbol-run",
  tab: "tab-run",
  text: "text-run",
  textBoxAnchor: "not-a-run",
} as const satisfies Readonly<
  Record<string, RunFormattingInlineAtomDisposition>
>);

const dispositionsByName = new Map<string, RunFormattingInlineAtomDisposition>(
  Object.entries(RUN_FORMATTING_INLINE_ATOM_DISPOSITIONS),
);

/**
 * One preserved capture is a `w:r` child and the other is a `w:p` child, and
 * the map above can only name the node type.
 *
 * Only the run-level capture serializes inside a `w:r`, so only it has a
 * `w:rPr` to carry; the save path already branches on the same level. A
 * paragraph-level capture is the markup Word writes BETWEEN runs — `w:proofErr`
 * above all — and treating it as a carrier makes every consumer of this map
 * wrong in the same way: formatting marks put on it are dropped on save, and a
 * comparison is asked to line up the base's proofing annotations with the
 * revised document's own, which no redline can do.
 */
const PRESERVED_XML_DISPOSITIONS = {
  [PRESERVED_XML_LEVELS.run]: "preserved-xml-run",
  [PRESERVED_XML_LEVELS.inline]: "not-a-run",
} as const satisfies Record<
  PreservedXmlLevel,
  RunFormattingInlineAtomDisposition
>;

const CONTROL_CHARACTER_BY_DISPOSITION = Object.freeze({
  "break-run": "\n",
  "field-run": null,
  "not-a-run": null,
  "note-marker-run": null,
  "page-break-carrier": null,
  "preserved-xml-run": null,
  "structured-field": null,
  "symbol-run": null,
  "tab-run": "\t",
  "text-run": null,
} as const satisfies Record<RunFormattingInlineAtomDisposition, string | null>);

export const runFormattingInlineControlCharacter = (
  node: PMNode,
): string | null => {
  const disposition = runFormattingInlineAtomDisposition(node);
  if (disposition === null) {
    return null;
  }
  return CONTROL_CHARACTER_BY_DISPOSITION[disposition] ?? null;
};

/**
 * Text an inline atom contributes to a flattened, reader-facing projection.
 *
 * A control-character carrier contributes its character; a field contributes its
 * authored result, so a cross-reference reads as the text Word shows instead of
 * vanishing. A field with no result contributes nothing: the placeholder
 * `getFieldVisibleText` paints for the editor is a rendering decision, not
 * document text, and one of its branches is the current date.
 */
export const runFormattingInlineAtomCleanText = (
  node: PMNode,
): string | null => {
  const disposition = runFormattingInlineAtomDisposition(node);
  if (disposition === null) {
    return null;
  }
  return (
    runFormattingInlineAtomResultText(node) ??
    CONTROL_CHARACTER_BY_DISPOSITION[disposition]
  );
};

/**
 * The result a field shows, with the text of what it holds as markup and
 * without the pieces `isOmitted` names.
 */
export const structuredFieldText = (
  field: PMNode,
  isOmitted: (node: PMNode) => boolean = () => false,
): string => {
  let text = "";
  field.descendants((node) => {
    if (isOmitted(node)) return false;
    if (node.isText) text += node.text ?? "";
    else if (node.type.name === "preservedXml")
      text += expectPreservedXmlAttrs(node).text;
    else if (node.isLeaf) text += node.type.spec.leafText?.(node) ?? "";
    return true;
  });
  return text;
};

/**
 * Document text an inline atom contributes, as opposed to a control character:
 * today a field's authored result.
 */
export const runFormattingInlineAtomResultText = (
  node: PMNode,
): string | null => {
  if (node.type.name === "preservedXml") {
    return expectPreservedXmlAttrs(node).text;
  }
  return runFormattingInlineAtomDisposition(node) === "field-run"
    ? (expectFieldAttrs(node).displayText ?? "")
    : null;
};

export const runFormattingInlineControlNodeName = (
  character: string,
): string | null => {
  const entry = Object.entries(RUN_FORMATTING_INLINE_ATOM_DISPOSITIONS).find(
    ([, disposition]) =>
      CONTROL_CHARACTER_BY_DISPOSITION[disposition] === character,
  );
  return entry?.[0] ?? null;
};

export const runFormattingInlineAtomDisposition = (
  node: PMNode,
): RunFormattingInlineAtomDisposition | null => {
  if (!node.isInline || !node.isAtom) {
    return null;
  }

  const disposition = dispositionsByName.get(node.type.name);
  if (!disposition) {
    return panic(
      `Inline atom ${JSON.stringify(node.type.name)} has no run-formatting disposition`,
    );
  }
  return disposition === "preserved-xml-run"
    ? PRESERVED_XML_DISPOSITIONS[expectPreservedXmlAttrs(node).level]
    : disposition;
};

export type RunFormattingCarrierRepresentation = {
  node: PMNode;
  position: number;
  role: "owner" | "serialized-result";
};

export type RunFormattingCarrier = {
  disposition: Exclude<RunFormattingInlineAtomDisposition, "not-a-run">;
  node: PMNode;
  position: number;
  representations: readonly RunFormattingCarrierRepresentation[];
};

export type SelectedRunFormattingCarrierRepresentation =
  RunFormattingCarrierRepresentation & {
    carrierDisposition: RunFormattingCarrier["disposition"];
    from: number;
    to: number;
  };

type ApplyMarksToRunFormattingRepresentationOptions = {
  tr: Transaction;
  representation: RunFormattingCarrierRepresentation & {
    from: number;
    to: number;
  };
  marks: readonly Mark[];
};

/** Apply a mark set without changing a carrier's text or serialized ownership. */
export const applyMarksToRunFormattingRepresentation = ({
  tr,
  representation,
  marks,
}: ApplyMarksToRunFormattingRepresentationOptions): void => {
  const { node, position, from, to } = representation;
  if (Mark.sameSet(node.marks, marks)) {
    return;
  }
  if (!node.isText) {
    tr.setNodeMarkup(position, undefined, node.attrs, marks);
    return;
  }
  for (const current of node.marks) {
    if (!marks.some((candidate) => candidate.eq(current))) {
      tr.removeMark(from, to, current.type);
    }
  }
  for (const next of marks) {
    if (!node.marks.some((candidate) => candidate.eq(next))) {
      tr.addMark(from, to, next);
    }
  }
};

/**
 * Expand one logical carrier into every editor node that materializes its run
 * properties. A structured field is owned by its outer atom, while its result
 * runs are derived representations needed by the package serializer.
 */
export const expandRunFormattingCarrier = (
  node: PMNode,
  position: number,
): RunFormattingCarrier | null => {
  const disposition = runFormattingInlineAtomDisposition(node);
  if (disposition === null || disposition === "not-a-run") {
    return null;
  }
  if (disposition !== "structured-field") {
    return {
      disposition,
      node,
      position,
      representations: [{ node, position, role: "owner" }],
    };
  }

  const representations: RunFormattingCarrierRepresentation[] = [
    { node, position, role: "owner" },
  ];
  node.descendants((child, relativePosition) => {
    const childDisposition = runFormattingInlineAtomDisposition(child);
    if (childDisposition === null) {
      return true;
    }
    if (childDisposition === "structured-field") {
      return panic(
        "A structured field cannot contain another structured field",
      );
    }
    if (childDisposition !== "not-a-run") {
      representations.push({
        node: child,
        position: position + 1 + relativePosition,
        role: "serialized-result",
      });
    }
    return false;
  });
  return { disposition, node, position, representations };
};

type SelectRunFormattingCarrierRepresentationsOptions = {
  doc: PMNode;
  from: number;
  to: number;
};

/**
 * Resolve a document range to the exact editor nodes that serialize run
 * properties. The result is shared by every formatting mutation so preflight,
 * direct edits, and tracked edits cannot disagree about ownership.
 */
export const selectRunFormattingCarrierRepresentations = ({
  doc,
  from,
  to,
}: SelectRunFormattingCarrierRepresentationsOptions): SelectedRunFormattingCarrierRepresentation[] => {
  const selected: SelectedRunFormattingCarrierRepresentation[] = [];
  doc.nodesBetween(from, to, (node, position) => {
    if (!node.isInline) {
      return true;
    }
    const carrier = expandRunFormattingCarrier(node, position);
    if (!carrier) {
      return !node.isAtom;
    }
    if (carrier.disposition === "page-break-carrier") {
      return false;
    }

    for (const representation of carrier.representations) {
      if (
        runFormattingInlineAtomDisposition(representation.node) ===
        "page-break-carrier"
      ) {
        continue;
      }
      const representationFrom = Math.max(from, representation.position);
      const representationTo = Math.min(
        to,
        representation.position + representation.node.nodeSize,
      );
      if (representationFrom >= representationTo) {
        continue;
      }
      if (
        carrier.disposition === "structured-field" &&
        representation.role === "owner" &&
        (representationFrom !== representation.position ||
          representationTo !==
            representation.position + representation.node.nodeSize)
      ) {
        continue;
      }
      selected.push({
        ...representation,
        carrierDisposition: carrier.disposition,
        from: representationFrom,
        to: representationTo,
      });
    }
    return false;
  });
  return selected;
};

/** Deterministic visible text for one logical formatting revision carrier. */
export const runFormattingCarrierReviewText = (
  carrier: RunFormattingCarrier,
): string => {
  switch (carrier.disposition) {
    case "tab-run":
    case "break-run":
      return CONTROL_CHARACTER_BY_DISPOSITION[carrier.disposition];
    case "text-run":
      return carrier.node.text ?? "";
    case "page-break-carrier":
    case "note-marker-run":
      return "";
    case "symbol-run": {
      const { char } = expectSymbolAttrs(carrier.node);
      return decodeOoxmlSymbolCharacter(char) ?? "\uFFFD";
    }
    // Opaque markup reviews as the text it puts on the line and nothing else:
    // a reviewer reads a `w:ruby` base, not the annotation above it.
    case "preserved-xml-run":
      return expectPreservedXmlAttrs(carrier.node).text;
    case "field-run":
    case "structured-field":
      return (
        expectFieldAttrs(carrier.node).displayText ?? carrier.node.textContent
      );
  }
};
