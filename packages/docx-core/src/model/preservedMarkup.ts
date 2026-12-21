/**
 * The ordered verbatim sink: where a container's unmodelled markup goes.
 *
 * A parser that walks a container's children, models the ones it recognises
 * and lets the rest fall off the end of a `switch` loses them silently, and
 * verbatim replay hides the loss until somebody edits the document. The sink
 * is the other branch of that `switch`. It keeps the markup as bytes together
 * with **where it was**, so the serializer puts it back between the same
 * modelled siblings rather than at the end of the container, which is what the
 * schema's ordered content models require.
 *
 * The position is recorded as an ordinal, not a pointer: `index` is how many
 * modelled children the container had read when the markup arrived. That
 * survives the model being edited — inserting a paragraph shifts what comes
 * after it, which is what a reader would expect — and it needs no identity on
 * the modelled children. A property set counts differently, and
 * `containerChildren.ts` says why.
 *
 * One field, `preserved`, carries both halves for every container that has a
 * sink, so a reader never has to know which of two names a given container
 * used.
 */

import type { WritableRecord } from "./deepReadonly";

/** Markup the container's model does not hold, and where it sat. */
export type PreservedChild = WritableRecord & {
  /**
   * Where the markup goes back. `0` puts it before the first modelled child;
   * the container's modelled count puts it after the last. In a property set
   * it is the schema ordinal, and the two halves merge by it.
   */
  index: number;
  /** Replayable markup for one child, as `captureVerbatimXml` wrote it. */
  xml: string;
};

/**
 * A container's unmodelled markup. Absent means the parser read every child
 * the source carried, which is the state a fully modelled container is in; an
 * empty record is never written.
 */
export type PreservedMarkup = WritableRecord & {
  /** Ordered by `index`, then by source order within an index. */
  children?: PreservedChild[];
};

/**
 * One attribute an element carried that its parser has no field for.
 *
 * The remainder is a sibling of the child sink, not a member of it: an
 * attribute has no position among children to keep, so it rides the element's
 * own model record — `Paragraph.preservedAttributes` and its siblings — and
 * the serializer writes it back into the same start tag.
 *
 * The name is resolved, never the source's spelling. folio reads an attribute
 * by namespace URI plus local name, so a remainder that kept `"w:rsidR"`
 * textually would keep a second copy of the `w:rsidR` a source spelled
 * `altw:rsidR` under a second binding of the same URI. `namespace` is absent
 * for an unprefixed attribute, which has none; a namespace declaration is not
 * an attribute of the element in this sense and is never in the remainder,
 * because the rebuilt part binds its own prefixes.
 */
export type PreservedAttribute = WritableRecord & {
  /** Resolved namespace URI, absent for an unprefixed attribute. */
  namespace?: string;
  /** Local name, without the prefix the source happened to bind. */
  name: string;
  value: string;
  /**
   * Set only for a namespace the canonical table cannot spell. A save binds
   * that URI once on the rebuilt part's root, under `preferredPrefix` when the
   * part leaves it free and a numbered variant otherwise, and lists it in
   * `mc:Ignorable` when the source let a consumer ignore it.
   */
  foreignNamespace?: ForeignNamespace;
};

/** How a source bound an attribute namespace the canonical table cannot spell. */
export type ForeignNamespace = WritableRecord & {
  /** The prefix the source spelled, kept only as a preference. */
  preferredPrefix: string;
  compatibility: "ignorable" | "required";
};

/** Locate captured markup among the children still present. */
export const preservedChildGap = (
  child: Pick<PreservedChild, "index">,
  childCount: number,
): number => Math.min(Math.max(child.index, 0), childCount);
