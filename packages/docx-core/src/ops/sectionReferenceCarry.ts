/**
 * The headers and footers a section keeps when the section breaks before it
 * go.
 *
 * A section names its headers and footers with `w:headerReference`
 * (ECMA-376 §17.10.5) and `w:footerReference` (§17.10.2) in its `w:sectPr`
 * (§17.6.17, §17.6.18). A type (`default`, `first`, `even`) it does not name
 * is the previous section's. Removing a section break removes the `w:sectPr`
 * of the section it ends, and that section's content joins the one after it.
 * A type the later section took from the removed one would then come from the
 * section before both, or from none, so the later section states it: it
 * shows the headers and footers it showed before the edit.
 */
import type {
  DocumentBody,
  FooterReference,
  HeaderReference,
  SectionProperties,
} from "../model/document";
import { structurallyEqual } from "./equality";
import { idKey } from "./ids";
import {
  DOCUMENT_OP_TYPES,
  type SectionEndpoint,
  type SectionPropertiesState,
  type SetSectionEndpointOp,
} from "./types";

type References = {
  headers: readonly HeaderReference[];
  footers: readonly FooterReference[];
};

const NO_REFERENCES: References = { headers: [], footers: [] };

type Endpoint = {
  /** Unset for a section-ending paragraph without an id, which no op names. */
  endpoint: SectionEndpoint | undefined;
  properties: SectionProperties | undefined;
  state: SectionPropertiesState;
};

/** `own`, then each reference of a type `own` does not name. */
const named = <Reference extends HeaderReference | FooterReference>(
  own: readonly Reference[],
  inherited: readonly Reference[],
): Reference[] => [
  ...own,
  ...inherited.filter(
    ({ type }) => !own.some((stated) => stated.type === type),
  ),
];

const referencesOf = (
  properties: SectionProperties | undefined,
  inherited: References,
): References => ({
  headers: named(properties?.headerReferences ?? [], inherited.headers),
  footers: named(properties?.footerReferences ?? [], inherited.footers),
});

/** Every section endpoint of the body, in document order, the final last. */
const endpointsOf = (body: DocumentBody): Endpoint[] => {
  const endpoints: Endpoint[] = [];
  for (const block of body.content) {
    if (block.type !== "paragraph" || block.sectionProperties === undefined)
      continue;
    endpoints.push({
      endpoint:
        block.paraId === undefined
          ? undefined
          : { type: "paragraph", blockId: block.paraId },
      properties: block.sectionProperties,
      state: { type: "present", value: block.sectionProperties },
    });
  }
  const final = body.finalSectionProperties;
  let state: SectionPropertiesState = { type: "omitted" };
  if (final !== undefined) state = { type: "present", value: final };
  else if (Object.hasOwn(body, "finalSectionProperties"))
    state = { type: "undefined" };
  endpoints.push({ endpoint: { type: "final" }, properties: final, state });
  return endpoints;
};

const idOf = ({ endpoint }: Endpoint): string | undefined =>
  endpoint?.type === "paragraph" ? idKey(endpoint.blockId) : undefined;

/**
 * Whether `survivor` is the section `endpoint` was: the same kind and the
 * same properties, on the same paragraph, or on one that ends no later
 * section before the edit (a join can keep the first paragraph's identity
 * with the second's mark).
 */
const sameSection = (
  endpoint: Endpoint,
  survivor: Endpoint,
  laterIds: ReadonlySet<string>,
): boolean => {
  if (endpoint.endpoint?.type !== survivor.endpoint?.type) return false;
  if (!structurallyEqual(endpoint.properties, survivor.properties))
    return false;
  const id = idOf(survivor);
  return id === idOf(endpoint) || id === undefined || !laterIds.has(id);
};

/**
 * The operations that give each section an edit left after removed section
 * breaks the header and footer references it took from them.
 *
 * `after` is `before` with section breaks removed and every other section as
 * it stood; an edit that changed, added or moved a section gets none.
 */
export const sectionReferenceCarry = ({
  before,
  after,
}: {
  before: DocumentBody;
  after: DocumentBody;
}): SetSectionEndpointOp[] => {
  const previous = endpointsOf(before);
  const current = endpointsOf(after);
  if (current.length >= previous.length) return [];
  const ops: SetSectionEndpointOp[] = [];
  let carried = NO_REFERENCES;
  let next = 0;
  for (const [index, endpoint] of previous.entries()) {
    const survivor = current[next];
    const laterIds = new Set(
      previous.slice(index + 1).flatMap((later) => idOf(later) ?? []),
    );
    if (survivor === undefined || !sameSection(endpoint, survivor, laterIds)) {
      carried = referencesOf(endpoint.properties, carried);
      continue;
    }
    next += 1;
    if (carried.headers.length === 0 && carried.footers.length === 0) continue;
    const inherited = referencesOf(survivor.properties, carried);
    carried = NO_REFERENCES;
    const own = survivor.properties;
    if (
      survivor.endpoint === undefined ||
      (inherited.headers.length === (own?.headerReferences?.length ?? 0) &&
        inherited.footers.length === (own?.footerReferences?.length ?? 0))
    )
      continue;
    ops.push({
      type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
      endpoint: survivor.endpoint,
      expected: survivor.state,
      properties: {
        type: "present",
        value: {
          ...own,
          ...(inherited.headers.length > 0 && {
            headerReferences: [...inherited.headers],
          }),
          ...(inherited.footers.length > 0 && {
            footerReferences: [...inherited.footers],
          }),
        },
      },
    });
  }
  // Every section the edit left must be one that stood before it.
  return next === current.length ? ops : [];
};
