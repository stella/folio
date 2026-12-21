import { sessionRefusalGround } from "../prosemirror/documentEdit";
import type { CanonicalGap } from "../types/canonicalCapabilities";
import { CANONICAL_CAPABILITIES } from "../types/canonicalCapabilityRegistry";
import {
  DOCUMENT_EDIT_KIND,
  type DocumentEditKind,
} from "../types/documentEditKind";

type IntendedEditRefusal = {
  edit: DocumentEditKind;
  gap: CanonicalGap;
  reason: string;
};

/**
 * The edits a session refuses on purpose: those the gate refuses under a gap,
 * each with the gap's documented reason. An edit made through its owner that
 * a session refuses for any other reason is a defect.
 */
export const INTENDED_EDIT_REFUSALS: readonly IntendedEditRefusal[] =
  Object.values(DOCUMENT_EDIT_KIND).flatMap((edit) => {
    const { gap } = sessionRefusalGround(edit);
    if (gap === undefined) return [];
    return [{ edit, gap, reason: CANONICAL_CAPABILITIES[gap].summary }];
  });
