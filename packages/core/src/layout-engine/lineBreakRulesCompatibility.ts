import type { DocumentSettings } from "../types/document";
import type { ParagraphAttrs } from "./types";

/**
 * First `compatibilityMode` in which spaces touching a no-break space offer
 * no line break (see `measure/noBreakSpaceJoins.ts`). A document that
 * declares no `compatSetting` is read with the oldest semantics.
 */
const FIRST_NO_BREAK_SPACE_JOIN_COMPATIBILITY_MODE = 14;
/** First `compatibilityMode` in which a dash before one offers none either. */
const FIRST_DASH_JOIN_COMPATIBILITY_MODE = 15;

/** The document's line-breaking rules: its custom line-edge lists and the
 *  line-breaking behaviour its compatibility mode selects. */
export const resolveLineBreakRules = (
  settings:
    Pick<DocumentSettings, "compatibilityMode" | "lineBreakRules"> | undefined,
): ParagraphAttrs["lineBreakRules"] | undefined => {
  const rules = settings?.lineBreakRules;
  const mode = settings?.compatibilityMode;
  if (
    mode === undefined ||
    mode < FIRST_NO_BREAK_SPACE_JOIN_COMPATIBILITY_MODE
  ) {
    return rules;
  }
  return {
    ...rules,
    noBreakSpaceJoins:
      mode < FIRST_DASH_JOIN_COMPATIBILITY_MODE ? "spaces" : "spacesAndDashes",
  };
};
