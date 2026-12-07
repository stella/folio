import type { LayoutOptions } from "./types";

const FIRST_SPLIT_NEAREST_KEEP_NEXT_COMPATIBILITY_MODE = 15;

/**
 * How a `w:keepNext` group (§17.3.1.15) that does not fit leaves the page.
 * From `compatibilityMode` 15, the member nearest the overflow that may split
 * gives its last lines to the next page; earlier modes move the group whole
 * from its first member.
 */
export const keepNextOverflowForCompatibility = (
  compatibilityMode: number | undefined,
): NonNullable<LayoutOptions["keepNextOverflow"]> =>
  compatibilityMode !== undefined &&
  compatibilityMode >= FIRST_SPLIT_NEAREST_KEEP_NEXT_COMPATIBILITY_MODE
    ? "split-nearest"
    : "move-chain";
