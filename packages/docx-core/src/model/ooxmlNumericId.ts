import { MAX_REVISION_ID } from "./content";

export const MAX_UNSIGNED_ID = 0xffff_ffff;
export const MIN_SIGNED_ID = -0x8000_0000;

export const isValidOoxmlNumericId = (
  value: string | number,
  domain: "signed32" | "unsigned32" = "signed32",
): boolean => {
  const spelling = String(value).trim();
  const numeric = Number(spelling);
  const min = domain === "unsigned32" ? 0 : MIN_SIGNED_ID;
  const max = domain === "unsigned32" ? MAX_UNSIGNED_ID : MAX_REVISION_ID;
  return (
    /^[+-]?\d+$/u.test(spelling) &&
    Number.isInteger(numeric) &&
    numeric >= min &&
    numeric <= max
  );
};
