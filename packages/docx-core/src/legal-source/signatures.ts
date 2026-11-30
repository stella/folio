import type { LegalSignatory, LegalSignatureParty } from "./types";

// An underscore sequence reads as the conventional signature rule and stays
// inside a half-page column without wrapping at body font size.
const SIGNATURE_RULE = "_".repeat(28);

/**
 * Comparable form of a legal name or heading: compatibility-normalised,
 * case-folded, with punctuation and spacing collapsed, so `Alpha s.r.o.`,
 * `ALPHA s. r. o.` and `Alpha  s.r.o` compare equal.
 */
export const comparableLegalText = (value: string): string =>
  value
    .normalize("NFKC")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, " ")
    .trim();

/**
 * The identity of a signing party. Two entries with the same key are one
 * party: they share one signature column. A name of punctuation alone keeps
 * its literal text so it does not collide with every other such name.
 */
export const signaturePartyKey = (name: string): string => {
  const comparable = comparableLegalText(name);
  return comparable.length > 0 ? comparable : name.trim();
};

/**
 * Whether `signatories` already lists one equal to `candidate`. Only an exact
 * repeat is one: a spelling variant may be another person, and dropping it
 * would lose a signing line.
 */
export const hasEqualSignatory = (
  signatories: readonly LegalSignatory[],
  candidate: LegalSignatory,
): boolean =>
  signatories.some(
    ({ name, title }) => name === candidate.name && title === candidate.title,
  );

type SignatureStyle = {
  readonly party: "SignatureParty";
  readonly spacer: "SignatureSpacer";
  readonly rule: "SignatureRule";
  readonly field: "SignatureField";
};

export const SIGNATURE_STYLE: SignatureStyle = {
  party: "SignatureParty",
  spacer: "SignatureSpacer",
  rule: "SignatureRule",
  field: "SignatureField",
};

type SignatureStyleId = SignatureStyle[keyof SignatureStyle];

/** One paragraph of a signature column, in reading order. */
export type SignatureCellLine = {
  text: string;
  styleId: SignatureStyleId;
  emphasis: "bold" | "italic" | "none";
};

const SPACER: SignatureCellLine = {
  text: "",
  styleId: SIGNATURE_STYLE.spacer,
  emphasis: "none",
};

/**
 * The paragraphs of one party's signature column: the party name in bold
 * once, then per signatory a signing space, the rule, the name and the
 * title in italics. A party without signatories gets one blank signing
 * line. The legal-source compiler and the editor's signature-table
 * operation both render from this, so the two cannot drift apart.
 */
export const signatureCellLines = (
  party: LegalSignatureParty,
): SignatureCellLine[] => {
  const lines: SignatureCellLine[] = [
    { text: party.name, styleId: SIGNATURE_STYLE.party, emphasis: "bold" },
  ];
  const signatories: readonly LegalSignatory[] =
    party.signatories.length > 0 ? party.signatories : [{}];
  for (const { name, title } of signatories) {
    lines.push(SPACER, SPACER, {
      text: SIGNATURE_RULE,
      styleId: SIGNATURE_STYLE.rule,
      emphasis: "none",
    });
    if (name) {
      lines.push({
        text: name,
        styleId: SIGNATURE_STYLE.field,
        emphasis: "none",
      });
    }
    if (title) {
      lines.push({
        text: title,
        styleId: SIGNATURE_STYLE.field,
        emphasis: "italic",
      });
    }
  }
  return lines;
};
