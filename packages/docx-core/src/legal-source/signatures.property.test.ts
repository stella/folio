/**
 * The `@signatures` contract: one column per party, however the source
 * spells it.
 *
 * Generated bodies name parties from a small pool, in case and spacing
 * variants and in any order, so the same party recurs, adjacent or not. The
 * oracle groups entries by pool identity (not by the parser's own key) and
 * states what must come out:
 *
 *   1. Every distinct party appears exactly once, in order of first
 *      appearance, under its first spelling.
 *   2. Its signatories keep source order across every entry; only exact
 *      repeats are dropped, and nothing else is.
 *   3. Parse, compile to DOCX and read the package back: the signature table
 *      holds one cell per party carrying the same parties and signatories.
 *   4. Each merge is reported once as a `signature-party-merged` fix.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { readXml } from "../xml/streamingXmlParser";
import type { XmlElement } from "../xml/xmlElement";
import { ZipArchive } from "../zip/archive";
import { compileLegalSourceToDocx, parseLegalSource } from "./index";
import type { LegalSignatory, LegalSignatureParty } from "./types";

setDefaultTimeout(propertyTestTimeout(60_000));

const MERGED = "signature-party-merged";

/** Each party's spellings: one party, so they must share one column. */
const PARTY_SPELLINGS = [
  ["Party A", "party a", "PARTY  A", " Party A "],
  ["Party B s.r.o.", "Party B s. r. o.", "PARTY B S.R.O."],
  ["Party C", "party c"],
  ["Party D"],
  ["Party E"],
] as const;

// Spelling variants are distinct signatories: only an exact repeat is dropped.
const SIGNATORY_NAMES = [
  "Signer One",
  "signer one",
  "Signer-One",
  "Signer Two",
  "Signer Three",
] as const;
const SIGNATORY_TITLES = [
  "Director",
  "director",
  "Attorney",
  "Board Member",
] as const;

const PARTY_KEYS = ["Party", "party", "Strana", "Partei", "parte"] as const;
const NAME_KEYS = ["By", "by", "Name", "podepisuje", "Signataire", "nombre"];
const TITLE_KEYS = ["Title", "funkce", "Cargo", "stanowisko"] as const;

type Entry = {
  party: number;
  spelling: string;
  /** `null` writes the bare name line; otherwise the key it is written under. */
  partyKey: string | null;
  signatories: LegalSignatory[];
  nameKeys: string[];
  titleKeys: string[];
};

const signatoryArb: fc.Arbitrary<LegalSignatory> = fc.oneof(
  fc.record({ name: fc.constantFrom(...SIGNATORY_NAMES) }),
  fc.record({
    name: fc.constantFrom(...SIGNATORY_NAMES),
    title: fc.constantFrom(...SIGNATORY_TITLES),
  }),
  fc.record({ title: fc.constantFrom(...SIGNATORY_TITLES) }),
);

/**
 * The source writes a signatory's name, then its title. A name line opens a
 * signatory only after one with a name, a title line only after one with a
 * title; anything else would fill the previous signatory, so the syntax
 * cannot state it and it is not generated.
 */
const isWritable = (signatories: LegalSignatory[]): boolean =>
  signatories.every((signatory, index) => {
    const previous = signatories[index - 1];
    if (previous === undefined) return true;
    return signatory.name === undefined
      ? previous.title !== undefined
      : previous.name !== undefined;
  });

const SPELLINGS = PARTY_SPELLINGS.flatMap((spellings, party) =>
  spellings.map((spelling) => ({ party, spelling })),
);

const entryArb: fc.Arbitrary<Entry> = fc
  .record({
    who: fc.constantFrom(...SPELLINGS),
    partyKey: fc.option(fc.constantFrom(...PARTY_KEYS), { nil: null }),
    signatories: fc.array(signatoryArb, { maxLength: 3 }).filter(isWritable),
    nameKeys: fc.array(fc.constantFrom(...NAME_KEYS), {
      minLength: 3,
      maxLength: 3,
    }),
    titleKeys: fc.array(fc.constantFrom(...TITLE_KEYS), {
      minLength: 3,
      maxLength: 3,
    }),
  })
  .map(
    ({
      who: { party, spelling },
      partyKey,
      signatories,
      nameKeys,
      titleKeys,
    }) => ({
      party,
      spelling,
      partyKey,
      signatories,
      nameKeys,
      titleKeys,
    }),
  );

const sourceOf = (entries: Entry[]): string =>
  [
    '@doc title="Signing"',
    "@signatures",
    ...entries.flatMap((entry) => [
      entry.partyKey === null
        ? entry.spelling
        : `${entry.partyKey}: ${entry.spelling}`,
      ...entry.signatories.flatMap((signatory, index) => [
        ...(signatory.name === undefined
          ? []
          : [`${entry.nameKeys[index]}: ${signatory.name}`]),
        ...(signatory.title === undefined
          ? []
          : [`${entry.titleKeys[index]}: ${signatory.title}`]),
      ]),
    ]),
  ].join("\n");

const sameSignatory = (a: LegalSignatory, b: LegalSignatory): boolean =>
  a.name === b.name && a.title === b.title;

/** What the block must mean: one party per pool identity, first spelling. */
const expectedParties = (entries: Entry[]): LegalSignatureParty[] => {
  const byParty = new Map<number, LegalSignatureParty>();
  for (const entry of entries) {
    let party = byParty.get(entry.party);
    if (!party) {
      party = { name: entry.spelling.trim(), signatories: [] };
      byParty.set(entry.party, party);
    }
    for (const signatory of entry.signatories) {
      if (!party.signatories.some((kept) => sameSignatory(kept, signatory))) {
        party.signatories.push(signatory);
      }
    }
  }
  return [...byParty.values()];
};

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const isW = (element: XmlElement, localName: string): boolean =>
  element.namespaceUri === W && element.name?.split(":").at(-1) === localName;

const childrenOf = (element: XmlElement, localName: string): XmlElement[] =>
  (element.elements ?? []).filter((child) => isW(child, localName));

const descendantsOf = (
  element: XmlElement,
  localName: string,
  found: XmlElement[] = [],
): XmlElement[] => {
  for (const child of element.elements ?? []) {
    if (isW(child, localName)) found.push(child);
    descendantsOf(child, localName, found);
  }
  return found;
};

const textOf = (paragraph: XmlElement): string =>
  descendantsOf(paragraph, "t")
    .flatMap((t) => t.elements ?? [])
    .map((node) => String(node.text ?? ""))
    .join("");

const styleOf = (paragraph: XmlElement): string | undefined => {
  const style = childrenOf(paragraph, "pPr")
    .flatMap((pPr) => childrenOf(pPr, "pStyle"))
    .at(0);
  const value = style?.attributes?.["w:val"];
  return value === undefined ? undefined : String(value);
};

const isItalic = (paragraph: XmlElement): boolean =>
  descendantsOf(paragraph, "rPr").some(
    (rPr) => childrenOf(rPr, "i").length > 0,
  );

/** Read the signature table back out of the package, one party per cell. */
const readSignatureTable = async (
  buffer: Uint8Array,
): Promise<LegalSignatureParty[]> => {
  const zip = await ZipArchive.read(buffer);
  const xml = await zip.entry("word/document.xml")?.text();
  if (xml === undefined) {
    throw new Error("the package has no word/document.xml");
  }
  const read = readXml(xml, { conformance: "well-formed" });
  if (read.status === "rejected") {
    throw new Error(`folio's reader refused document.xml: ${read.reason}`);
  }
  const table = descendantsOf(read.value, "tbl").at(-1);
  if (!table) {
    throw new Error("the document has no signature table");
  }
  const rows = childrenOf(table, "tr");
  expect(rows).toHaveLength(1);
  const row = rows.at(0);
  if (!row) {
    throw new Error("the signature table has no row");
  }
  return childrenOf(row, "tc").map((cell) => {
    const party: LegalSignatureParty = { name: "", signatories: [] };
    for (const paragraph of childrenOf(cell, "p")) {
      const text = textOf(paragraph);
      const current = party.signatories.at(-1);
      switch (styleOf(paragraph)) {
        case "SignatureParty":
          party.name = text;
          break;
        case "SignatureRule":
          party.signatories.push({});
          break;
        case "SignatureField":
          if (current && isItalic(paragraph)) current.title = text;
          else if (current) current.name = text;
          break;
        default:
          break;
      }
    }
    return party;
  });
};

/** A party with no signatories renders, and so reads back as, one blank line. */
const asRendered = (parties: LegalSignatureParty[]): LegalSignatureParty[] =>
  parties.map(({ name, signatories }) => ({
    name,
    signatories: signatories.length > 0 ? signatories : [{}],
  }));

describe("@signatures parties", () => {
  test("two by: lines under one party are two signatories of one column", async () => {
    const source = [
      '@doc title="Signing"',
      "@signatures",
      "Party: Party A",
      "By: Signer One",
      "Title: Board Member",
      "By: Signer Two",
      "Title: Board Member",
      "Party: Party B",
    ].join("\n");
    const { draft, fixes } = parseLegalSource(source);
    expect(draft.blocks.at(-1)).toEqual({
      type: "signatures",
      parties: [
        {
          name: "Party A",
          signatories: [
            { name: "Signer One", title: "Board Member" },
            { name: "Signer Two", title: "Board Member" },
          ],
        },
        { name: "Party B", signatories: [] },
      ],
    });
    expect(fixes.map((fix) => fix.code)).not.toContain(MERGED);

    const compiled = await compileLegalSourceToDocx(source);
    if (compiled.status !== "ok") {
      throw new Error(JSON.stringify(compiled.errors));
    }
    expect(await readSignatureTable(compiled.buffer)).toEqual([
      {
        name: "Party A",
        signatories: [
          { name: "Signer One", title: "Board Member" },
          { name: "Signer Two", title: "Board Member" },
        ],
      },
      { name: "Party B", signatories: [{}] },
    ]);
  });

  test("a party repeated with other signatories merges into its first column", () => {
    const { draft, fixes } = parseLegalSource(
      [
        '@doc title="Signing"',
        "@signatures",
        "Party: Party A",
        "By: Signer One",
        "Party: Party B",
        "By: Signer Three",
        "Party: PARTY  A",
        "By: Signer Two",
        "Title: Attorney",
        "Party: Party A",
        "By: Signer One",
      ].join("\n"),
    );
    expect(draft.blocks.at(-1)).toEqual({
      type: "signatures",
      parties: [
        {
          name: "Party A",
          signatories: [
            { name: "Signer One" },
            { name: "Signer Two", title: "Attorney" },
          ],
        },
        { name: "Party B", signatories: [{ name: "Signer Three" }] },
      ],
    });
    expect(fixes.filter((fix) => fix.code === MERGED)).toHaveLength(2);
  });

  test("a title: line opens a signatory once the current one has a title", () => {
    const { draft } = parseLegalSource(
      [
        '@doc title="Signing"',
        "@signatures",
        "Party: Party A",
        "Title: Director",
        "By: Signer One",
        "Title: Attorney",
        "By: Signer Two",
      ].join("\n"),
    );
    expect(draft.blocks.at(-1)).toEqual({
      type: "signatures",
      parties: [
        {
          name: "Party A",
          signatories: [
            { name: "Signer One", title: "Director" },
            { name: "Signer Two", title: "Attorney" },
          ],
        },
      ],
    });
  });

  test("parse, compile and read back keep one column per party", async () => {
    await fc.assert(
      fc.asyncProperty(
        fc.array(entryArb, { minLength: 1, maxLength: 8 }),
        async (entries) => {
          const source = sourceOf(entries);
          const expected = expectedParties(entries);

          const { draft, fixes } = parseLegalSource(source);
          const block = draft.blocks.at(-1);
          expect(block).toEqual({ type: "signatures", parties: expected });
          expect(fixes.filter((fix) => fix.code === MERGED)).toHaveLength(
            entries.length - expected.length,
          );

          const compiled = await compileLegalSourceToDocx(source);
          if (compiled.status !== "ok") {
            throw new Error(JSON.stringify(compiled.errors));
          }
          expect(await readSignatureTable(compiled.buffer)).toEqual(
            asRendered(expected),
          );
        },
      ),
      propertyConfig({ numRuns: 100 }),
    );
  });
});
