import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { escapeXmlAttribute } from "@stll/docx-core";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { parseDocx } from "./parser";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { createDocx, createEmptyDocx } from "./rezip";
import {
  getChildElements,
  getLocalName,
  getTextContent,
  parseXmlDocument,
  type XmlElement,
} from "./xmlParser";

const WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const DOCUMENT_PART = "word/document.xml";
const TIMEOUT = propertyTestTimeout(20_000);

const REVISIONS = ["ins", "del", "moveFrom", "moveTo"] as const;
const WRAPPERS = ["sdt", "customXml", "smartTag", "dir", "bdo"] as const;
type Kind =
  | (typeof REVISIONS)[number]
  | (typeof WRAPPERS)[number]
  | "hyperlink"
  | "fldSimple";

const REMOVED_BY = {
  accept: new Set(["del", "moveFrom"]),
  reject: new Set(["ins", "moveTo"]),
} as const satisfies Record<string, ReadonlySet<string>>;

/** One element of a nesting and the values its review history marks carry. */
type Level = {
  kind: Kind;
  split: string | undefined;
  joins: string | undefined;
};

const markOf = (name: string, value: string | undefined): string =>
  value === undefined ? "" : ` folio:${name}="${escapeXmlAttribute(value)}"`;

const openingAndClosing = (kind: Kind, id: number, mark: string) => {
  switch (kind) {
    case "sdt":
      return [
        `<w:sdt${mark}><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>`,
        "</w:sdtContent></w:sdt>",
      ] as const;
    case "customXml":
    case "smartTag":
      return [
        `<w:${kind}${mark} w:uri="urn:example" w:element="e">`,
        `</w:${kind}>`,
      ] as const;
    case "dir":
    case "bdo":
      return [`<w:${kind}${mark} w:val="ltr">`, `</w:${kind}>`] as const;
    case "hyperlink":
      return [
        `<w:hyperlink${mark} w:anchor="target">`,
        "</w:hyperlink>",
      ] as const;
    case "fldSimple":
      return [
        `<w:fldSimple${mark} w:instr=" TITLE ">`,
        "</w:fldSimple>",
      ] as const;
    case "ins":
    case "del":
    case "moveFrom":
    case "moveTo":
      return [
        `<w:${kind}${mark} w:id="${id}" w:author="A" w:date="2026-01-01T00:00:00Z">`,
        `</w:${kind}>`,
      ] as const;
    default: {
      const unsupported: never = kind;
      throw new TypeError(`No markup for ${String(unsupported)}`);
    }
  }
};

/** Each level's element between two runs of the level around it. */
const nested = (levels: readonly Level[]): string => {
  const at = (depth: number, deleted: boolean): string => {
    const name = deleted ? "delText" : "t";
    const run = (side: string) =>
      `<w:r><w:${name}>${side}${depth};</w:${name}></w:r>`;
    const level = levels[depth];
    if (!level) return run("in");
    const [open, close] = openingAndClosing(
      level.kind,
      depth + 1,
      markOf("splitResolutionJoins", level.split) +
        (REVISIONS.some((revision) => revision === level.kind)
          ? markOf("resolutionJoins", level.joins)
          : ""),
    );
    const inner = at(depth + 1, deleted || level.kind === "del");
    return `${run("a")}${open}${inner}${close}${run("b")}`;
  };
  return at(0, false);
};

const fileWith = async (paragraph: string) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    DOCUMENT_PART,
    `<w:document xmlns:w="${WORD}" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"><w:body><w:p><w:r><w:t>Start;</w:t></w:r></w:p><w:p>${paragraph}</w:p><w:p><w:r><w:t>End;</w:t></w:r></w:p></w:body></w:document>`,
  );
  return await zip.generate();
};

const NOTHING: ReadonlySet<string> = new Set();

/** The words of `file`'s body, without what stands in an element of `removed`. */
const wordsOf = async (
  file: ArrayBuffer | Uint8Array,
  removed: ReadonlySet<string> = NOTHING,
): Promise<string> => {
  const xml = await (await ZipArchive.read(file)).entry(DOCUMENT_PART)?.text();
  const root = parseXmlDocument(xml ?? "");
  if (!root) throw new TypeError("The document part did not parse.");
  const words = (element: XmlElement): string => {
    const name = getLocalName(element.name);
    if (removed.has(name)) return "";
    return name === "t" || name === "delText"
      ? getTextContent(element)
      : getChildElements(element).map(words).join("");
  };
  return words(root);
};

const open = async (file: ArrayBuffer | Uint8Array) =>
  await FolioDocxReviewer.fromBuffer(new Uint8Array(file).slice().buffer, {
    author: "Reviewer",
  });

const expectReviewable = async (levels: readonly Level[]) => {
  const file = await fileWith(nested(levels));
  const whole = await wordsOf(file);
  const accepted = await wordsOf(file, REMOVED_BY.accept);
  const rejected = await wordsOf(file, REMOVED_BY.reject);

  const rewritten = await createDocx(
    await parseDocx(new Uint8Array(file).slice().buffer, {
      preloadFonts: false,
    }),
  );
  expect(await wordsOf(rewritten)).toBe(whole);
  await open(rewritten);

  for (const [decision, expected] of [
    ["accept", accepted],
    ["reject", rejected],
  ] as const) {
    const reviewer = await open(file);
    if (decision === "accept") reviewer.acceptAll();
    else reviewer.rejectAll();
    const saved = await reviewer.toBuffer();
    expect(await wordsOf(saved)).toBe(expected);
    // Nothing is left to decide.
    expect(await wordsOf(saved, new Set(REVISIONS))).toBe(expected);
  }

  const reviewer = await open(file);
  const block = reviewer.getContent().at(1);
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        { id: "delete", type: "deleteBlock", blockId: block?.id ?? "" },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  const reopened = await open(await reviewer.toBuffer());
  reopened.rejectAll();
  expect(await wordsOf(await reopened.toBuffer())).toBe(rejected);
};

const plain = (...kinds: Kind[]): Level[] =>
  kinds.map((kind) => ({ kind, split: undefined, joins: undefined }));

const joins = fc.record(
  {
    before: fc.nat(3),
    after: fc.nat(3),
    remove: fc.nat(3),
    deferredRemove: fc.array(
      fc.record({
        depth: fc.nat(2),
        blockers: fc.array(fc.nat(12), { maxLength: 2 }),
      }),
      { maxLength: 2 },
    ),
  },
  { requiredKeys: ["before", "after", "remove"] },
);

/** A mark as folio writes it, one naming what nobody holds, or noise. */
const marked = (value: fc.Arbitrary<unknown>) =>
  fc.oneof(
    { weight: 4, arbitrary: fc.constant(undefined) },
    {
      weight: 6,
      arbitrary: value.map((held) =>
        JSON.stringify({ version: 2, value: held }),
      ),
    },
    { weight: 1, arbitrary: fc.constantFrom("", "{", "null", '{"version":2}') },
  );

const splitPiece = fc.record(
  {
    piece: fc.nat(3),
    pieces: fc.integer({ min: 1, max: 4 }),
    joins: fc.oneof(joins, fc.constant(null)),
  },
  { requiredKeys: ["piece", "pieces"] },
);

/** A nesting with one link at most: folio's own refusals start at two. */
const nesting = fc
  .array(
    fc.record({
      kind: fc.constantFrom<Kind>(...REVISIONS, ...WRAPPERS, "hyperlink"),
      split: marked(splitPiece),
      joins: marked(joins),
    }),
    { minLength: 2, maxLength: 5 },
  )
  .filter(
    (levels) =>
      levels.filter(({ kind }) => kind === "hyperlink").length <= 1 &&
      levels.some(({ kind }) =>
        REVISIONS.some((revision) => revision === kind),
      ),
  );

for (const revision of REVISIONS) {
  test(`${revision} in a control in a link opens and is decided`, async () => {
    await expectReviewable(plain("hyperlink", "sdt", revision));
    await expectReviewable(plain("hyperlink", "sdt", "sdt", revision));
    await expectReviewable(plain("hyperlink", "customXml", revision));
    await expectReviewable(plain(revision, "hyperlink", "sdt", revision));
  });

  test(`a field in ${revision} in a field opens and is decided`, async () => {
    await expectReviewable(plain("fldSimple", revision, "fldSimple"));
  });
}

test("a change in a control in a link, or around a field in a field, shows its text", async () => {
  const link = await open(
    await fileWith(nested(plain("hyperlink", "sdt", "ins"))),
  );
  expect(link.getContent().at(1)?.text).toBe("a0;a1;a2;in3;b2;b1;b0;");
  const field = await open(
    await fileWith(nested(plain("fldSimple", "ins", "fldSimple"))),
  );
  expect(field.getContent().at(1)?.text).toBe("a0;a1;a2;in3;b2;b1;b0;");
});

test(
  "tracked changes at any depth open, save and are decided, whatever their split marks say",
  async () => {
    await assertProperty(
      fc.asyncProperty(nesting, async (levels) => {
        await expectReviewable(levels);
      }),
      {
        numRuns: 60,
        id: "tracked changes at any depth open, save and are decided, whatever their split marks say",
      },
    );
  },
  TIMEOUT,
);
