import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { escapeXmlAttribute } from "@stll/docx-core";
import { paragraphLength } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { parseParagraph } from "./paragraphParser";
import { parseDocx } from "./parser";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { createDocx, createEmptyDocx } from "./rezip";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import {
  getChildElements,
  getLocalName,
  getTextContent,
  parseXmlDocument,
  type XmlElement,
} from "./xmlParser";

const WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const DOCUMENT_PART = "word/document.xml";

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
const EVERYWHERE = undefined;

/**
 * The words of `file`'s body, without what stands in an element of `removed`,
 * and only those in an element of `within` where one is named.
 */
const wordsOf = async (
  file: ArrayBuffer | Uint8Array,
  removed: ReadonlySet<string> = NOTHING,
  within: Kind | undefined = EVERYWHERE,
): Promise<string> => {
  const xml = await (await ZipArchive.read(file)).entry(DOCUMENT_PART)?.text();
  const root = parseXmlDocument(xml ?? "");
  if (!root) throw new TypeError("The document part did not parse.");
  const words = (element: XmlElement, isWithin: boolean): string => {
    const name = getLocalName(element.name);
    if (removed.has(name)) return "";
    if (name === "t" || name === "delText")
      return isWithin ? getTextContent(element) : "";
    return getChildElements(element)
      .map((child) => words(child, isWithin || name === within))
      .join("");
  };
  return words(root, within === EVERYWHERE);
};

const open = async (file: ArrayBuffer | Uint8Array) =>
  await FolioDocxReviewer.fromBuffer(new Uint8Array(file).slice().buffer, {
    author: "Reviewer",
  });

/** With marks at odds the deletion may be refused, which leaves the file as it was. */
const isMarked = ({ split, joins: held }: Level) =>
  split !== undefined || held !== undefined;

const expectReviewable = async (
  levels: readonly Level[],
  mayBeRefused = levels.some(isMarked),
) => {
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
  // The link and each kind of change still hold the words they held.
  for (const kind of ["hyperlink", ...REVISIONS] as const)
    expect(await wordsOf(rewritten, NOTHING, kind)).toBe(
      await wordsOf(file, NOTHING, kind),
    );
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
  const { skipped } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [
        { id: "delete", type: "deleteBlock", blockId: block?.id ?? "" },
      ],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(mayBeRefused ? [] : skipped).toEqual([]);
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

const isRevision = ({ kind }: Level) =>
  REVISIONS.some((revision) => revision === kind);

/**
 * Whether a link keeps a change as markup: one in a wrapper in the link, unless
 * a control in the link holds a change, which takes the link's content apart.
 */
const isKeptInLink = (levels: readonly Level[]): boolean => {
  const link = levels.findIndex(({ kind }) => kind === "hyperlink");
  if (link === -1) return false;
  const held = levels.slice(link + 1);
  const holdsChange = (container: (level: Level) => boolean) => {
    const at = held.findIndex(container);
    return at !== -1 && held.slice(at + 1).some(isRevision);
  };
  return (
    holdsChange((level) => level.kind !== "sdt" && !isRevision(level)) &&
    !holdsChange(({ kind }) => kind === "sdt")
  );
};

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
      levels.some(isRevision) &&
      !isKeptInLink(levels),
  );

for (const revision of REVISIONS) {
  test(`${revision} in a control in a link opens and is decided`, async () => {
    await expectReviewable(plain("hyperlink", "sdt", revision));
    await expectReviewable(plain("hyperlink", "sdt", "sdt", revision));
    await expectReviewable(plain("hyperlink", "customXml", "sdt", revision));
    await expectReviewable(plain(revision, "hyperlink", "sdt", revision));
  });

  test(`a field in ${revision} in a field opens and is decided`, async () => {
    await expectReviewable(plain("fldSimple", revision, "fldSimple"));
    await expectReviewable(plain("fldSimple", "dir", revision, "fldSimple"));
  });
}

test("a change in a link in a wrapper in a control outlives a tracked deletion around it", async () => {
  const whole = '{"version":2,"value":{"before":0,"after":0,"remove":0}}';
  const single = '{"version":2,"value":{"piece":0,"pieces":1}}';
  await expectReviewable(
    [
      { kind: "sdt", split: undefined, joins: whole },
      { kind: "dir", split: single, joins: whole },
      { kind: "hyperlink", split: undefined, joins: whole },
      { kind: "ins", split: single, joins: whole },
    ],
    false,
  );
  for (const wrapper of ["dir", "bdo", "smartTag", "customXml"] as const) {
    await expectReviewable(plain("sdt", wrapper, "hyperlink", "ins"));
    await expectReviewable(plain("sdt", wrapper, "ins", "hyperlink"));
  }
});

test("a change in a control in a link, or around a field in a field, shows its text", async () => {
  const link = await open(
    await fileWith(nested(plain("hyperlink", "sdt", "ins"))),
  );
  expect(link.getContent().at(1)?.text).toBe("a0;a1;a2;in3;b2;b1;b0;");
  const field = await open(
    await fileWith(nested(plain("fldSimple", "ins", "fldSimple"))),
  );
  expect(field.getContent().at(1)?.text).toBe("a0;a1;a2;in3;b2;b1;b0;");
  for (const reviewer of [link, field])
    expect(
      reviewer
        .getChanges()
        .map(({ text }) => text)
        .join(""),
    ).toContain("in3;");
});

test("a paragraph keeps the positions open rooms count in it", async () => {
  const widthOf = async (paragraph: string) => {
    const { package: pack } = await parseDocx(
      new Uint8Array(await fileWith(paragraph)).slice().buffer,
      { preloadFonts: false },
    );
    const block = pack.document.content.at(1);
    if (block?.type !== "paragraph") throw new TypeError("No paragraph.");
    return paragraphLength(block);
  };
  const run = "<w:r><w:t>four</w:t></w:r>";
  const around = (content: string) =>
    `<w:hyperlink w:anchor="target">${run}${content}${run}</w:hyperlink>${run}`;
  for (const revision of REVISIONS) {
    const change = openingAndClosing(revision, 1, "").join(run);
    // A change in a wrapper in a link takes no width.
    for (const wrapper of ["customXml", "smartTag", "dir", "bdo"] as const)
      expect(
        await widthOf(around(openingAndClosing(wrapper, 2, "").join(change))),
      ).toBe(12);
    // A field takes one, whatever it holds.
    const field = openingAndClosing("fldSimple", 3, "");
    expect(await widthOf(`${field.join(field.join(change))}${run}`)).toBe(5);
    expect(
      await widthOf(
        `${field.join(openingAndClosing(revision, 4, "").join(field.join(run)))}${run}`,
      ),
    ).toBe(5);
  }
  // A control in a link takes one where it holds any text, an annotation too.
  const ruby =
    "<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>ann</w:t></w:r></w:rt><w:rubyBase><w:r/></w:rubyBase></w:ruby></w:r>";
  for (const content of [run, ruby])
    expect(
      await widthOf(around(openingAndClosing("sdt", 5, "").join(content))),
    ).toBe(13);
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
  propertyTestTimeout(20_000),
);

/** Joins naming a record no story holds. */
const STRAY_JOINS = JSON.stringify({
  version: 2,
  value: {
    before: 0,
    after: 0,
    remove: 0,
    deferredRemove: [{ depth: 0, blockers: [99] }],
  },
});

test("joins naming a missing record do not keep a change in a text box from being decided", async () => {
  const inserted = `<w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"${markOf("resolutionJoins", STRAY_JOINS)}><w:r><w:t>boxed</w:t></w:r></w:ins>`;
  // The box and the paragraph it is drawn in carry no paragraph id.
  const file = await fileWith(
    `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="box" style="width:90pt;height:40pt"><v:textbox><w:txbxContent><w:p>${inserted}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>`,
  );
  const reviewer = await open(file);
  reviewer.rejectAll();
  expect(await wordsOf(await reviewer.toBuffer())).toBe("Start;End;");
});

test("a nested field elsewhere in the paragraph leaves valid split marks alone", () => {
  const read = (xml: string) => {
    const root = parseXmlDocument(
      `<w:p xmlns:w="${WORD}" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}">${xml}</w:p>`,
    );
    if (!root) throw new TypeError("The paragraph did not parse.");
    return parseParagraph(root, null, null, null);
  };
  const field =
    '<w:fldSimple w:instr=" TITLE "><w:fldSimple w:instr=" TITLE "><w:r><w:t>f</w:t></w:r></w:fldSimple></w:fldSimple>';
  const change = read(
    '<w:ins w:id="1" w:author="A"><w:r><w:t>a</w:t></w:r><w:hyperlink w:anchor="target"><w:r><w:t>b</w:t></w:r></w:hyperlink><w:r><w:t>c</w:t></w:r></w:ins>',
  );
  const written = serializeParagraph(change)
    .replace(/^<w:p[^>]*>/u, "")
    .replace(/<\/w:p>$/u, "");
  expect(written).toContain("splitResolutionJoins");
  expect(
    read(written + field).content.filter(({ type }) => type === "insertion"),
  ).toEqual(read(written).content);
});

test("a field kept as markup shows a ruby's base text, not its annotation", async () => {
  const ruby =
    "<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>ann</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>base</w:t></w:r></w:rubyBase></w:ruby></w:r>";
  const field = openingAndClosing("fldSimple", 1, "");
  const change = openingAndClosing("ins", 2, "");
  for (const held of [field.join(ruby), change.join(field.join(ruby))]) {
    const reviewer = await open(await fileWith(field.join(held)));
    expect(reviewer.getContent().at(1)?.text).toBe("base");
  }
});
