/**
 * Text inserted beside a paragraph reads on in the type that paragraph sets
 * its words in, though its style states another. The paragraph's words are
 * the text a reader sees in it: what a pending deletion or move takes away,
 * at any depth, what a field holds, hidden text, and the prompt a content
 * control shows in place of content, inline or around the paragraph's
 * block, are not among them. Plain and Markdown text alike take it beneath
 * their own emphasis.
 *
 * Every case runs in both modes: the tracked insertion, accepted, is the
 * direct one accepted, and rejected, is the document rejected before it.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  reopened,
  reviewerPresentation,
} from "../__tests__/operationBatchDocuments";
import type { FolioDocumentOperation } from "../document-operations";
import {
  BLOCK_TREE_DESCENT,
  visitBlockTreeRecords,
  visitParagraphRuns,
} from "../docx/paragraphTraversal";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import type {
  BlockContent,
  ComplexField,
  InlineWrapper,
  Paragraph,
  ParagraphContent,
  Run,
  SdtProperties,
  TableCell,
  TextFormatting,
  TrackedRunContent,
} from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";

const TYPE: fc.Arbitrary<TextFormatting> = fc.record(
  {
    fontFamily: fc.constantFrom(
      { ascii: "Arial", hAnsi: "Arial" },
      { ascii: "Georgia", hAnsi: "Georgia", cs: "Georgia" },
    ),
    fontSize: fc.constantFrom(18, 23),
    fontSizeCs: fc.constantFrom(18, 27),
    color: fc.constantFrom({ rgb: "1F3864" }, { rgb: "C00000" }),
    language: fc.constantFrom({ val: "cs-CZ" }, { val: "pl-PL" }),
  },
  { requiredKeys: [] },
);

/** A type no word is set in: text in it that counted as a word would show. */
const UNSEEN: TextFormatting = {
  fontFamily: { ascii: "Courier New", hAnsi: "Courier New" },
  fontSize: 40,
  fontSizeCs: 40,
  color: { rgb: "0563C1" },
  language: { val: "de-DE" },
};

const LENT = [
  "fontFamily",
  "fontSize",
  "fontSizeCs",
  "color",
  "language",
] as const satisfies readonly (keyof TextFormatting)[];

const typeOf = (formatting: TextFormatting = {}) =>
  Object.fromEntries(LENT.map((property) => [property, formatting[property]]));

/** What every one of `types` states alike. */
const sharedType = (types: readonly TextFormatting[]) => {
  const [first, ...rest] = types;
  const shared: TextFormatting = {};
  for (const property of LENT) {
    const value = first?.[property];
    if (
      value !== undefined &&
      rest.every(
        (type) => canonicalJson(type[property]) === canonicalJson(value),
      )
    )
      Object.assign(shared, { [property]: value });
  }
  return typeOf(shared);
};

const DATE = "2026-01-02T03:04:05Z";
const OTHER = "Other Author";

const run = (text: string, formatting: TextFormatting | undefined): Run => ({
  type: "run",
  content: [{ type: "text", text }],
  ...(formatting === undefined || Object.keys(formatting).length === 0
    ? {}
    : { formatting }),
});

const WRAPPERS = [
  "none",
  "hyperlink",
  "inlineSdt",
  "smartTag",
  "insertion",
] as const;
type Wrapper = (typeof WRAPPERS)[number];

/** Fresh ids for revisions, content controls and moves across one package. */
type Ids = { next: () => number };

const smartTag = (content: ParagraphContent[]): InlineWrapper => ({
  type: "inlineWrapper",
  kind: "smartTag",
  element: "place",
  content,
});

const wrapped = (
  wrapper: Wrapper,
  content: TrackedRunContent[],
  ids: Ids,
): ParagraphContent[] => {
  switch (wrapper) {
    case "none":
      return content;
    case "hyperlink":
      // A link holds a deletion only through a wrapper inside it.
      return [
        {
          type: "hyperlink",
          href: "https://example.com/terms",
          children: [smartTag(content)],
        },
      ];
    case "inlineSdt":
      return [
        {
          type: "inlineSdt",
          properties: { sdtType: "richText", id: ids.next(), tag: "clause" },
          content,
        },
      ];
    case "smartTag":
      return [smartTag(content)];
    case "insertion":
      return [
        {
          type: "insertion",
          info: { id: ids.next(), author: OTHER, date: DATE },
          content,
        },
      ];
    default:
      return wrapper satisfies never;
  }
};

const CHECKBOX_DATA =
  '<w:ffData><w:name w:val="Check1"/><w:checkBox><w:default w:val="0"/></w:checkBox></w:ffData>';

/** A checkbox with no cached result: the parser draws one of its own. */
const resultlessCheckbox: ComplexField = {
  type: "complexField",
  instruction: " FORMCHECKBOX ",
  fieldType: "UNKNOWN",
  fieldCode: [
    {
      type: "run",
      content: [{ type: "instrText", text: " FORMCHECKBOX " }],
    },
  ],
  fieldResult: [],
  formFieldDataXml: CHECKBOX_DATA,
};

const UNSEEN_KINDS = [
  "deletion",
  "moveFrom",
  "complexField",
  "simpleField",
  "fallbackResult",
  "placeholder",
  "hidden",
] as const;
type UnseenKind = (typeof UNSEEN_KINDS)[number];

/** A word: in the paragraph's own type, or now and then in another. */
type Seen = {
  kind: "word";
  type: TextFormatting | undefined;
  bold: boolean;
  wrapper: Wrapper;
};
type Unseen = { kind: UnseenKind; wrapper: Wrapper };
type Item = Seen | Unseen;

const ITEM: fc.Arbitrary<Item> = fc.oneof(
  fc.record({
    kind: fc.constant("word" as const),
    type: fc.oneof(
      { arbitrary: fc.constant(undefined), weight: 3 },
      { arbitrary: TYPE, weight: 1 },
    ),
    bold: fc.boolean(),
    wrapper: fc.constantFrom(...WRAPPERS),
  }),
  fc.record({
    kind: fc.constantFrom(...UNSEEN_KINDS),
    wrapper: fc.constantFrom(...WRAPPERS),
  }),
);

type Source = { paragraphs: [Paragraph, Paragraph]; words: TextFormatting[] };

type SourceOptions = {
  base: TextFormatting;
  items: readonly Item[];
  /** Words an earlier operation of the batch strikes, in their own type. */
  struck: Wrapper | undefined;
};

const STRUCK = "Struck";

const sourceParagraphs = ({ base, items, struck }: SourceOptions): Source => {
  let id = 100;
  const ids: Ids = { next: () => ++id };
  const content: ParagraphContent[] = [];
  const moved: ParagraphContent[] = [];
  const words: TextFormatting[] = [];
  for (const [index, item] of items.entries()) {
    switch (item.kind) {
      case "word": {
        const type = item.type ?? base;
        words.push(type);
        content.push(
          ...wrapped(
            item.wrapper,
            [
              run(
                `Text${String(index)} `,
                item.bold ? { ...type, bold: true } : type,
              ),
            ],
            ids,
          ),
        );
        break;
      }
      case "deletion":
        content.push(
          ...wrapped(
            item.wrapper,
            [
              {
                type: "deletion",
                info: { id: ids.next(), author: OTHER, date: DATE },
                content: [run(`gone${String(index)} `, UNSEEN)],
              },
            ],
            ids,
          ),
        );
        break;
      case "moveFrom": {
        const name = `move${String(ids.next())}`;
        const marker = { author: OTHER, date: DATE, name };
        const from = ids.next();
        const to = ids.next();
        content.push(
          ...wrapped(
            item.wrapper,
            [
              { type: "moveFromRangeStart", id: from, ...marker },
              {
                type: "moveFrom",
                info: { id: ids.next(), author: OTHER, date: DATE },
                content: [run(`moved${String(index)} `, UNSEEN)],
              },
              { type: "moveFromRangeEnd", id: from },
            ],
            ids,
          ),
        );
        moved.push(
          { type: "moveToRangeStart", id: to, ...marker },
          {
            type: "moveTo",
            info: { id: ids.next(), author: OTHER, date: DATE },
            content: [run(`moved${String(index)} `, UNSEEN)],
          },
          { type: "moveToRangeEnd", id: to },
        );
        break;
      }
      case "complexField":
        content.push(
          ...wrapped(
            item.wrapper,
            [
              {
                type: "complexField",
                instruction: ' HYPERLINK "https://example.com" ',
                fieldType: "HYPERLINK",
                fieldCode: [
                  {
                    type: "run",
                    formatting: UNSEEN,
                    content: [
                      {
                        type: "instrText",
                        text: ' HYPERLINK "https://example.com" ',
                      },
                    ],
                  },
                ],
                fieldResult: [run("link", UNSEEN)],
              },
            ],
            ids,
          ),
        );
        break;
      case "simpleField":
        content.push(
          ...wrapped(
            item.wrapper,
            [
              {
                type: "simpleField",
                instruction: "PAGE",
                fieldType: "PAGE",
                content: [run("7", UNSEEN)],
              },
            ],
            ids,
          ),
        );
        break;
      case "fallbackResult":
        content.push(...wrapped(item.wrapper, [resultlessCheckbox], ids));
        break;
      case "placeholder":
        content.push(
          ...wrapped(
            item.wrapper,
            [
              {
                type: "inlineSdt",
                properties: {
                  sdtType: "richText",
                  id: ids.next(),
                  placeholder: "DefaultPlaceholder_-1854013440",
                  showingPlaceholder: true,
                },
                content: [
                  run("Click here to enter text.", {
                    ...UNSEEN,
                    color: { rgb: "808080" },
                  }),
                ],
              },
            ],
            ids,
          ),
        );
        break;
      case "hidden":
        content.push(
          ...wrapped(
            item.wrapper,
            [run(`hidden${String(index)} `, { ...UNSEEN, hidden: true })],
            ids,
          ),
        );
        break;
      default:
        item satisfies never;
    }
  }
  if (struck !== undefined)
    content.push(...wrapped(struck, [run(STRUCK, UNSEEN)], ids));
  return {
    paragraphs: [
      { type: "paragraph", paraId: "00000001", content },
      { type: "paragraph", paraId: "00000002", content: moved },
    ],
    words,
  };
};

const CONTAINERS = [
  "body",
  "blockSdt",
  "nestedBlockSdt",
  "cell",
  "row",
] as const;

/** Where the source paragraph sits, and whether a control there shows its placeholder. */
type Place = {
  container: (typeof CONTAINERS)[number];
  placeholder: boolean;
};

const PLACE: fc.Arbitrary<Place> = fc.record({
  container: fc.constantFrom(...CONTAINERS),
  placeholder: fc.boolean(),
});

const control = (id: number, placeholder: boolean): SdtProperties => ({
  sdtType: "richText",
  id,
  ...(placeholder
    ? {
        placeholder: "DefaultPlaceholder_-1854013440",
        showingPlaceholder: true,
      }
    : {}),
});

const tableOf = (
  cell: TableCell,
  rowControls?: SdtProperties[],
): BlockContent => ({
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [cell],
      ...(rowControls === undefined ? {} : { contentControls: rowControls }),
    },
  ],
});

/** `paragraph` placed in its container. */
const placed = (
  { container, placeholder }: Place,
  paragraph: Paragraph,
): BlockContent => {
  switch (container) {
    case "body":
      return paragraph;
    case "blockSdt":
      return {
        type: "blockSdt",
        properties: control(201, placeholder),
        content: [paragraph],
      };
    case "nestedBlockSdt":
      // The control showing its placeholder is the outermost one: every
      // block inside it is the prompt.
      return {
        type: "blockSdt",
        properties: control(201, placeholder),
        content: [
          {
            type: "blockCustomXml",
            openingXml: '<w:customXml w:element="clause">',
            closingXml: "</w:customXml>",
            content: [
              {
                type: "blockSdt",
                properties: control(202, false),
                content: [tableOf({ type: "tableCell", content: [paragraph] })],
              },
            ],
          },
        ],
      };
    case "cell":
      return tableOf({
        type: "tableCell",
        contentControls: [control(201, placeholder)],
        content: [paragraph],
      });
    case "row":
      return tableOf({ type: "tableCell", content: [paragraph] }, [
        control(201, placeholder),
      ]);
    default:
      return container satisfies never;
  }
};

const packageOf = (paragraphs: BlockContent[]): Promise<ArrayBuffer> => {
  const template = createEmptyDocument();
  return createDocx({
    ...template,
    package: {
      ...template.package,
      document: { ...template.package.document, content: paragraphs },
    },
  });
};

const ADDED = "Added";

const marked = (
  text: string,
  emphasis: "bold" | "italic" | "both" | "none",
) => ({
  text,
  bold: emphasis === "bold" || emphasis === "both",
  italic: emphasis === "italic" || emphasis === "both",
});

const TEXTS = {
  plain: { text: ADDED, runs: [[marked(ADDED, "none")]] },
  lines: {
    text: `${ADDED} one\n${ADDED} two`,
    runs: [[marked(`${ADDED} one`, "none")], [marked(`${ADDED} two`, "none")]],
  },
  emphasis: {
    text: `${ADDED} **bold** text`,
    runs: [
      [
        marked(`${ADDED} `, "none"),
        marked("bold", "bold"),
        marked(" text", "none"),
      ],
    ],
  },
  markdown: {
    text: `${ADDED} **bold**, *italic*\n\n${ADDED} ***both***`,
    textFormat: "markdown",
    runs: [
      [
        marked(`${ADDED} `, "none"),
        marked("bold", "bold"),
        marked(", ", "none"),
        marked("italic", "italic"),
      ],
      [marked(`${ADDED} `, "none"), marked("both", "both")],
    ],
  },
  markdownList: {
    text: `- ${ADDED} *one*\n- ${ADDED} two`,
    textFormat: "markdown",
    list: true,
    runs: [
      [marked(`${ADDED} `, "none"), marked("one", "italic")],
      [marked(`${ADDED} two`, "none")],
    ],
  },
} as const;

const INSERTION = fc
  .record({
    type: fc.constantFrom(
      "insertAfterBlock" as const,
      "insertBeforeBlock" as const,
    ),
    text: fc.constantFrom(...Object.values(TEXTS)),
    formattingScope: fc.constantFrom(
      undefined,
      "firstParagraph" as const,
      "allParagraphs" as const,
    ),
    stated: fc.constantFrom(
      {},
      { inheritFormatting: false },
      { styleId: "Normal" },
    ),
  })
  // Markdown takes none of the operation's paragraph formatting, nor a scope.
  .map((insertion) =>
    "textFormat" in insertion.text
      ? Object.assign({}, insertion, { formattingScope: undefined, stated: {} })
      : insertion,
  );

type InsertedRun = ReturnType<typeof marked> & { type: TextFormatting };

/** The runs of each inserted paragraph, in document order. */
const insertedRuns = async (
  reviewer: FolioDocxReviewer,
): Promise<InsertedRun[][]> => {
  const { document } = (await parseDocx(await reviewer.toBuffer())).package;
  const paragraphs: InsertedRun[][] = [];
  visitBlockTreeRecords(document.content, (block) => {
    if (block.type !== "paragraph") return BLOCK_TREE_DESCENT.descend;
    const runs: InsertedRun[] = [];
    visitParagraphRuns(block, ({ content, formatting }) => {
      const text = content
        .map((child) => (child.type === "text" ? child.text : ""))
        .join("");
      if (text !== "")
        runs.push({
          text,
          bold: formatting?.bold === true,
          italic: formatting?.italic === true,
          type: typeOf(formatting),
        });
    });
    if (runs.at(0)?.text.startsWith(ADDED) === true) paragraphs.push(runs);
    return BLOCK_TREE_DESCENT.descend;
  });
  return paragraphs;
};

type Decision = "accept" | "reject";

/** What a reader sees once every pending change is accepted or rejected. */
const settled = async (reviewer: FolioDocxReviewer, decision: Decision) => {
  const copy = await reopened(reviewer);
  if (decision === "accept") copy.acceptAll();
  else copy.rejectAll();
  return reviewerPresentation(await reopened(copy));
};

test(
  "inserted text is set in the type every word of the paragraph it copies states",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        TYPE,
        fc.array(ITEM, { minLength: 1, maxLength: 5 }),
        fc.option(fc.constantFrom(...WRAPPERS), { nil: undefined }),
        INSERTION,
        PLACE,
        async (base, items, struck, insertion, place) => {
          const {
            paragraphs: [first, second],
            words,
          } = sourceParagraphs({ base, items, struck });
          const source = await packageOf([placed(place, first), second]);
          const operations: FolioDocumentOperation[] = [
            ...(struck === undefined
              ? []
              : [
                  {
                    id: "strike",
                    type: "replaceInBlock" as const,
                    blockId: "00000001",
                    find: STRUCK,
                    replace: "",
                  },
                ]),
            {
              id: "insert",
              type: insertion.type,
              blockId: "00000001",
              text: insertion.text.text,
              ...("textFormat" in insertion.text
                ? { textFormat: insertion.text.textFormat }
                : {}),
              ...(insertion.formattingScope === undefined
                ? {}
                : { formattingScope: insertion.formattingScope }),
              ...insertion.stated,
            },
          ];
          // The batch runs right to left: an insertion after the paragraph
          // copies it before the strike, one before it after.
          const copied =
            struck !== undefined && insertion.type === "insertAfterBlock"
              ? [...words, UNSEEN]
              : words;
          // A control showing its placeholder shows a prompt, not words.
          const lent =
            "inheritFormatting" in insertion.stated ||
            "styleId" in insertion.stated ||
            (place.placeholder && place.container !== "body")
              ? typeOf()
              : sharedType(copied);
          const original = await FolioDocxReviewer.fromBuffer(source, {
            author: "Reviewer",
          });
          const applyIn = async (mode: "direct" | "tracked-changes") => {
            const reviewer = await FolioDocxReviewer.fromBuffer(source, {
              author: "Reviewer",
            });
            const { skipped } = reviewer.applyDocumentOperations(
              { version: 1, mode, operations },
              { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
            );
            expect(skipped).toStrictEqual([]);
            const inserted = await insertedRuns(reviewer);
            expect(
              inserted.map((runs) =>
                runs.map(({ text, bold, italic }) => ({ text, bold, italic })),
              ),
            ).toStrictEqual(insertion.text.runs.map((runs) => [...runs]));
            for (const [index, runs] of inserted.entries()) {
              // A Markdown list formats every item alike.
              const takes =
                index === 0 ||
                insertion.formattingScope === "allParagraphs" ||
                "list" in insertion.text;
              for (const { type } of runs)
                expect(type).toStrictEqual(takes ? lent : typeOf());
            }
            return reviewer;
          };
          const direct = await applyIn("direct");
          const tracked = await applyIn("tracked-changes");
          expect(await settled(tracked, "accept")).toStrictEqual(
            await settled(direct, "accept"),
          );
          expect(await settled(tracked, "reject")).toStrictEqual(
            await settled(original, "reject"),
          );
        },
      ),
      { id: "inserted text takes its neighbour's type", numRuns: 60 },
    );
  },
  propertyTestTimeout(120_000),
);

test("a resultless checkbox reads with a result the parser draws", async () => {
  const source = await packageOf([
    { type: "paragraph", paraId: "00000001", content: [resultlessCheckbox] },
  ]);
  const [paragraph] = (await parseDocx(source)).package.document.content;
  expect(paragraph).toMatchObject({
    content: [
      {
        type: "complexField",
        fieldResultIsFallback: true,
        fieldResult: [{ type: "run" }],
      },
    ],
  });
});
